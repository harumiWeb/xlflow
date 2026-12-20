package typedb

import (
	"crypto/sha256"
	"encoding/hex"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestPortableProjectWithoutLocalFiles(t *testing.T) {
	// This test deliberately does not use DefaultDir or a developer's TypeLib cache.
	result, err := LoadForProject(filepath.Join(t.TempDir(), "absent"), ReferenceInventory{References: PortableReferences(), Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"Excel.Worksheet", "Excel.Range", "MSForms.ComboBox", "Office.FileDialog", "Office.MsoTriState"} {
		if got := result.Symbols.Resolve(name, SymbolType); got.State != Resolved || got.Type == nil {
			t.Errorf("type %s: %+v", name, got)
		}
	}
	for _, name := range []string{"xlUp", "Excel.xlUp", "vbCrLf", "VBA.vbCrLf", "fmShowDropButtonWhenAlways", "MSForms.fmShowDropButtonWhenAlways", "fmShowDropButtonWhen.fmShowDropButtonWhenAlways", "msoTrue", "Office.MsoTriState.msoTrue", "Abs", "Debug", "Err", "Application"} {
		if got := result.Symbols.Resolve(name, SymbolValue); got.State != Resolved {
			t.Errorf("value %s: %+v", name, got)
		}
	}
	for _, name := range []string{"fmShowDropButtonAlways", "UndefinedConstXYZ", "AlsoUndefined", "Excel.UnknownType", "BrandNewVersionSymbol"} {
		if got := result.Symbols.Resolve(name, SymbolAny); got.State != Incomplete {
			t.Errorf("partial miss %s: %+v", name, got)
		}
	}
	if result.Complete || result.Generated || len(result.GeneratedFiles) > 0 {
		t.Fatalf("partial portable catalog claimed complete/generated: %+v", result)
	}
	if !strings.Contains(strings.Join(result.Warnings, "\n"), "coverage is partial") {
		t.Fatalf("missing truthful warning: %v", result.Warnings)
	}
}

func TestPortableProjectReferenceBoundaries(t *testing.T) {
	forms := PortableReferences()[3]
	tests := []struct {
		name      string
		inventory ReferenceInventory
		want      ResolutionState
	}{
		{"referenced", ReferenceInventory{References: []Reference{forms}, Complete: true}, Resolved},
		{"unknown inventory positive", ReferenceInventory{References: []Reference{forms}}, Resolved},
		{"unreferenced", ReferenceInventory{References: PortableReferences()[:3], Complete: true}, Incomplete},
		{"unknown version", ReferenceInventory{References: []Reference{{Name: forms.Name, LibID: forms.LibID, Major: 99}}, Complete: true}, Incomplete},
		{"name only", ReferenceInventory{References: []Reference{{Name: forms.Name}}, Complete: true}, Incomplete},
		{"wrong identity", ReferenceInventory{References: []Reference{{Name: forms.Name, LibID: "{other}", Major: 2}}, Complete: true}, Incomplete},
		{"different locale", ReferenceInventory{References: []Reference{{Name: forms.Name, LibID: forms.LibID, Major: 2, LCID: 1033}}, Complete: true}, Incomplete},
		{"broken", ReferenceInventory{References: []Reference{{Name: forms.Name, LibID: forms.LibID, Major: 2, Broken: true}}, Complete: true}, Incomplete},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			result, err := LoadForProject(t.TempDir(), tt.inventory)
			if err != nil {
				t.Fatal(err)
			}
			if got := result.Symbols.Resolve("fmShowDropButtonWhenAlways", SymbolValue); got.State != tt.want {
				t.Fatalf("%+v want %s", got, tt.want)
			}
		})
	}
}

func writeProjectMetadata(t *testing.T, dir string, ref Reference, body string, coverage *NamespaceCoverage) {
	t.Helper()
	if err := os.WriteFile(filepath.Join(dir, "library.generated.json"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	if coverage != nil && coverage.SHA256 == "" {
		sum := sha256.Sum256([]byte(body))
		coverage.SHA256 = hex.EncodeToString(sum[:])
	}
	if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "library.generated.json", NamespaceCoverage: coverage}}}); err != nil {
		t.Fatal(err)
	}
}

func TestProjectLocalPrecedenceAndVersionIsolation(t *testing.T) {
	dir := t.TempDir()
	ref := PortableReferences()[1]
	body := `{"types":[{"name":"Excel.Range","library":"Excel","source":"typelib","confidence":"generated","properties":[{"name":"LocalOnly","return_type":"String"}]}],"constants":[{"name":"xlUp","library":"Excel","enum_group":"XlDirection","value":"123"}]}`
	writeProjectMetadata(t, dir, ref, body, nil)
	result, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	got := result.Symbols.Resolve("xlUp", SymbolValue)
	if got.Constant == nil || got.Constant.Value != "123" {
		t.Fatalf("local constant did not win: %+v", got)
	}
	if _, ok := result.DB.ResolveMember("Excel.Range", "LocalOnly"); !ok {
		t.Fatal("local member missing")
	}
	if got := result.Symbols.Resolve("Excel.Range", SymbolType); got.Type == nil || got.Type.Source != "typelib" {
		t.Fatalf("local type provenance lost: %+v", got)
	}
	if result.Symbols.Resolve("Unknown", SymbolValue).State != Incomplete {
		t.Fatal("loaded legacy output proved absence")
	}
	ref.Minor++
	other, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	if other.Symbols.Resolve("xlUp", SymbolValue).State != Incomplete {
		t.Fatal("incompatible generated/portable library substituted")
	}
}

func TestProjectExplicitCoverageAndInventoryAreIndependent(t *testing.T) {
	ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	body := `{"types":[{"name":"TestLib.Widget","library":"TestLib"}],"constants":[{"name":"Known","library":"TestLib","value":"1"}]}`
	for _, tt := range []struct {
		name              string
		coverage          *NamespaceCoverage
		inventoryComplete bool
		want              ResolutionState
	}{
		{"legacy", nil, true, Incomplete},
		{"types only", &NamespaceCoverage{Types: true, Evidence: "fixture:audited-types"}, true, Incomplete},
		{"all namespaces", &NamespaceCoverage{Types: true, Values: true, Evidence: "fixture:audited-all"}, true, Absent},
		{"no inventory", &NamespaceCoverage{Types: true, Values: true, Evidence: "fixture:audited-all"}, false, Incomplete},
		{"hash mismatch", &NamespaceCoverage{Types: true, Values: true, Evidence: "fixture:audited-all", SHA256: strings.Repeat("0", 64)}, true, Incomplete},
		{"no evidence", &NamespaceCoverage{Types: true, Values: true}, true, Incomplete},
	} {
		t.Run(tt.name, func(t *testing.T) {
			dir := t.TempDir()
			writeProjectMetadata(t, dir, ref, body, tt.coverage)
			result, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: tt.inventoryComplete})
			if err != nil {
				t.Fatal(err)
			}
			wantPositive := Resolved
			if tt.name == "hash mismatch" {
				wantPositive = Incomplete
			}
			if got := result.Symbols.Resolve("Known", SymbolValue); got.State != wantPositive {
				t.Fatalf("positive lost: %+v", got)
			}
			if got := result.Symbols.Resolve("Missing", SymbolValue); got.State != tt.want {
				t.Fatalf("value miss: %+v want %s", got, tt.want)
			}
			if got := result.Symbols.Resolve("TestLib.Missing", SymbolAny); got.State != tt.want {
				t.Fatalf("qualified miss: %+v want %s", got, tt.want)
			}
			if got := result.Symbols.Resolve("Unreferenced.Missing", SymbolValue); got.State != Incomplete {
				t.Fatalf("unreferenced namespace: %+v", got)
			}
			if got := result.Symbols.Resolve("TestLib.Widget.Member", SymbolValue); got.State != Incomplete {
				t.Fatalf("member miss: %+v", got)
			}
		})
	}
}

func TestProjectUnavailableReferencePreventsUnqualifiedAbsence(t *testing.T) {
	dir := t.TempDir()
	ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"Known","library":"TestLib"}]}`, &NamespaceCoverage{Types: true, Values: true, Evidence: "fixture:all"})
	inventory := ReferenceInventory{Complete: true, References: []Reference{ref, {Name: "ThirdParty", LibID: "{unavailable}", Major: 1}}}
	result, err := LoadForProject(dir, inventory)
	if err != nil {
		t.Fatal(err)
	}
	if got := result.Symbols.Resolve("Unknown", SymbolValue); got.State != Incomplete {
		t.Fatalf("unavailable third-party reference: %+v", got)
	}
	if got := result.Symbols.Resolve("TestLib.Unknown", SymbolValue); got.State != Absent {
		t.Fatalf("independent qualified namespace: %+v", got)
	}
}

func TestProjectCacheKeyTracksMetadataAndInventory(t *testing.T) {
	dir := t.TempDir()
	ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"Known","library":"TestLib","value":"1"}]}`, nil)
	inventory := ReferenceInventory{Complete: true, References: []Reference{ref}}
	first, err := LoadForProject(dir, inventory)
	if err != nil {
		t.Fatal(err)
	}
	second, err := LoadForProject(dir, inventory)
	if err != nil {
		t.Fatal(err)
	}
	if first.Symbols.CacheKey() != second.Symbols.CacheKey() || first.Symbols.CacheKey() == "" {
		t.Fatal("unstable cache identity")
	}
	writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"Known","library":"TestLib","value":"2"}]}`, nil)
	third, err := LoadForProject(dir, inventory)
	if err != nil {
		t.Fatal(err)
	}
	if first.Symbols.CacheKey() == third.Symbols.CacheKey() {
		t.Fatal("metadata content change not reflected")
	}
	inventory.Complete = false
	fourth, err := LoadForProject(dir, inventory)
	if err != nil {
		t.Fatal(err)
	}
	if third.Symbols.CacheKey() == fourth.Symbols.CacheKey() {
		t.Fatal("inventory completeness not reflected")
	}
}

func TestProjectFallbackFromMalformedAndMissingLocalOutputs(t *testing.T) {
	ref := PortableReferences()[3]
	for _, mode := range []string{"malformed manifest", "stale manifest", "missing output", "malformed output", "unreferenced output"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
			writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"fmShowDropButtonWhenAlways","library":"MSForms","enum_group":"fmShowDropButtonWhen","value":"999"}]}`, nil)
			switch mode {
			case "malformed manifest":
				if err := os.WriteFile(ManifestPath(dir), []byte("{"), 0o644); err != nil {
					t.Fatal(err)
				}
			case "stale manifest":
				manifest, err := ReadManifest(dir)
				if err != nil {
					t.Fatal(err)
				}
				manifest.CatalogRevision--
				if err := WriteManifest(dir, manifest); err != nil {
					t.Fatal(err)
				}
			case "missing output":
				if err := os.Remove(filepath.Join(dir, "library.generated.json")); err != nil {
					t.Fatal(err)
				}
			case "malformed output":
				if err := os.WriteFile(filepath.Join(dir, "library.generated.json"), []byte("{"), 0o644); err != nil {
					t.Fatal(err)
				}
			case "unreferenced output":
				manifest, err := ReadManifest(dir)
				if err != nil {
					t.Fatal(err)
				}
				manifest.Libraries[0].LibID = "{different}"
				if err := WriteManifest(dir, manifest); err != nil {
					t.Fatal(err)
				}
			}
			result, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			got := result.Symbols.Resolve("fmShowDropButtonWhenAlways", SymbolValue)
			if got.State != Resolved || got.Constant == nil || got.Constant.Value != "2" {
				t.Fatalf("fallback lost: %+v", got)
			}
			if result.Complete || result.Generated {
				t.Fatal("unusable metadata considered applicable/complete")
			}
			if result.Symbols.Resolve("fmShowDropButtonAlways", SymbolValue).State != Incomplete {
				t.Fatal("partial fallback proved typo absent")
			}
		})
	}
}

func TestProjectReferencePriorityAndKindSpecificCoverage(t *testing.T) {
	dir := t.TempDir()
	refs := []Reference{{Name: "First", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}, {Name: "Second", LibID: "{22222222-2222-2222-2222-222222222222}", Major: 1}}
	manifest := Manifest{}
	for i, ref := range refs {
		output := ref.Name + ".generated.json"
		body := []byte(`{"types":[{"name":"` + ref.Name + `.Widget","library":"` + ref.Name + `"}],"constants":[{"name":"Shared","library":"` + ref.Name + `","value":"` + ref.Name + `"}]}`)
		if err := os.WriteFile(filepath.Join(dir, output), body, 0o644); err != nil {
			t.Fatal(err)
		}
		sum := sha256.Sum256(body)
		manifest.Libraries = append(manifest.Libraries, ManifestLibrary{Name: ref.Name, LibID: ref.LibID, Major: 1, Output: output, NamespaceCoverage: &NamespaceCoverage{Types: true, Values: i == 0, Evidence: "fixture:audited", SHA256: hex.EncodeToString(sum[:])}})
	}
	if err := WriteManifest(dir, manifest); err != nil {
		t.Fatal(err)
	}
	for _, ordered := range [][]Reference{refs, {refs[1], refs[0]}} {
		result, err := LoadForProject(dir, ReferenceInventory{References: ordered, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		if got := result.Symbols.Resolve("Shared", SymbolValue); got.Constant == nil || got.Constant.Value != ordered[0].Name {
			t.Fatalf("wrong priority: %+v", got)
		}
		if got := result.Symbols.Resolve("Widget", SymbolType); got.Type == nil || got.Library != ordered[0].Name {
			t.Fatalf("wrong type priority: %+v", got)
		}
		if got := result.Symbols.Resolve("Unknown", SymbolType); got.State != Absent {
			t.Fatalf("type coverage: %+v", got)
		}
		if got := result.Symbols.Resolve("Unknown", SymbolValue); got.State != Incomplete {
			t.Fatalf("partial value coverage: %+v", got)
		}
		if got := result.Symbols.Resolve("First", SymbolType); got.State == Resolved {
			t.Fatalf("namespace is not a declaration type: %+v", got)
		}
	}
}

func TestCompleteEmptyInventoryCannotProveAbsence(t *testing.T) {
	result, err := LoadForProject(t.TempDir(), ReferenceInventory{Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	if result.Symbols.Resolve("Unknown", SymbolValue).State != Incomplete || result.Complete {
		t.Fatal("empty inventory claimed a complete VBA environment")
	}
}

func TestProjectNormalizedReferenceNameRetainsCoveredMetadata(t *testing.T) {
	for _, name := range []string{"Excel", " Excel ", "\texcel\n"} {
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			ref := PortableReferences()[1]
			writeProjectMetadata(t, dir, ref, `{"types":[{"name":"Excel.Range","library":"Excel","source":"typelib","confidence":"generated"}],"constants":[{"name":"LocalValue","library":"Excel","value":"7"}]}`, &NamespaceCoverage{Types: true, Values: true, Evidence: "fixture:complete-output"})
			ref.Name = name
			result, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			if !result.Complete {
				t.Fatal("control requires complete metadata")
			}
			if got := result.Symbols.Resolve("Excel.Range", SymbolType); got.State != Resolved || got.Type == nil || got.Type.Source != "typelib" {
				t.Fatalf("covered generated type lost: %+v", got)
			}
			if got := result.Symbols.Resolve("Excel.LocalValue", SymbolValue); got.State != Resolved {
				t.Fatalf("covered generated constant lost: %+v", got)
			}
			if got := result.Symbols.Resolve("Excel.Nonexistent", SymbolAny); got.State != Absent {
				t.Fatalf("coverage negative control: %+v", got)
			}
		})
	}
}

func TestProjectGlobalOwnershipIsIndependentOfReturnType(t *testing.T) {
	dir := t.TempDir()
	ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	body := `{"types":[{"name":"Other.Widget","library":"Other"}],"global_values":{"Factory":"Other.Widget","Count":"Long","UnknownFactory":"Uncatalogued.Widget"}}`
	writeProjectMetadata(t, dir, ref, body, &NamespaceCoverage{Types: true, Values: true, Evidence: "fixture:complete-output"})
	result, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	if !result.Complete {
		t.Fatal("control requires complete metadata")
	}
	for name, returnType := range map[string]string{"Factory": "Other.Widget", "Count": "Long", "UnknownFactory": "Uncatalogued.Widget"} {
		for _, qualified := range []string{name, "TestLib." + name} {
			got := result.Symbols.Resolve(qualified, SymbolValue)
			if got.State != Resolved || got.Global == nil || got.Global.ReturnType != returnType || got.Library != "TestLib" {
				t.Errorf("global %s lost or misattributed: %+v", qualified, got)
			}
		}
	}
	if got := result.Symbols.Resolve("MissingFactory", SymbolValue); got.State != Absent {
		t.Fatalf("coverage negative control: %+v", got)
	}
	if got := result.Symbols.Resolve("Other.Widget", SymbolType); got.State != Incomplete {
		t.Fatalf("return type must not enable unreferenced library: %+v", got)
	}
	other, err := LoadForProject(dir, ReferenceInventory{References: []Reference{{Name: "Other", LibID: "{other}", Major: 1}}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	if got := other.Symbols.Resolve("Factory", SymbolValue); got.State != Incomplete {
		t.Fatalf("unreferenced output global leaked: %+v", got)
	}
}
