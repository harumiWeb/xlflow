package typedb

import (
	"os"
	"path/filepath"
	"testing"
)

func TestFullReviewCanonicalTypesAndQualifiedAliases(t *testing.T) {
	dir := t.TempDir()
	ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	writeProjectMetadata(t, dir, ref, `{"types":[{"name":"TestLib.B","library":"TestLib"},{"name":"TestLib.A","library":"TestLib","aliases":["TestLib.B","Alias"]},{"name":"TestLib.Z","library":"TestLib","aliases":["TestLib.A"]}]}`, &NamespaceCoverage{Types: true, Values: true, Evidence: "controlled complete fixture"})
	r, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	for name, want := range map[string]string{"TestLib.A": "TestLib.A", "TestLib.B": "TestLib.B", "Alias": "TestLib.A", "TestLib.Alias": "TestLib.A"} {
		got := r.Symbols.Resolve(name, SymbolType)
		if got.State != Resolved || got.Type == nil || got.Type.Name != want {
			t.Errorf("%s resolved %+v want %s", name, got, want)
		}
	}
	if got, ok := r.DB.ResolveType("TestLib.B"); !ok || got.Name != "TestLib.B" {
		t.Errorf("canonical compatibility declaration lost: %+v", got)
	}
}

func TestFullReviewCanonicalShortNamesOutrankAliases(t *testing.T) {
	for _, aliaser := range []string{"Aliaser", "Z"} {
		t.Run(aliaser, func(t *testing.T) {
			dir := t.TempDir()
			ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
			writeProjectMetadata(t, dir, ref, `{"types":[{"name":"TestLib.`+aliaser+`","library":"TestLib","aliases":["Widget"]},{"name":"TestLib.Widget","library":"TestLib"}]}`, &NamespaceCoverage{Types: true, Values: true, Evidence: "controlled canonical names"})
			loaded, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			resolved := loaded.Symbols.Resolve("Widget", SymbolType)
			if resolved.Type == nil || resolved.Type.Name != "TestLib.Widget" {
				t.Errorf("canonical short name shadowed: %+v", resolved.Type)
			}
			legacy, ok := loaded.DB.ResolveType("Widget")
			if !ok || legacy.Name != "TestLib.Widget" {
				t.Errorf("compatibility canonical short name shadowed: %+v", legacy)
			}
		})
	}
}

func TestFullReviewThreeReferenceCompatibilityPriority(t *testing.T) {
	dir := t.TempDir()
	refs := []Reference{}
	entries := []ManifestLibrary{}
	for index, name := range []string{"ALib", "ZLib", "MLib"} {
		ref := Reference{Name: name, LibID: []string{snapshotGUID, "{22222222-2222-3333-4444-555555555555}", "{33333333-2222-3333-4444-555555555555}"}[index], Major: 1}
		refs = append(refs, ref)
		body := `{"types":[{"name":"` + name + `.Widget","library":"` + name + `"}],"constants":[{"name":"Shared","library":"` + name + `","value":"1"}]}`
		if err := os.WriteFile(filepath.Join(dir, name+".json"), []byte(body), 0o644); err != nil {
			t.Fatal(err)
		}
		entries = append(entries, ManifestLibrary{Name: name, LibID: ref.LibID, Major: 1, Output: name + ".json"})
	}
	if err := WriteManifest(dir, Manifest{Libraries: entries}); err != nil {
		t.Fatal(err)
	}
	r, err := LoadForProject(dir, ReferenceInventory{References: refs, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	typ, _ := r.DB.ResolveType("Widget")
	constant, _ := r.DB.ResolveConstant("Shared")
	if typ.Library != "ALib" || constant.Library != "ALib" || r.Symbols.Resolve("Widget", SymbolType).Library != "ALib" {
		t.Fatalf("priority changed: type=%+v constant=%+v", typ, constant)
	}
}

func TestFullReviewRuntimeDigestAndLegacyControl(t *testing.T) {
	for _, digest := range []bool{true, false} {
		dir := t.TempDir()
		ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
		var c *NamespaceCoverage
		if digest {
			c = &NamespaceCoverage{Evidence: "fixture"}
		}
		writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"Original","library":"TestLib"}]}`, c)
		if err := os.WriteFile(filepath.Join(dir, "library.generated.json"), []byte(`{"constants":[{"name":"Replacement","library":"TestLib"}]}`), 0o644); err != nil {
			t.Fatal(err)
		}
		r, err := LoadForRuntime(dir)
		if err != nil {
			t.Fatal(err)
		}
		_, present := r.DB.ResolveConstant("Replacement")
		if digest && (present || r.Complete || r.Generated) {
			t.Errorf("digest mismatch adopted: %+v", r)
		}
		if !digest && (!present || !r.Generated) {
			t.Fatal("legacy positive lost")
		}
	}
}

func TestFullReviewInventoryIsNotManualMetadata(t *testing.T) {
	for _, inventory := range []string{`{"complete":true,"references":[]}`, `{"complete":`} {
		dir := t.TempDir()
		if err := os.WriteFile(filepath.Join(dir, "reference-inventory.json"), []byte(inventory), 0o644); err != nil {
			t.Fatal(err)
		}
		r, err := LoadForRuntime(dir)
		if err != nil {
			t.Fatal(err)
		}
		if r.Generated {
			t.Fatal("inventory classified as generated declarations")
		}
		if err := os.WriteFile(filepath.Join(dir, "manual.json"), []byte(`{"constants":[{"name":"ManualPositive"}]}`), 0o644); err != nil {
			t.Fatal(err)
		}
		r, err = LoadForRuntime(dir)
		if err != nil {
			t.Fatal(err)
		}
		if _, ok := r.DB.ResolveConstant("ManualPositive"); !ok {
			t.Fatal("inventory sidecar discarded manual declarations")
		}
	}
}

func TestFullReviewCleanRecognizesInventorySidecarWithoutManifest(t *testing.T) {
	dir := filepath.Join(t.TempDir(), "metadata")
	if err := os.Mkdir(dir, 0o755); err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"reference-inventory.json", "old.generated.json"} {
		if err := os.WriteFile(filepath.Join(dir, name), []byte(`{}`), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	if _, err := Clean(dir); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Stat(dir); !os.IsNotExist(err) {
		t.Fatalf("clean did not remove controlled directory: %v", err)
	}
}
