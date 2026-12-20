package typedb

import (
	"crypto/sha256"
	"encoding/hex"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestReviewRejectsInvalidDirectReferenceGUIDs(t *testing.T) {
	for _, id := range []string{"{}", "not-a-guid", ""} {
		t.Run(id, func(t *testing.T) {
			dir := t.TempDir()
			ref := Reference{Name: "TestLib", LibID: id, Major: 1}
			writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"Known","library":"TestLib"}]}`, &NamespaceCoverage{Types: true, Values: true, Evidence: "synthetic"})
			got, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			if got.Symbols.Resolve("TestLib.Missing", SymbolValue).State != Incomplete || got.Symbols.Resolve("Known", SymbolValue).State != Incomplete {
				t.Fatal("invalid identity produced declarations or negative proof")
			}
		})
	}
	if !sameReference(Reference{Name: "TestLib", LibID: snapshotGUID, Major: 1}, Reference{Name: "testlib", LibID: "11111111-2222-3333-4444-555555555555", Major: 1}) {
		t.Fatal("valid GUID brace compatibility lost")
	}
}

func TestReviewGenerationDigestAndFreshness(t *testing.T) {
	for _, kind := range []string{"matching", "matching-uppercase", "missing", "invalid", "mismatch", "legacy-no-digest", "legacy-mismatch"} {
		t.Run(kind, func(t *testing.T) {
			dir := t.TempDir()
			body := []byte(`{"constants":[{"name":"DigestKnown","library":"TestLib","value":"1"}]}`)
			output := "test." + snapshotGeneration + ".generated.json"
			if err := os.WriteFile(filepath.Join(dir, output), body, 0600); err != nil {
				t.Fatal(err)
			}
			sum := sha256.Sum256(body)
			coverage := &NamespaceCoverage{SHA256: hex.EncodeToString(sum[:])}
			if kind == "matching-uppercase" {
				coverage.SHA256 = strings.ToUpper(coverage.SHA256)
			}
			if kind == "missing" || kind == "legacy-no-digest" {
				coverage = nil
			}
			if kind == "invalid" {
				coverage.SHA256 = "invalid"
			}
			if kind == "mismatch" || kind == "legacy-mismatch" {
				coverage.SHA256 = strings.Repeat("0", 64)
			}
			m := Manifest{Publication: "generation-v1", Generation: snapshotGeneration, Libraries: []ManifestLibrary{{Name: "TestLib", LibID: snapshotGUID, Major: 1, Output: output, NamespaceCoverage: coverage}}}
			if kind == "legacy-no-digest" || kind == "legacy-mismatch" {
				m.Publication = ""
				m.Generation = ""
			}
			if err := WriteManifest(dir, m); err != nil {
				t.Fatal(err)
			}
			valid := kind == "matching" || kind == "matching-uppercase" || kind == "legacy-no-digest"
			project, err := LoadForProject(dir, ReferenceInventory{References: []Reference{{Name: "TestLib", LibID: snapshotGUID, Major: 1}}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			if resolved := project.Symbols.Resolve("DigestKnown", SymbolValue).State == Resolved; resolved != valid {
				t.Errorf("project positive=%v want %v", resolved, valid)
			}
			runtime, err := LoadForRuntime(dir)
			if err != nil {
				t.Fatal(err)
			}
			if _, ok := runtime.DB.ResolveConstant("DigestKnown"); ok != valid {
				t.Errorf("runtime positive=%v want %v", ok, valid)
			}
			if !valid && runtime.Complete {
				t.Error("unbound runtime marked complete")
			}
			status, err := StatusFor(Options{Dir: dir})
			if err != nil {
				t.Fatal(err)
			}
			if status.Stale == valid {
				t.Errorf("stale=%v want %v", status.Stale, !valid)
			}
			generated, err := LoadGenerated(dir)
			if valid {
				if err != nil {
					t.Fatal(err)
				}
				if _, ok := generated.ResolveConstant("DigestKnown"); !ok {
					t.Error("generated positive lost")
				}
			} else if err == nil {
				if _, ok := generated.ResolveConstant("DigestKnown"); ok {
					t.Error("generated API accepted unbound bytes")
				}
			}
		})
	}
}

func TestReviewLoadGeneratedRejectsUnpublishedAndKeepsGeneratedOnly(t *testing.T) {
	dir := t.TempDir()
	for name, body := range map[string]string{"manual.json": `{"constants":[{"name":"Manual"}]}`, "staged." + snapshotGeneration + ".generated.json": `{"schema_version":2,"symbols":{"constants":[{"name":"Orphan"}]}}`} {
		if err := os.WriteFile(filepath.Join(dir, name), []byte(body), 0600); err != nil {
			t.Fatal(err)
		}
	}
	db, err := LoadGenerated(dir)
	if err != nil {
		t.Fatal(err)
	}
	if _, ok := db.ResolveConstant("Manual"); !ok {
		t.Error("manual generated-only input lost")
	}
	for _, name := range []string{"Orphan", "vbCrLf"} {
		if _, ok := db.ResolveConstant(name); ok {
			t.Errorf("unpublished or embedded declaration leaked: %s", name)
		}
	}
}

func TestReviewCleanKeepsLegacyCaseInsensitiveSuffix(t *testing.T) {
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, "EXCEL.GENERATED.JSON"), []byte(`{}`), 0600); err != nil {
		t.Fatal(err)
	}
	if _, err := Clean(dir); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Stat(dir); !os.IsNotExist(err) {
		t.Fatal("legacy directory not cleaned")
	}
	if ownedPublicationFile("manual.json") || ownedPublicationFile("REFERENCE-INVENTORY.custom.json") {
		t.Fatal("ownership broadened")
	}
}

func TestReviewGeneratedConstantWinsAcrossEnumGroups(t *testing.T) {
	dir := t.TempDir()
	ref := PortableReferences()[1]
	writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"xlUp","library":"Excel","enum_group":"ZDirection","value":"123"}]}`, nil)
	got, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	for name, want := range map[string]string{"xlUp": "123", "Excel.xlUp": "123", "ZDirection.xlUp": "123", "Excel.ZDirection.xlUp": "123", "XlDirection.xlUp": "-4162"} {
		r := got.Symbols.Resolve(name, SymbolValue)
		if r.Constant == nil || r.Constant.Value != want {
			t.Errorf("%s: %+v want %s", name, r.Constant, want)
		}
	}
}
