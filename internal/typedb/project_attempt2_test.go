package typedb

import (
	"os"
	"path/filepath"
	"testing"
)

func TestAttempt2DeclarationsOutrankNamespaces(t *testing.T) {
	dir := t.TempDir()
	refs := []Reference{{Name: "First", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}, {Name: "Second", LibID: "{22222222-2222-2222-2222-222222222222}", Major: 1}}
	if err := os.WriteFile(filepath.Join(dir, "first.json"), []byte(`{"types":[{"name":"First.Widget","library":"First"}]}`), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "second.json"), []byte(`{"constants":[{"name":"First","library":"Second","value":"1"}]}`), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{{Name: "First", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1, Output: "first.json"}, {Name: "Second", LibID: "{22222222-2222-2222-2222-222222222222}", Major: 1, Output: "second.json"}}}); err != nil {
		t.Fatal(err)
	}
	r, err := LoadForProject(dir, ReferenceInventory{References: refs, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	if got := r.Symbols.Resolve("First", SymbolAny); got.Constant == nil || got.Library != "Second" {
		t.Fatalf("namespace hid declaration: %+v", got)
	}
	if got := r.Symbols.Resolve("Second", SymbolAny); got.State != Resolved || got.Type != nil || got.Constant != nil || got.Global != nil {
		t.Fatalf("namespace fallback control: %+v", got)
	}
}

func TestAttempt2BareTypesHaveQualifiedIndex(t *testing.T) {
	for _, name := range []string{"Widget", "TestLib.Widget"} {
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
			writeProjectMetadata(t, dir, ref, `{"types":[{"name":"`+name+`","library":"TestLib"}]}`, &NamespaceCoverage{Types: true, Values: true, Evidence: "fixture:all"})
			r, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			if !r.Complete {
				t.Fatal("control requires full coverage")
			}
			for _, lookup := range []string{"Widget", "TestLib.Widget"} {
				if got := r.Symbols.Resolve(lookup, SymbolType); got.State != Resolved || got.Type == nil {
					t.Errorf("valid type absent %s: %+v", lookup, got)
				}
			}
			if got := r.Symbols.Resolve("TestLib.Missing", SymbolType); got.State != Absent {
				t.Fatalf("negative control: %+v", got)
			}
		})
	}
}

// This legacy stable-filename producer schedule has no OutputDir lock:
// A output1 -> B cleanup/output2 -> A manifest1. Both reads see manifest1.
func TestAttempt2OldTwoWriterScheduleControl(t *testing.T) {
	dir := t.TempDir()
	ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"VersionOne","library":"TestLib"}]}`, nil)
	if err := os.Remove(ManifestPath(dir)); err != nil {
		t.Fatal(err)
	}
	if err := os.Remove(filepath.Join(dir, "library.generated.json")); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "library.generated.json"), []byte(`{"constants":[{"name":"VersionTwo","library":"TestLib"}]}`), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: 1, Output: "library.generated.json"}}}); err != nil {
		t.Fatal(err)
	}
	r, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	if got := r.Symbols.Resolve("VersionTwo", SymbolValue); got.State != Resolved {
		t.Fatalf("old producer counterexample no longer demonstrated: %+v", got)
	}
}

func TestAttempt2OldManifestCannotReadNewGeneration(t *testing.T) {
	dir := t.TempDir()
	ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"VersionOne","library":"TestLib"}]}`, nil)
	manifest, err := ReadManifest(dir)
	if err != nil {
		t.Fatal(err)
	}
	manifest.Libraries[0].Output = "library.old-generation.generated.json"
	if err := os.Rename(filepath.Join(dir, "library.generated.json"), filepath.Join(dir, manifest.Libraries[0].Output)); err != nil {
		t.Fatal(err)
	}
	if err := WriteManifest(dir, manifest); err != nil {
		t.Fatal(err)
	}
	if err := os.Remove(filepath.Join(dir, manifest.Libraries[0].Output)); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "library.new-generation.generated.json"), []byte(`{"constants":[{"name":"VersionTwo","library":"TestLib"}]}`), 0o644); err != nil {
		t.Fatal(err)
	}
	scoped, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	legacy, err := LoadForRuntime(dir)
	if err != nil {
		t.Fatal(err)
	}
	if scoped.Symbols.Resolve("VersionTwo", SymbolValue).State != Incomplete || scoped.Generated || legacy.Generated || legacy.Complete {
		t.Fatal("old manifest accepted a different generation")
	}
	if _, found := legacy.DB.ResolveConstant("VersionTwo"); found {
		t.Fatal("legacy reader fell through to unverified generation")
	}
}

func TestAttempt2UnpublishedGenerationIsNotLegacyFallback(t *testing.T) {
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, "excel.1234567890abcdef1234567890abcdef.generated.json"), []byte(`{"constants":[{"name":"UnpublishedVersion","library":"Excel"}]}`), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "manual.generated.json"), []byte(`{"constants":[{"name":"LegacyManual","library":"Manual"}]}`), 0o644); err != nil {
		t.Fatal(err)
	}
	r, err := LoadForRuntime(dir)
	if err != nil {
		t.Fatal(err)
	}
	if _, ok := r.DB.ResolveConstant("UnpublishedVersion"); ok {
		t.Error("unpublished generation loaded without its manifest")
	}
	if _, ok := r.DB.ResolveConstant("LegacyManual"); !ok {
		t.Error("stable legacy positive compatibility lost")
	}
	if r.Complete {
		t.Error("manifest-free fallback must remain incomplete")
	}
}
