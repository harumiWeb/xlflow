package typedb

import (
	"crypto/sha256"
	"encoding/hex"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestIncrementalReviewPaddedOutputCannotBypassDigest(t *testing.T) {
	for _, kind := range []string{"missing", "invalid", "mismatch", "matching", "legacy-no-digest"} {
		t.Run(kind, func(t *testing.T) {
			dir := t.TempDir()
			output := "test." + snapshotGeneration + ".generated.json"
			body := []byte(`{"constants":[{"name":"PaddedKnown","library":"TestLib"}]}`)
			if err := os.WriteFile(filepath.Join(dir, output), body, 0600); err != nil {
				t.Fatal(err)
			}
			sum := sha256.Sum256(body)
			coverage := &NamespaceCoverage{SHA256: hex.EncodeToString(sum[:])}
			if kind == "missing" || kind == "legacy-no-digest" {
				coverage = nil
			}
			if kind == "invalid" {
				coverage.SHA256 = "not-a-digest"
			}
			if kind == "mismatch" {
				coverage.SHA256 = strings.Repeat("0", 64)
			}
			m := Manifest{Publication: "generation-v1", Generation: snapshotGeneration, Libraries: []ManifestLibrary{{Name: "TestLib", LibID: snapshotGUID, Major: 1, Output: " \t" + output + " \t", NamespaceCoverage: coverage}}}
			if kind == "legacy-no-digest" {
				m.Publication = ""
				m.Generation = ""
			}
			if err := WriteManifest(dir, m); err != nil {
				t.Fatal(err)
			}
			valid := kind == "matching" || kind == "legacy-no-digest"
			runtime, err := LoadForRuntime(dir)
			if err != nil {
				t.Fatal(err)
			}
			if _, ok := runtime.DB.ResolveConstant("PaddedKnown"); ok != valid {
				t.Errorf("runtime selected unbound bytes=%v want %v", ok, valid)
			}
			if !valid && (runtime.Complete || runtime.Generated) {
				t.Error("unbound selected output marked complete/generated")
			}
			generated, err := LoadGenerated(dir)
			if valid {
				if err != nil {
					t.Fatal(err)
				}
				if _, ok := generated.ResolveConstant("PaddedKnown"); !ok {
					t.Error("normalized legacy/matching positive lost")
				}
			} else if err == nil {
				t.Error("generated-only accepted unchecked selected output")
			}
		})
	}
}

func TestIncrementalReviewInvalidDirectIdentityFields(t *testing.T) {
	for _, change := range []func(*Reference){func(r *Reference) { r.Minor = -1 }, func(r *Reference) { r.LCID = -1 }, func(r *Reference) { r.Name = " \t" }} {
		dir := t.TempDir()
		ref := Reference{Name: "TestLib", LibID: snapshotGUID, Major: 1}
		change(&ref)
		writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"InvalidKnown","library":"TestLib"}]}`, &NamespaceCoverage{Types: true, Values: true, Evidence: "synthetic"})
		m, err := ReadManifest(dir)
		if err != nil {
			t.Fatal(err)
		}
		m.Libraries[0].LCID = ref.LCID
		if err := WriteManifest(dir, m); err != nil {
			t.Fatal(err)
		}
		got, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		if got.Symbols.Resolve("Missing", SymbolValue).State != Incomplete || got.Complete {
			t.Errorf("invalid identity established absence: %+v", ref)
		}
		if sameReference(ref, ref) {
			t.Errorf("invalid identity matched itself: %+v", ref)
		}
	}
}

func TestIncrementalReviewGeneratedValuesPrecedePortableMembers(t *testing.T) {
	dir := t.TempDir()
	vba := PortableReferences()[0]
	writeProjectMetadata(t, dir, vba, `{"constants":[{"name":"Abs","library":"VBA","value":"123"}]}`, nil)
	got, err := LoadForProject(dir, ReferenceInventory{References: []Reference{vba}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"Abs", "VBA.Abs"} {
		r := got.Symbols.Resolve(name, SymbolValue)
		if r.Constant == nil || r.Constant.Value != "123" {
			t.Errorf("generated constant hidden by portable member: %s %+v", name, r)
		}
	}
	if got.Symbols.Resolve("CStr", SymbolValue).State != Resolved {
		t.Error("nonconflicting portable positive lost")
	}
	first := Reference{Name: "First", LibID: "{22222222-2222-3333-4444-555555555555}", Major: 1}
	if err := os.WriteFile(filepath.Join(dir, "first.json"), []byte(`{"constants":[{"name":"Abs","library":"First","value":"456"}]}`), 0600); err != nil {
		t.Fatal(err)
	}
	m, err := ReadManifest(dir)
	if err != nil {
		t.Fatal(err)
	}
	m.Libraries = append(m.Libraries, ManifestLibrary{Name: first.Name, LibID: first.LibID, Major: 1, Output: "first.json"})
	if err := WriteManifest(dir, m); err != nil {
		t.Fatal(err)
	}
	for _, refs := range [][]Reference{{first, vba}, {vba, first}} {
		got, err := LoadForProject(dir, ReferenceInventory{References: refs, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		want := "123"
		if refs[0].Name == "First" {
			want = "456"
		}
		if r := got.Symbols.Resolve("Abs", SymbolValue); r.Constant == nil || r.Constant.Value != want {
			t.Errorf("earlier reference lost: %+v", r)
		}
	}
}
