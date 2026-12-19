package typedb

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestReviewSymbolAnyRespectsCrossKindPriority(t *testing.T) {
	dir := t.TempDir()
	refs := []Reference{{Name: "First", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}, {Name: "Second", LibID: "{22222222-2222-2222-2222-222222222222}", Major: 1}}
	for i, ref := range refs {
		body := `{"types":[{"name":"First.Widget","library":"First"}]}`
		if i == 1 {
			body = `{"constants":[{"name":"Widget","library":"Second","value":"1"}]}`
		}
		if err := os.WriteFile(filepath.Join(dir, ref.Name+".json"), []byte(body), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	manifest := Manifest{}
	for _, ref := range refs {
		body, err := os.ReadFile(filepath.Join(dir, ref.Name+".json"))
		if err != nil {
			t.Fatal(err)
		}
		sum := sha256.Sum256(body)
		manifest.Libraries = append(manifest.Libraries, ManifestLibrary{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Output: ref.Name + ".json", NamespaceCoverage: &NamespaceCoverage{Types: true, Values: true, Evidence: "fixture:all", SHA256: hex.EncodeToString(sum[:])}})
	}
	if err := WriteManifest(dir, manifest); err != nil {
		t.Fatal(err)
	}
	for _, ordered := range [][]Reference{refs, {refs[1], refs[0]}} {
		r, err := LoadForProject(dir, ReferenceInventory{References: ordered, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		if !r.Complete {
			t.Fatal("priority control requires complete metadata")
		}
		if got := r.Symbols.Resolve("Widget", SymbolAny); got.Library != ordered[0].Name {
			t.Errorf("any priority: %+v want %s", got, ordered[0].Name)
		}
		if got := r.Symbols.Resolve("Widget", SymbolType); got.Type == nil || got.Library != "First" {
			t.Errorf("type control: %+v", got)
		}
		if got := r.Symbols.Resolve("Widget", SymbolValue); got.Constant == nil || got.Library != "Second" {
			t.Errorf("value control: %+v", got)
		}
	}
}

func TestReviewResolverOwnsMetadata(t *testing.T) {
	dir := t.TempDir()
	ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	// Construct metadata through its types rather than making schema keys look
	// like structured error-code literals to the repository's source inventory.
	body, marshalErr := json.Marshal(map[string]any{
		"types": []vbadb.TypeInfo{{Name: "TestLib.Widget", Library: "TestLib", Aliases: []string{"Alias"}, AssignableTo: []string{"TestLib.Parent"}, GlobalNamespace: true,
			Properties: []vbadb.MemberInfo{{Name: "P", Parameters: []vbadb.ParamInfo{{Name: "arg"}}}},
			Methods:    []vbadb.MemberInfo{{Name: "M", Parameters: []vbadb.ParamInfo{{Name: "arg"}}}},
			Events:     []vbadb.MemberInfo{{Name: "E", Parameters: []vbadb.ParamInfo{{Name: "arg"}}}},
		}},
		"constants": []vbadb.ConstantInfo{{Name: "Known", Library: "TestLib", Value: "1"}},
	})
	if marshalErr != nil {
		t.Fatal(marshalErr)
	}
	writeProjectMetadata(t, dir, ref, string(body), nil)
	r, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}})
	if err != nil {
		t.Fatal(err)
	}
	key := r.Symbols.CacheKey()
	got := r.Symbols.Resolve("Widget", SymbolType)
	got.Type.Name = "changed"
	got.Type.Aliases[0] = "changed"
	got.Type.AssignableTo[0] = "changed"
	got.Type.Properties[0].Parameters[0].Name = "changed"
	got.Type.Methods[0].Parameters[0].Name = "changed"
	got.Type.Events[0].Parameters[0].Name = "changed"
	c := r.Symbols.Resolve("Known", SymbolValue)
	c.Constant.Value = "changed"
	g := r.Symbols.Resolve("M", SymbolValue)
	g.Global.Parameters[0].Name = "changed"
	typ := r.DB.Types["testlib.widget"]
	typ.Methods[0].Name = "changed-through-DB"
	again := r.Symbols.Resolve("Widget", SymbolType)
	if again.Type.Name != "TestLib.Widget" || again.Type.Aliases[0] != "Alias" || again.Type.AssignableTo[0] != "TestLib.Parent" || again.Type.Properties[0].Parameters[0].Name != "arg" || again.Type.Methods[0].Name != "M" || again.Type.Methods[0].Parameters[0].Name != "arg" || again.Type.Events[0].Parameters[0].Name != "arg" {
		t.Errorf("caller mutated cached type: %+v", again.Type)
	}
	if r.Symbols.Resolve("Known", SymbolValue).Constant.Value != "1" || r.Symbols.Resolve("M", SymbolValue).Global.Parameters[0].Name != "arg" {
		t.Error("caller mutated cached constant/global")
	}
	if key != r.Symbols.CacheKey() {
		t.Error("read-only cache identity changed")
	}
}

func TestReviewRefreshCannotMixIdentity(t *testing.T) {
	for _, mode := range []string{"manifest replaced", "manifest removed", "digest mismatch"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
			ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
			var coverage *NamespaceCoverage
			if mode == "digest mismatch" {
				coverage = &NamespaceCoverage{Types: true, Values: true, Evidence: "fixture:all"}
			}
			writeProjectMetadata(t, dir, ref, `{"constants":[{"name":"OldName","library":"TestLib"}]}`, coverage)
			replaced := false
			read := func(path string) ([]byte, error) {
				if filepath.Base(path) == "library.generated.json" && !replaced {
					replaced = true
					if err := os.WriteFile(path, []byte(`{"constants":[{"name":"NewVersionOnly","library":"TestLib"}]}`), 0o644); err != nil {
						t.Fatal(err)
					}
					switch mode {
					case "manifest replaced":
						if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: 2, Output: "library.generated.json"}}}); err != nil {
							t.Fatal(err)
						}
					case "manifest removed":
						if err := os.Remove(ManifestPath(dir)); err != nil {
							t.Fatal(err)
						}
					}
				}
				return os.ReadFile(path)
			}
			r, err := loadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true}, read)
			if err != nil {
				t.Fatal(err)
			}
			if got := r.Symbols.Resolve("NewVersionOnly", SymbolValue); got.State != Incomplete {
				t.Errorf("mixed old reference/new output: %+v", got)
			}
			if r.Generated || r.Complete || len(r.GeneratedFiles) > 0 {
				t.Errorf("mixed generation accepted: generated=%v complete=%v", r.Generated, r.Complete)
			}
			if !strings.Contains(strings.Join(r.Warnings, "\n"), "generated") {
				t.Error("no snapshot/digest warning")
			}
		})
	}
}

func TestReviewOwnedResultsConcurrent(t *testing.T) {
	r, err := LoadForProject(t.TempDir(), ReferenceInventory{References: PortableReferences()})
	if err != nil {
		t.Fatal(err)
	}
	var wg sync.WaitGroup
	for i := 0; i < 6; i++ {
		wg.Add(1)
		go func() {
			defer wg.Done()
			for j := 0; j < 30; j++ {
				got := r.Symbols.Resolve("Abs", SymbolValue)
				got.Global.Parameters[0].Name = "caller"
			}
		}()
	}
	wg.Wait()
	if got := r.Symbols.Resolve("Abs", SymbolValue); got.Global.Parameters[0].Name != "Number" {
		t.Error("concurrent caller edits leaked")
	}
}
