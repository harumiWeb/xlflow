package typedb

import (
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestScriptingGetFileNameScopesAndAuthority(t *testing.T) {
	for _, mode := range []string{"unscoped", "NoRef", "unknown Scripting", "unknown version", "LCID mismatch", "broken", "unrelated"} {
		t.Run(mode, func(t *testing.T) {
			ref := Reference{Name: "Scripting", LibID: "{420B2830-E718-11CF-893D-00A0C9054228}", Major: 1}
			var refs []Reference
			switch mode {
			case "unscoped", "NoRef":
			case "unknown version":
				ref.Major = 0
				refs = []Reference{ref}
			case "LCID mismatch":
				ref.LCID = 1033
				refs = []Reference{ref}
			case "broken":
				ref.Broken = true
				refs = []Reference{ref}
			case "unrelated":
				refs = PortableReferences()
			default:
				refs = []Reference{ref}
			}
			var got LoadResult
			var err error
			if mode == "unscoped" {
				got, err = LoadForRuntime(t.TempDir())
			} else {
				got, err = LoadForProject(t.TempDir(), ReferenceInventory{References: refs, Complete: true})
			}
			if err != nil {
				t.Fatal(err)
			}
			m, found := got.DB.ResolveMember("Scripting.FileSystemObject", "GetFileName")
			if found != (mode == "unscoped") {
				t.Fatalf("scope leak %s %+v", mode, m)
			}
			if found && (m.ReturnType != "String" || len(m.Parameters) != 1 || m.Parameters[0].Name != "pathspec" || m.Parameters[0].Type != "Variant" || m.Parameters[0].Optional || m.Parameters[0].ParamArray) {
				t.Fatalf("conservative signature %+v", m)
			}
			if mode != "unscoped" && (got.Complete || got.Symbols.Resolve("Scripting.FileSystemObject", SymbolType).State != Incomplete) {
				t.Fatal("partial became complete/absent")
			}
			t.Logf("C1_SCOPE %s found=%v", mode, found)
		})
	}
	ref := Reference{Name: "Scripting", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 99, Minor: 1, LCID: 1041}
	for _, ret := range []string{"Object", "Long", "String", "omitted"} {
		for _, optional := range []bool{false, true} {
			for _, paramarray := range []bool{false, true} {
				t.Run(ret+map[bool]string{false: " required", true: " optional"}[optional]+map[bool]string{false: " scalar", true: " array"}[paramarray], func(t *testing.T) {
					dir := t.TempDir()
					methods := []map[string]any{}
					if ret != "omitted" {
						methods = append(methods, map[string]any{"name": "GetFileName", "return_type": ret, "summary": "LOCAL_METHOD", "read_only": optional, "write_only": optional, "default": optional, "parameters": []any{map[string]any{"name": "localArg", "type": "String", "optional": optional, "param_array": paramarray}}})
					}
					body, _ := json.Marshal(map[string]any{"types": []any{map[string]any{"name": "Scripting.FileSystemObject", "library": "Scripting", "source": "typelib", "confidence": "generated", "kind": "class", "summary": "LOCAL_TYPE", "methods": methods}}})
					file := filepath.Join(dir, "local.json")
					if err := os.WriteFile(file, body, 0600); err != nil {
						t.Fatal(err)
					}
					if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, LCID: ref.LCID, Output: "local.json"}}}); err != nil {
						t.Fatal(err)
					}
					baseline, err := vbadb.LoadFiles(file)
					if err != nil {
						t.Fatal(err)
					}
					wantType, _ := baseline.ResolveType("Scripting.FileSystemObject")
					scoped, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
					if err != nil {
						t.Fatal(err)
					}
					gotType, _ := scoped.DB.ResolveType("Scripting.FileSystemObject")
					if !reflect.DeepEqual(wantType, gotType) {
						t.Fatalf("local type/member fields replaced\nwant%+v\ngot%+v", wantType, gotType)
					}
					portable, err := LoadEmbeddedForProject(ReferenceInventory{References: []Reference{ref}, Complete: true})
					if err != nil {
						t.Fatal(err)
					}
					if _, ok := portable.DB.ResolveMember("Scripting.FileSystemObject", "GetFileName"); ok {
						t.Fatal("portable cache leak")
					}
					legacy, err := LoadForRuntime(dir)
					if err != nil {
						t.Fatal(err)
					}
					m, ok := legacy.DB.ResolveMember("Scripting.FileSystemObject", "GetFileName")
					if !ok {
						t.Fatal("legacy missing")
					}
					if ret != "omitted" && paramarray {
						want, _ := baseline.ResolveMember("Scripting.FileSystemObject", "GetFileName")
						if !reflect.DeepEqual(m, want) {
							t.Fatalf("legacy lost more expressive ParamArray %+v", m)
						}
					} else if m.ReturnType != "String" || len(m.Parameters) != 1 || m.Parameters[0].Optional || m.Parameters[0].Type != "Variant" {
						t.Fatalf("curated same-arity/fill delta %+v", m)
					}
					t.Logf("C1_AUTHORITY return=%s optional=%v paramarray=%v", ret, optional, paramarray)
				})
			}
		}
	}
}
func TestScriptingGetFileNameReferenceOrder(t *testing.T) {
	dir := t.TempDir()
	refs := []Reference{{Name: "Scripting", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}, {Name: "Other", LibID: "{22222222-2222-2222-2222-222222222222}", Major: 1}}
	var libs []ManifestLibrary
	for _, ref := range refs {
		body, _ := json.Marshal(map[string]any{"types": []any{map[string]any{"name": ref.Name + ".FileSystemObject", "library": ref.Name, "methods": []any{map[string]any{"name": "GetFileName", "return_type": "Long", "summary": ref.Name}}}}})
		name := ref.Name + ".json"
		if err := os.WriteFile(filepath.Join(dir, name), body, 0600); err != nil {
			t.Fatal(err)
		}
		libs = append(libs, ManifestLibrary{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Output: name})
	}
	if err := WriteManifest(dir, Manifest{Libraries: libs}); err != nil {
		t.Fatal(err)
	}
	for _, order := range [][]Reference{refs, {refs[1], refs[0]}} {
		got, err := LoadForProject(dir, ReferenceInventory{References: order, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		if resolved := got.Symbols.Resolve("FileSystemObject", SymbolType); resolved.State != Resolved || resolved.Library != order[0].Name {
			t.Fatalf("order %+v", resolved)
		}
		for _, lib := range []string{"Scripting", "Other"} {
			m, found := got.DB.ResolveMember(lib+".FileSystemObject", "GetFileName")
			if !found || m.ReturnType != "Long" || m.Summary != lib {
				t.Fatalf("qualified authority %+v", m)
			}
		}
	}
}
