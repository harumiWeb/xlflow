package typedb

import (
	"encoding/json"
	"os"
	"path/filepath"
	"testing"
)

func TestVBIDEProjectFileNameScopesAndAuthority(t *testing.T) {
	for _, mode := range []string{"unscoped", "NoRef", "unknown VBIDE", "unknown version", "LCID mismatch", "broken", "unrelated"} {
		t.Run(mode, func(t *testing.T) {
			ref := Reference{Name: "VBIDE", LibID: "{0002E157-0000-0000-C000-000000000046}", Major: 2, Minor: 5}
			var refs []Reference
			switch mode {
			case "unscoped", "NoRef":
			case "unknown version":
				ref.Major = 0
				ref.Minor = 0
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
			m, found := got.DB.ResolveMember("VBIDE.VBProject", "FileName")
			if found != (mode == "unscoped") {
				t.Fatalf("scope leak %s %+v", mode, m)
			}
			if found && (m.ReturnType != "String" || !m.ReadOnly || len(m.Parameters) != 0) {
				t.Fatalf("metadata %+v", m)
			}
			if mode != "unscoped" && (got.Complete || got.Symbols.Resolve("VBIDE.VBProject", SymbolType).State != Incomplete) {
				t.Fatal("partial became complete/absent")
			}
			t.Logf("B3_SCOPE %s found=%v complete=%v", mode, found, got.Complete)
		})
	}
	ref := Reference{Name: "VBIDE", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 99, Minor: 1, LCID: 1041}
	for _, ret := range []string{"Object", "Long", "String", "omitted"} {
		for _, ro := range []bool{false, true} {
			t.Run(ret+map[bool]string{false: " writable", true: " RO"}[ro], func(t *testing.T) {
				dir := t.TempDir()
				props := []map[string]any{}
				if ret != "omitted" {
					props = append(props, map[string]any{"name": "FileName", "return_type": ret, "read_only": ro, "summary": "LOCAL_FILENAME"})
				}
				body, _ := json.Marshal(map[string]any{"types": []any{map[string]any{"name": "VBIDE.VBProject", "library": "VBIDE", "source": "typelib", "confidence": "generated", "properties": props}}})
				if err := os.WriteFile(filepath.Join(dir, "local.json"), body, 0600); err != nil {
					t.Fatal(err)
				}
				if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, LCID: ref.LCID, Output: "local.json"}}}); err != nil {
					t.Fatal(err)
				}
				scoped, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
				if err != nil {
					t.Fatal(err)
				}
				m, found := scoped.DB.ResolveMember("VBIDE.VBProject", "FileName")
				if ret == "omitted" {
					if found {
						t.Fatal("missing local filled")
					}
				} else if !found || m.ReturnType != ret || m.ReadOnly != ro || m.Summary != "LOCAL_FILENAME" {
					t.Fatalf("local authority %+v", m)
				}
				portable, err := LoadEmbeddedForProject(ReferenceInventory{References: []Reference{ref}, Complete: true})
				if err != nil {
					t.Fatal(err)
				}
				if _, ok := portable.DB.ResolveMember("VBIDE.VBProject", "FileName"); ok {
					t.Fatal("portable local leak")
				}
				legacy, err := LoadForRuntime(dir)
				if err != nil {
					t.Fatal(err)
				}
				m, ok := legacy.DB.ResolveMember("VBIDE.VBProject", "FileName")
				if !ok || m.ReturnType != "String" || !m.ReadOnly {
					t.Fatalf("unscoped curated delta %+v", m)
				}
				t.Logf("B3_AUTHORITY return=%s localRO=%v scopedFound=%v legacy=%+v", ret, ro, found, m)
			})
		}
	}
}
func TestVBIDEProjectFileNameReferenceOrder(t *testing.T) {
	dir := t.TempDir()
	refs := []Reference{{Name: "VBIDE", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}, {Name: "Other", LibID: "{22222222-2222-2222-2222-222222222222}", Major: 1}}
	var libs []ManifestLibrary
	for _, ref := range refs {
		body, _ := json.Marshal(map[string]any{"types": []any{map[string]any{"name": ref.Name + ".VBProject", "library": ref.Name, "properties": []any{map[string]any{"name": "FileName", "return_type": "Long", "summary": ref.Name}}}}})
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
		if resolved := got.Symbols.Resolve("VBProject", SymbolType); resolved.State != Resolved || resolved.Library != order[0].Name {
			t.Fatalf("order %+v", resolved)
		}
		for _, lib := range []string{"VBIDE", "Other"} {
			m, found := got.DB.ResolveMember(lib+".VBProject", "FileName")
			if !found || m.ReturnType != "Long" || m.Summary != lib || m.ReadOnly {
				t.Fatalf("qualified authority %+v", m)
			}
		}
	}
}
