package typedb

import (
	"encoding/json"
	"os"
	"path/filepath"
	"testing"
)

func TestVBIDEComponentTypeScopesAndAuthority(t *testing.T) {
	for _, mode := range []string{"unscoped", "NoRef", "unknown VBIDE", "unknown version", "LCID mismatch", "broken", "unrelated"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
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
			var result LoadResult
			var err error
			if mode == "unscoped" {
				result, err = LoadForRuntime(dir)
			} else {
				result, err = LoadForProject(dir, ReferenceInventory{References: refs, Complete: true})
			}
			if err != nil {
				t.Fatal(err)
			}
			_, member := result.DB.ResolveMember("VBIDE.VBComponent", "Type")
			_, constant := result.DB.ResolveConstant("vbext_ct_MSForm")
			_, enum := result.DB.ResolveType("VBIDE.vbext_ComponentType")
			if member != (mode == "unscoped") || constant != (mode == "unscoped") || enum != (mode == "unscoped") {
				t.Fatalf("scope leak %s %t/%t/%t", mode, member, constant, enum)
			}
			if mode != "unscoped" {
				if result.Complete {
					t.Fatal("partial became complete")
				}
				for _, name := range []string{"VBIDE.VBComponent", "VBIDE.vbext_ComponentType", "vbext_ct_MSForm", "VBIDE.vbext_ct_MSForm"} {
					if result.Symbols.Resolve(name, SymbolAny).State != Incomplete {
						t.Fatal(name)
					}
				}
			}
			b, _ := json.Marshal(map[string]any{"mode": mode, "member": member, "constant": constant, "enum": enum, "complete": result.Complete})
			t.Log("B2_SCOPE " + string(b))
		})
	}
	ref := Reference{Name: "VBIDE", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 99, Minor: 1, LCID: 1041}
	for _, typ := range []string{"Object", "Long", "String", "omitted"} {
		t.Run("local "+typ, func(t *testing.T) {
			dir := t.TempDir()
			properties := []map[string]any{}
			if typ != "omitted" {
				properties = append(properties, map[string]any{"name": "Type", "return_type": typ, "read_only": false, "summary": "LOCAL_TYPE"})
			}
			body, _ := json.Marshal(map[string]any{"types": []any{map[string]any{"name": "VBIDE.VBComponent", "library": "VBIDE", "source": "typelib", "confidence": "generated", "kind": "class", "properties": properties}}, "constants": []any{map[string]any{"name": "vbext_ct_MSForm", "library": "VBIDE", "enum_group": "vbext_ComponentType", "type": "Long", "value": "300"}}})
			if err := os.WriteFile(filepath.Join(dir, "ado.generated.json"), body, 0600); err != nil {
				t.Fatal(err)
			}
			if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, LCID: ref.LCID, Output: "ado.generated.json"}}}); err != nil {
				t.Fatal(err)
			}
			scoped, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			member, found := scoped.DB.ResolveMember("VBIDE.VBComponent", "Type")
			if typ == "omitted" {
				if found {
					t.Fatal("embedded filled missing local Type")
				}
			} else if !found || member.ReturnType != typ || member.ReadOnly || member.Summary != "LOCAL_TYPE" {
				t.Fatalf("local replaced %+v", member)
			}
			cv, _ := scoped.DB.ResolveConstant("vbext_ct_MSForm")
			if cv.Value != "300" {
				t.Fatal(cv)
			}
			if _, ok := scoped.DB.ResolveConstant("vbext_ct_Document"); ok {
				t.Fatal("missing local constant filled")
			}
			portable, err := LoadEmbeddedForProject(ReferenceInventory{References: []Reference{ref}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			if _, ok := portable.DB.ResolveMember("VBIDE.VBComponent", "Type"); ok {
				t.Fatal("portable read local cache")
			}
			legacy, err := LoadForRuntime(dir)
			if err != nil {
				t.Fatal(err)
			}
			m, ok := legacy.DB.ResolveMember("VBIDE.VBComponent", "Type")
			if !ok || m.ReturnType != "VBIDE.vbext_ComponentType" || !m.ReadOnly {
				t.Fatalf("legacy curated delta %+v", m)
			}
			obs := map[string]any{"localReturn": typ, "scopedMember": member, "scopedFound": found, "scopedValue": cv.Value, "legacyMember": m}
			for _, name := range []string{"vbext_ct_MSForm"} {
				v, _ := legacy.DB.ResolveConstant(name)
				candidate := legacy.DB.ResolveConstants(name)
				var all []string
				for _, x := range legacy.DB.AllConstantsList() {
					if x.Name == name {
						all = append(all, x.Value)
					}
				}
				obs[name] = map[string]any{"map": v.Value, "candidates": candidate, "allValues": all}
				want := "3"
				first := "300"
				if v.Value != want || len(candidate) != 1 || candidate[0].Value != first || len(all) != 1 || all[0] != first {
					t.Fatal(obs)
				}
			}
			b, _ := json.Marshal(obs)
			t.Log("B2_AUTHORITY " + string(b))
		})
	}
}

func TestVBIDEComponentTypeExplicitMetadataAndReferenceOrder(t *testing.T) {
	ref := Reference{Name: "VBIDE", LibID: "{0002E157-0000-0000-C000-000000000046}", Major: 2, Minor: 5}
	other := Reference{Name: "Other", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	dir := t.TempDir()
	for name, body := range map[string]string{
		"ado.generated.json":   `{"types":[{"name":"VBIDE.VBComponent","library":"VBIDE","properties":[{"name":"ProvidedOnly","return_type":"String"}]}],"constants":[{"name":"vbext_ct_MSForm","library":"VBIDE","type":"Long","value":"4"}]}`,
		"other.generated.json": `{"types":[{"name":"Other.VBComponent","library":"Other"}],"constants":[{"name":"vbext_ct_MSForm","library":"Other","type":"Long","value":"8"}]}`,
	} {
		if err := os.WriteFile(filepath.Join(dir, name), []byte(body), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{
		{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "ado.generated.json"},
		{Name: other.Name, LibID: other.LibID, Major: other.Major, Minor: other.Minor, Output: "other.generated.json"},
	}}); err != nil {
		t.Fatal(err)
	}
	for _, refs := range [][]Reference{{ref, other}, {other, ref}} {
		result, err := LoadForProject(dir, ReferenceInventory{References: refs, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		if got := result.Symbols.Resolve("VBComponent", SymbolType); got.State != Resolved || got.Library != refs[0].Name {
			t.Fatalf("reference order: %+v", got)
		}
		if _, ok := result.DB.ResolveMember("VBIDE.VBComponent", "ProvidedOnly"); !ok {
			t.Fatal("explicit metadata lost")
		}
		if _, ok := result.DB.ResolveMember("VBIDE.VBComponent", "Export"); ok {
			t.Fatal("embedded data supplemented scoped authority")
		}
		if got := result.Symbols.Resolve("VBIDE.vbext_ct_MSForm", SymbolValue); got.State != Resolved || got.Library != "VBIDE" {
			t.Fatalf("qualified explicit symbol lost: %+v", got)
		}
		for _, c := range result.DB.ResolveConstants("vbext_ct_MSForm") {
			if c.Library == "VBIDE" && c.Value != "4" {
				t.Fatalf("explicit value replaced: %+v", c)
			}
		}
	}
}
