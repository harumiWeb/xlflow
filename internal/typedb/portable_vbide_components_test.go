package typedb

import (
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestVBIDEComponentsHistoricalOverlayAndScopedLocalAuthority(t *testing.T) {
	// Owned matching identities are selection probes, never new profile evidence.
	ref := Reference{Name: "VBIDE", LibID: "{0002E157-0000-0000-C000-000000000046}", Major: 5, Minor: 3}
	other := Reference{Name: "Other", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	for _, resultType := range []string{"Object", "Other.Return", "missing"} {
		t.Run(resultType, func(t *testing.T) {
			types := []vbadb.TypeInfo{
				{Name: "VBIDE.VBProject", Library: "VBIDE", Source: "typelib", Confidence: "generated"},
				{Name: "VBIDE.VBComponents", Library: "VBIDE", Source: "typelib", Confidence: "generated"},
				{Name: "VBIDE.VBComponent", Library: "VBIDE", Source: "typelib", Confidence: "generated"},
			}
			if resultType != "missing" {
				types[0].Properties = []vbadb.MemberInfo{{Name: "VBComponents", ReturnType: resultType, Summary: "LOCAL_GETTER"}}
				types[1].Properties = []vbadb.MemberInfo{{Name: "Count", ReturnType: resultType, Summary: "LOCAL_COUNT"}}
				types[1].Methods = []vbadb.MemberInfo{{Name: "Import", ReturnType: resultType, Summary: "LOCAL_IMPORT", Parameters: []vbadb.ParamInfo{{Name: "filename", Type: "String"}}}}
			}
			body, err := json.Marshal(map[string]any{"types": types})
			if err != nil {
				t.Fatal(err)
			}
			dir := t.TempDir()
			for file, data := range map[string][]byte{"vbide.generated.json": body, "other.generated.json": []byte(`{"types":[{"name":"Other.VBComponents","library":"Other"}]}`)} {
				if err := os.WriteFile(filepath.Join(dir, file), data, 0o600); err != nil {
					t.Fatal(err)
				}
			}
			if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{
				{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "vbide.generated.json"},
				{Name: other.Name, LibID: other.LibID, Major: other.Major, Output: "other.generated.json"},
			}}); err != nil {
				t.Fatal(err)
			}
			unscoped, err := LoadForRuntime(dir)
			if err != nil || !unscoped.Generated {
				t.Fatalf("fixture not loaded: %+v %v", unscoped, err)
			}
			for _, target := range []struct{ receiver, name, result string }{
				{"VBIDE.VBProject", "VBComponents", "VBIDE.VBComponents"},
				{"VBIDE.VBComponents", "Import", "VBIDE.VBComponent"},
				{"VBIDE.VBComponents", "Count", "Long"},
				{"VBIDE.VBComponent", "Export", ""},
			} {
				m, found := unscoped.DB.ResolveMember(target.receiver, target.name)
				if !found || m.ReturnType != target.result || m.Summary != "" || m.ReadOnly != (target.name == "Count") {
					t.Fatalf("accepted historical curated correction/fill changed: %+v", m)
				}
			}
			for _, refs := range [][]Reference{{ref, other}, {other, ref}} {
				local, err := LoadForProject(dir, ReferenceInventory{References: refs, Complete: true})
				if err != nil {
					t.Fatal(err)
				}
				if local.Complete {
					t.Fatal("partial local metadata became complete")
				}
				for _, typ := range types {
					got, found := local.DB.ResolveType(typ.Name)
					if !found || !reflect.DeepEqual(got, typ) {
						t.Fatalf("scoped explicit metadata replaced or supplemented: %s %+v", typ.Name, got)
					}
				}
				if got := local.Symbols.Resolve("VBComponents", SymbolType); got.State != Resolved || got.Library != refs[0].Name {
					t.Fatalf("reference order changed: %+v", got)
				}
				if got := local.Symbols.Resolve("VBIDE.VBComponents", SymbolType); got.State != Resolved || got.Library != "VBIDE" {
					t.Fatalf("qualified resolution changed: %+v", got)
				}
			}
		})
	}
}

func TestVBIDEComponentsNoInventedScopedApplicability(t *testing.T) {
	ref := Reference{Name: "VBIDE", LibID: "{0002E157-0000-0000-C000-000000000046}", Major: 5, Minor: 3}
	for _, mode := range []string{"NoRef", "unknown profile", "unknown version", "version mismatch", "LCID mismatch", "broken", "unrelated"} {
		t.Run(mode, func(t *testing.T) {
			refs := []Reference{ref}
			switch mode {
			case "NoRef":
				refs = nil
			case "unknown version":
				refs[0].Major, refs[0].Minor = 0, 0
			case "version mismatch":
				refs[0].Minor++
			case "LCID mismatch":
				refs[0].LCID = 1033
			case "broken":
				refs[0].Broken = true
			case "unrelated":
				refs = PortableReferences()
			}
			loaded, err := LoadForProject(t.TempDir(), ReferenceInventory{References: refs, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			for _, name := range []string{"VBComponents", "VBIDE.VBComponents", "VBComponent", "VBIDE.VBComponent"} {
				if got := loaded.Symbols.Resolve(name, SymbolAny); got.State != Incomplete {
					t.Errorf("new positive leaked: %+v", got)
				}
			}
			if loaded.Complete {
				t.Fatal("partial misses became absence proofs")
			}
			if _, found := loaded.DB.ResolveMember("VBIDE.VBComponents", "Import"); found {
				t.Fatal("unscoped member leaked")
			}
		})
	}
}
