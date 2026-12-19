package typedb

import (
	"fmt"
	"testing"
)

func TestReviewGeneratedAliasSourceDoesNotInheritPortablePriority(t *testing.T) {
	for _, fixture := range []struct {
		name          string
		globalAliases string
		customAliases string
		wantAlias     string
	}{
		{"inherited versus generated", `[]`, `["VBA","Explicit","VBA.Collection","Global","Synth"]`, "VBA.ZCustom"},
		{"both explicitly generated", `["VBA"]`, `["VBA","Explicit","VBA.Collection","Global","Synth"]`, "VBA.Global"},
		{"inherited portable fallback", `[]`, `["Explicit","VBA.Collection","Global","Synth"]`, "VBA.Global"},
	} {
		t.Run(fixture.name, func(t *testing.T) {
			dir := t.TempDir()
			ref := PortableReferences()[0]
			body := fmt.Sprintf(`{"types":[
				{"name":"VBA.Global","library":"VBA","kind":"generated-global","aliases":%s,"methods":[{"name":"LocalGlobal"}]},
				{"name":"VBA.ZCustom","library":"VBA","kind":"generated-custom","aliases":%s},
				{"name":"Synth","library":"VBA","kind":"generated-bare"},
				{"name":"VBA.Canonical","library":"VBA","kind":"generated-literal"}
			]}`, fixture.globalAliases, fixture.customAliases)
			writeProjectMetadata(t, dir, ref, body, nil)
			got, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			for _, row := range []struct{ boundary, query, want string }{
				{"explicit or inherited bare alias", "VBA", fixture.wantAlias},
				{"explicit or inherited qualified alias", "VBA.VBA", fixture.wantAlias},
				{"generated literal canonical", "VBA.Global", "VBA.Global"},
				{"generated canonical short spelling", "Global", "VBA.Global"},
				{"generated explicit bare alias", "Explicit", "VBA.ZCustom"},
				{"generated explicit qualified alias", "VBA.Explicit", "VBA.ZCustom"},
				{"portable canonical outranks generated alias", "VBA.Collection", "VBA.Collection"},
				{"portable short spelling outranks generated alias", "Collection", "VBA.Collection"},
				{"generated bare canonical outranks alias", "Synth", "Synth"},
				{"generated synthesized qualified outranks alias", "VBA.Synth", "Synth"},
				{"generated qualified literal", "VBA.Canonical", "VBA.Canonical"},
				{"generated synthesized short spelling", "Canonical", "VBA.Canonical"},
			} {
				t.Run(row.boundary, func(t *testing.T) {
					result := got.Symbols.Resolve(row.query, SymbolType)
					if result.State != Resolved || result.Type == nil || result.Type.Name != row.want {
						t.Fatalf("%s: got %+v, want %s", row.query, result, row.want)
					}
				})
			}
			global := got.Symbols.Resolve("VBA.Global", SymbolType)
			methods := map[string]bool{}
			for _, member := range global.Type.Methods {
				methods[member.Name] = true
			}
			if !methods["LocalGlobal"] || !methods["Abs"] {
				t.Fatal("resolution target lost merged generated/portable members")
			}
			if got.Symbols.Resolve("Abs", SymbolValue).State != Resolved || got.Symbols.Resolve("MissingAliasFixture", SymbolType).State != Incomplete {
				t.Fatal("portable positive or missing-name uncertainty changed")
			}
		})
	}
}
