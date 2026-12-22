package typedb

import "testing"

func TestEmbeddedPolicyNeverReadsCacheAndPreservesReferenceBoundaries(t *testing.T) {
	for _, change := range []string{"exact", "version", "lcid", "broken", "incomplete inventory"} {
		t.Run(change, func(t *testing.T) {
			inventory := ReferenceInventory{References: PortableReferences(), Complete: true}
			switch change {
			case "version":
				inventory.References[1].Minor++
			case "lcid":
				inventory.References[1].LCID++
			case "broken":
				inventory.References[1].Broken = true
			case "incomplete inventory":
				inventory.Complete = false
			}
			result, err := loadForProjectPolicy("must-not-resolve", inventory, func(string) ([]byte, error) { t.Fatal("embedded policy read a generated file"); return nil, nil }, true)
			if err != nil {
				t.Fatal(err)
			}
			want := Resolved
			if change == "version" || change == "lcid" || change == "broken" {
				want = Incomplete
			}
			if got := result.Symbols.Resolve("Excel.Worksheet", SymbolType); got.State != want {
				t.Fatalf("%s: %+v", change, got)
			}
			if result.Generated || result.GeneratedDir != "" || result.GeneratedFiles != nil || result.Complete {
				t.Fatalf("claimed generated/complete metadata: %+v", result)
			}
			if got := result.Symbols.Resolve("NotInPartialCatalog", SymbolAny); got.State != Incomplete {
				t.Fatalf("false absence: %+v", got)
			}
		})
	}
}
