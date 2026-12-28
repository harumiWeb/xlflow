package typedb

import "testing"

func TestExcelNamesCreationAndVisibilityScope(t *testing.T) {
	for _, scope := range []string{"matching", "none", "version", "locale", "broken"} {
		t.Run(scope, func(t *testing.T) {
			ref := PortableReferences()[1]
			if scope == "version" {
				ref.Minor++
			}
			if scope == "locale" {
				ref.LCID = 1033
			}
			if scope == "broken" {
				ref.Broken = true
			}
			refs := []Reference{ref}
			if scope == "none" {
				refs = nil
			}
			loaded, err := LoadEmbeddedForProject(ReferenceInventory{References: refs, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			if scope != "matching" {
				if loaded.Symbols.Resolve("Excel.Names", SymbolType).State != Incomplete {
					t.Fatal("inapplicable profile gained Names")
				}
				return
			}
			add, ok := loaded.DB.ResolveMember("Excel.Names", "Add")
			names := []string{"Name", "RefersTo", "Visible", "MacroType", "ShortcutKey", "Category", "NameLocal", "RefersToLocal", "CategoryLocal", "RefersToR1C1", "RefersToR1C1Local"}
			if !ok || add.ReturnType != "Excel.Name" || add.Default || len(add.Parameters) != len(names) {
				t.Fatalf("Add: %+v", add)
			}
			for i, p := range add.Parameters {
				if p.Name != names[i] || p.Type != "Variant" || !p.Optional {
					t.Fatalf("parameter %d: %+v", i, p)
				}
			}
			visible, ok := loaded.DB.ResolveMember("Excel.Name", "Visible")
			if !ok || visible.ReturnType != "Boolean" || visible.ReadOnly || visible.WriteOnly || len(visible.Parameters) != 0 {
				t.Fatalf("Visible: %+v", visible)
			}
			item, _ := loaded.DB.ResolveMember("Excel.Names", "Item")
			if !item.Default || item.ReturnType != "Excel.Name" || len(item.Parameters) != 1 || item.Parameters[0].Optional {
				t.Fatalf("legacy Item: %+v", item)
			}
			rangeMember, _ := loaded.DB.ResolveMember("Excel.Name", "RefersToRange")
			if rangeMember.ReturnType != "Excel.Range" {
				t.Fatalf("legacy range: %+v", rangeMember)
			}
			for _, receiver := range []string{"Excel.ListRows", "Excel.ListColumns", "Excel.ListObjects"} {
				count, _ := loaded.DB.ResolveMember(receiver, "Count")
				if count.ReturnType != "Long" {
					t.Fatalf("Count correction changed: %+v", count)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownNamesValue", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog proved absence")
			}
		})
	}
}
