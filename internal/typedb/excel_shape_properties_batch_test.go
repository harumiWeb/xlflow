package typedb

import "testing"

func TestExcelShapePropertyBatchScope(t *testing.T) {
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
			for _, name := range []string{"Left", "Top", "Width", "Height", "Rotation", "Name", "AlternativeText", "Title"} {
				member, ok := loaded.DB.ResolveMember("Excel.Shape", name)
				if scope != "matching" {
					if ok {
						t.Fatalf("inapplicable scope gained %s", name)
					}
					continue
				}
				want := "Single"
				if name == "Name" || name == "AlternativeText" || name == "Title" {
					want = "String"
				}
				if !ok || member.ReturnType != want || member.ReadOnly || member.WriteOnly || len(member.Parameters) != 0 {
					t.Fatalf("%s: %+v", name, member)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownShapePropertyValue", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if scope != "matching" {
				return
			}
			add, _ := loaded.DB.ResolveMember("Excel.Shapes", "AddShape")
			if add.ReturnType != "Excel.Shape" || len(add.Parameters) != 5 || add.Parameters[0].Type != "Office.MsoAutoShapeType" {
				t.Fatalf("factory changed: %+v", add)
			}
			names, _ := loaded.DB.ResolveMember("Excel.Names", "Add")
			if len(names.Parameters) != 11 {
				t.Fatal("Names changed")
			}
			count, _ := loaded.DB.ResolveMember("Excel.ListRows", "Count")
			if count.ReturnType != "Long" {
				t.Fatal("Count correction changed")
			}
		})
	}
}
