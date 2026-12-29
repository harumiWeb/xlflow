package typedb

import "testing"

func TestExcelWorkbookChangeHistoryBatchScope(t *testing.T) {
	for _, scope := range []string{"matching", "none", "version", "locale", "broken"} {
		t.Run(scope, func(t *testing.T) {
			ref := PortableReferences()[1]
			switch scope {
			case "version":
				ref.Minor++
			case "locale":
				ref.LCID = 1033
			case "broken":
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
			for _, name := range []string{"MultiUserEditing", "KeepChangeHistory", "HighlightChangesOnScreen", "ListChangesOnNewSheet", "ShowConflictHistory"} {
				member, ok := loaded.DB.ResolveMember("Excel.Workbook", name)
				if scope != "matching" {
					if ok {
						t.Fatalf("inapplicable scope gained %s", name)
					}
					continue
				}
				if !ok || member.ReturnType != "Boolean" || member.ReadOnly != (name == "MultiUserEditing") || member.WriteOnly || len(member.Parameters) != 0 {
					t.Fatalf("%s: %+v", name, member)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownWorkbookHistorySetting", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if scope == "matching" {
				for name, typ := range map[string]string{"CodeName": "String", "ReadOnly": "Boolean", "CheckCompatibility": "Boolean"} {
					member, ok := loaded.DB.ResolveMember("Excel.Workbook", name)
					if !ok || member.ReturnType != typ || member.ReadOnly != (name != "CheckCompatibility") {
						t.Fatalf("existing state changed: %s: %+v", name, member)
					}
				}
				edge, ok := loaded.DB.ResolveMember("Excel.Application", "ActiveWorkbook")
				if !ok || edge.ReturnType != "Excel.Workbook" || len(edge.Parameters) != 0 {
					t.Fatalf("existing receiver edge changed: %+v", edge)
				}
			}
		})
	}
}
