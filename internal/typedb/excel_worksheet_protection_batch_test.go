package typedb

import "testing"

func TestExcelWorksheetProtectionBatchScope(t *testing.T) {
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
			for _, name := range []string{"ProtectDrawingObjects", "ProtectScenarios", "EnableAutoFilter", "EnableOutlining", "EnablePivotTable"} {
				member, ok := loaded.DB.ResolveMember("Excel.Worksheet", name)
				if scope != "matching" {
					if ok {
						t.Fatalf("inapplicable scope gained %s", name)
					}
					continue
				}
				readOnly := name == "ProtectDrawingObjects" || name == "ProtectScenarios"
				if !ok || member.ReturnType != "Boolean" || member.ReadOnly != readOnly || member.WriteOnly || len(member.Parameters) != 0 {
					t.Fatalf("%s: %+v", name, member)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownWorksheetProtectionStateValue", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if scope == "matching" {
				for _, name := range []string{"ProtectContents", "FilterMode"} {
					member, ok := loaded.DB.ResolveMember("Excel.Worksheet", name)
					if !ok || member.ReturnType != "Boolean" || !member.ReadOnly {
						t.Fatalf("existing state changed: %s: %+v", name, member)
					}
				}
			}
		})
	}
}
