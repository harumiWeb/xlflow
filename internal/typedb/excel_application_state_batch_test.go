package typedb

import "testing"

func TestExcelApplicationStateBatchScope(t *testing.T) {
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
			for _, name := range []string{"Interactive", "AskToUpdateLinks", "DisplayStatusBar", "PrintCommunication", "CalculateBeforeSave", "Ready"} {
				member, ok := loaded.DB.ResolveMember("Excel.Application", name)
				if scope != "matching" {
					if ok {
						t.Fatalf("inapplicable scope gained %s", name)
					}
					continue
				}
				if !ok || member.ReturnType != "Boolean" || member.ReadOnly != (name == "Ready") || member.WriteOnly || len(member.Parameters) != 0 {
					t.Fatalf("%s: %+v", name, member)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownApplicationStatePropertyValue", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if scope == "matching" {
				calculation, _ := loaded.DB.ResolveMember("Excel.Application", "Calculation")
				if calculation.ReturnType != "Excel.XlCalculation" {
					t.Fatalf("existing enum signature changed: %+v", calculation)
				}
				filter, _ := loaded.DB.ResolveMember("Excel.Worksheet", "FilterMode")
				if filter.ReturnType != "Boolean" || !filter.ReadOnly {
					t.Fatalf("existing Worksheet state changed: %+v", filter)
				}
			}
		})
	}
}
