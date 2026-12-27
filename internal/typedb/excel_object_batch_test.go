package typedb

import "testing"

func TestExcelObjectBatchScopeAndMetadata(t *testing.T) {
	for _, mismatch := range []bool{false, true} {
		ref := PortableReferences()[1]
		if mismatch {
			ref.Minor++
		}
		loaded, err := LoadEmbeddedForProject(ReferenceInventory{References: []Reference{ref}, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		for _, name := range []string{"Excel.Application", "Excel.Workbook", "Excel.Worksheet", "Excel.Range", "Excel.Workbooks", "Excel.Worksheets"} {
			got := loaded.Symbols.Resolve(name, SymbolType)
			if mismatch {
				if got.State != Incomplete {
					t.Fatalf("mismatched profile resolved %s: %+v", name, got)
				}
				continue
			}
			if got.State != Resolved {
				t.Fatalf("missing positive %s: %+v", name, got)
			}
		}
		if loaded.Complete || loaded.Symbols.Resolve("UnprovenExcelBatchName", SymbolValue).State != Incomplete {
			t.Fatal("object batch must not establish namespace absence")
		}
		if mismatch {
			continue
		}
		for _, tc := range []struct {
			receiver, member, returns string
			readOnly                  bool
		}{
			{"Excel.Application", "DisplayAlerts", "Boolean", false},
			{"Excel.Workbook", "FullName", "String", true},
			{"Excel.Worksheet", "Name", "String", false},
			{"Excel.Range", "Formula", "Variant", false},
			{"Excel.Range", "HasFormula", "Variant", true},
			{"Excel.Worksheets", "Count", "Long", false},
		} {
			member, ok := loaded.DB.ResolveMember(tc.receiver, tc.member)
			if !ok || member.ReturnType != tc.returns || member.ReadOnly != tc.readOnly {
				t.Errorf("%s.%s: %+v", tc.receiver, tc.member, member)
			}
		}
		add, ok := loaded.DB.ResolveMember("Excel.Workbooks", "Add")
		if !ok || add.ReturnType != "Excel.Workbook" || len(add.Parameters) != 1 || !add.Parameters[0].Optional {
			t.Fatalf("documented optional workbook creation: %+v", add)
		}
		item, ok := loaded.DB.ResolveMember("Excel.Worksheets", "Item")
		if !ok || item.ReturnType != "Excel.Worksheet" || !item.Default {
			t.Fatalf("legacy default contract changed: %+v", item)
		}
	}
}
