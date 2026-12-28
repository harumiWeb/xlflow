package typedb

import "testing"

func TestExcelTableTenScopeAndPreservedDefaults(t *testing.T) {
	for _, mismatch := range []string{"", "version", "locale", "broken"} {
		t.Run(mismatch, func(t *testing.T) {
			ref := PortableReferences()[1]
			switch mismatch {
			case "version":
				ref.Minor++
			case "locale":
				ref.LCID = 1033
			case "broken":
				ref.Broken = true
			}
			loaded, err := LoadEmbeddedForProject(ReferenceInventory{References: []Reference{ref}, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			for _, tc := range []struct{ receiver, name, returns string }{
				{"ListObjects", "Count", "Integer"}, {"ListObject", "DisplayName", "String"},
				{"ListObject", "ShowHeaders", "Boolean"}, {"ListObject", "ShowTotals", "Boolean"},
				{"ListColumns", "Count", "Integer"}, {"ListColumns", "Add", "Excel.ListColumn"},
				{"ListColumn", "Name", "String"}, {"ListColumn", "Index", "Long"},
				{"ListRows", "Count", "Integer"}, {"ListRow", "Index", "Long"},
			} {
				resolved := loaded.Symbols.Resolve("Excel."+tc.receiver, SymbolType)
				if mismatch != "" {
					if resolved.State != Incomplete {
						t.Fatalf("inapplicable profile resolved %s", tc.receiver)
					}
					continue
				}
				if resolved.State != Resolved {
					t.Fatalf("missing type %s", tc.receiver)
				}
				m, ok := loaded.DB.ResolveMember("Excel."+tc.receiver, tc.name)
				if !ok || m.ReturnType != tc.returns || m.ReadOnly || m.WriteOnly {
					t.Errorf("%s.%s: %+v", tc.receiver, tc.name, m)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownTableTenValue", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if mismatch != "" {
				return
			}
			add, _ := loaded.DB.ResolveMember("Excel.ListColumns", "Add")
			if len(add.Parameters) != 1 || add.Parameters[0].Name != "Position" || add.Parameters[0].Type != "Variant" || !add.Parameters[0].Optional {
				t.Fatalf("optional column insertion: %+v", add)
			}
			rowAdd, _ := loaded.DB.ResolveMember("Excel.ListRows", "Add")
			if rowAdd.ReturnType != "Excel.ListRow" || len(rowAdd.Parameters) != 0 {
				t.Fatalf("legacy row Add changed: %+v", rowAdd)
			}
			for _, receiver := range []string{"ListObjects", "ListColumns", "ListRows"} {
				item, ok := loaded.DB.ResolveMember("Excel."+receiver, "Item")
				if !ok || !item.Default || len(item.Parameters) != 1 || item.Parameters[0].Optional {
					t.Fatalf("legacy %s.Item changed: %+v", receiver, item)
				}
			}
		})
	}
}
