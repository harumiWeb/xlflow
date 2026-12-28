package typedb

import "testing"

func TestExcelAddShapeSignatureAndOfficeScope(t *testing.T) {
	for _, scope := range []string{"both", "excel", "office", "none", "excel-version", "office-version", "office-locale", "broken"} {
		t.Run(scope, func(t *testing.T) {
			var refs []Reference
			for _, ref := range PortableReferences() {
				if ref.Name != "Excel" && ref.Name != "Office" {
					continue
				}
				if scope == "none" || (scope == "excel" && ref.Name == "Office") || (scope == "office" && ref.Name == "Excel") {
					continue
				}
				if (scope == "excel-version" && ref.Name == "Excel") || (scope == "office-version" && ref.Name == "Office") {
					ref.Minor++
				}
				if scope == "office-locale" && ref.Name == "Office" {
					ref.LCID = 1033
				}
				if scope == "broken" {
					ref.Broken = true
				}
				refs = append(refs, ref)
			}
			loaded, err := LoadEmbeddedForProject(ReferenceInventory{References: refs, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			excel := scope != "none" && scope != "office" && scope != "excel-version" && scope != "broken"
			m, ok := loaded.DB.ResolveMember("Excel.Shapes", "AddShape")
			if excel {
				if !ok || m.ReturnType != "Excel.Shape" || m.Default || len(m.Parameters) != 5 {
					t.Fatalf("factory: %+v", m)
				}
				for i, name := range []string{"Type", "Left", "Top", "Width", "Height"} {
					p := m.Parameters[i]
					typ := "Single"
					if i == 0 {
						typ = "Office.MsoAutoShapeType"
					}
					if p.Name != name || p.Type != typ || p.Optional || p.ParamArray {
						t.Fatalf("parameter %d: %+v", i, p)
					}
				}
				item, _ := loaded.DB.ResolveMember("Excel.Shapes", "Item")
				if !item.Default || item.ReturnType != "Excel.Shape" {
					t.Fatalf("legacy item: %+v", item)
				}
			} else if ok {
				t.Fatal("inapplicable Excel gained factory")
			}
			office := scope == "both" || scope == "office" || scope == "excel-version"
			constant := loaded.Symbols.Resolve("Office.msoShapeRectangle", SymbolValue)
			if office {
				if constant.State != Resolved || constant.Constant.Value != "1" {
					t.Fatalf("Office constant: %+v", constant)
				}
			} else if constant.State != Incomplete {
				t.Fatal("unavailable Office constant not incomplete")
			}
			// MergeData already synthesizes a curated enum type from scoped constants.
			wantEnum := Incomplete
			if office {
				wantEnum = Resolved
			}
			if loaded.Symbols.Resolve("Office.MsoAutoShapeType", SymbolType).State != wantEnum {
				t.Fatal("existing enum type scope changed")
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownShapeValue", SymbolValue).State != Incomplete {
				t.Fatal("partial namespace lost")
			}
		})
	}
}
