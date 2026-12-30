package typedb

import "testing"

func TestExcelPageSetupMarginBatchScope(t *testing.T) {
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
			for _, name := range []string{"LeftMargin", "RightMargin", "TopMargin", "BottomMargin", "HeaderMargin", "FooterMargin"} {
				member, ok := loaded.DB.ResolveMember("Excel.PageSetup", name)
				if scope != "matching" {
					if ok {
						t.Fatalf("inapplicable scope gained %s", name)
					}
					continue
				}
				if !ok || member.ReturnType != "Double" || member.ReadOnly || member.WriteOnly || len(member.Parameters) != 0 {
					t.Fatalf("%s: %+v", name, member)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownPageMargin", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if scope == "matching" {
				for name, typ := range map[string]string{"PrintArea": "String", "CenterHorizontally": "Boolean", "Orientation": "Variant", "Zoom": "Variant", "FitToPagesWide": "Variant", "FitToPagesTall": "Variant"} {
					member, ok := loaded.DB.ResolveMember("Excel.PageSetup", name)
					if !ok || member.ReturnType != typ || member.ReadOnly {
						t.Fatalf("existing state changed: %s: %+v", name, member)
					}
				}
				edge, ok := loaded.DB.ResolveMember("Excel.Worksheet", "PageSetup")
				if !ok || edge.ReturnType != "Excel.PageSetup" || len(edge.Parameters) != 0 {
					t.Fatalf("existing receiver edge changed: %+v", edge)
				}
			}
		})
	}
}
