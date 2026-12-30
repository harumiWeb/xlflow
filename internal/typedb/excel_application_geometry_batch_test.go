package typedb

import "testing"

func TestExcelApplicationGeometryBatchScope(t *testing.T) {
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
			for _, name := range []string{"Left", "Top", "Width", "Height", "UsableWidth", "UsableHeight"} {
				member, ok := loaded.DB.ResolveMember("Excel.Application", name)
				if scope != "matching" {
					if ok {
						t.Fatalf("inapplicable scope gained %s", name)
					}
					continue
				}
				if !ok || member.ReturnType != "Double" || member.ReadOnly != (name == "UsableWidth" || name == "UsableHeight") || member.WriteOnly || len(member.Parameters) != 0 {
					t.Fatalf("%s: %+v", name, member)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownApplicationGeometry", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if scope == "matching" {
				for name, typ := range map[string]string{"StartupPath": "String", "Ready": "Boolean", "Interactive": "Boolean", "Name": "String", "Version": "String"} {
					member, ok := loaded.DB.ResolveMember("Excel.Application", name)
					if !ok || member.ReturnType != typ || member.ReadOnly != (name == "Ready" || name == "StartupPath") {
						t.Fatalf("existing state changed: %s: %+v", name, member)
					}
				}
				margin, ok := loaded.DB.ResolveMember("Excel.PageSetup", "LeftMargin")
				if !ok || margin.ReturnType != "Double" || margin.ReadOnly || len(margin.Parameters) != 0 {
					t.Fatalf("existing margin changed: %+v", margin)
				}
				edge, ok := loaded.DB.ResolveMember("Excel.Workbook", "Application")
				if !ok || edge.ReturnType != "Excel.Application" || len(edge.Parameters) != 0 {
					t.Fatalf("existing receiver edge changed: %+v", edge)
				}
			}
		})
	}
}
