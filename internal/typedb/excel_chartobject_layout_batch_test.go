package typedb

import "testing"

func TestExcelChartObjectLayoutBatchScope(t *testing.T) {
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
			for _, name := range []string{"Left", "Top", "Width", "Height", "Visible", "PrintObject"} {
				member, ok := loaded.DB.ResolveMember("Excel.ChartObject", name)
				if scope != "matching" {
					if ok {
						t.Fatalf("inapplicable scope gained %s", name)
					}
					continue
				}
				if !ok || member.ReturnType != chartLayoutType(name) || member.ReadOnly || member.WriteOnly || len(member.Parameters) != 0 {
					t.Fatalf("%s: %+v", name, member)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownChartObjectLayout", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if scope == "matching" {
				chart, ok := loaded.DB.ResolveMember("ChartObject", "Chart")
				if !ok || chart.ReturnType != "Excel.Chart" {
					t.Fatalf("old Chart/alias contract changed: %+v", chart)
				}
				collection, ok := loaded.DB.ResolveType("Excel.ChartObjects")
				if !ok || collection.ElementType != "Excel.ChartObject" || collection.DefaultMember != "Item" {
					t.Fatalf("old collection contract changed: %+v", collection)
				}
				item, ok := loaded.DB.ResolveMember("Excel.ChartObjects", "Item")
				if !ok || !item.Default || item.ReturnType != "Excel.ChartObject" || len(item.Parameters) != 1 || item.Parameters[0].Type != "Variant" {
					t.Fatalf("old Item contract changed: %+v", item)
				}
				chartObjects, ok := loaded.DB.ResolveMember("Excel.Worksheet", "ChartObjects")
				if !ok || chartObjects.ReturnType != "Excel.ChartObjects" {
					t.Fatalf("old worksheet edge changed: %+v", chartObjects)
				}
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

func chartLayoutType(name string) string {
	if name == "Visible" || name == "PrintObject" {
		return "Boolean"
	}
	return "Double"
}
