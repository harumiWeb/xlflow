package typedb

import "testing"

func TestExcelWorkbookStateBatchScope(t *testing.T) {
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
			for _, name := range []string{"CodeName", "HasPassword", "HasVBProject", "ProtectStructure", "ProtectWindows", "CreateBackup", "CheckCompatibility"} {
				member, ok := loaded.DB.ResolveMember("Excel.Workbook", name)
				if scope != "matching" {
					if ok {
						t.Fatalf("inapplicable scope gained %s", name)
					}
					continue
				}
				want := "Boolean"
				if name == "CodeName" {
					want = "String"
				}
				if !ok || member.ReturnType != want || member.ReadOnly != (name != "CheckCompatibility") || member.WriteOnly || len(member.Parameters) != 0 {
					t.Fatalf("%s: %+v", name, member)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownWorkbookStatePropertyValue", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if scope == "matching" {
				for _, pair := range [][2]string{{"Excel.Workbook", "ReadOnly"}, {"Excel.Application", "Ready"}} {
					member, ok := loaded.DB.ResolveMember(pair[0], pair[1])
					if !ok || member.ReturnType != "Boolean" || !member.ReadOnly {
						t.Fatalf("existing state changed: %v: %+v", pair, member)
					}
				}
			}
		})
	}
}
