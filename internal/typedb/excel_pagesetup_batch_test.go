package typedb

import (
	"os"
	"path/filepath"
	"testing"
)

func TestExcelPageSetupLocalAuthority(t *testing.T) {
	ref := PortableReferences()[1]
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, "excel.generated.json"), []byte(`{"types":[{"name":"Excel.PageSetup","library":"Excel","source":"typelib","confidence":"generated","properties":[{"name":"CenterHeader","return_type":"Variant"}]}]}`), 0600); err != nil {
		t.Fatal(err)
	}
	if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "excel.generated.json"}}}); err != nil {
		t.Fatal(err)
	}
	loaded, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	member, ok := loaded.DB.ResolveMember("Excel.PageSetup", "CenterHeader")
	if !ok || member.ReturnType != "Variant" {
		t.Fatalf("local authority changed: %+v", member)
	}
}

func TestExcelPageSetupBatchScope(t *testing.T) {
	for _, scope := range []string{"matching", "none", "version", "locale", "broken"} {
		t.Run(scope, func(t *testing.T) {
			ref := PortableReferences()[1]
			if scope == "version" {
				ref.Minor++
			}
			if scope == "locale" {
				ref.LCID = 1033
			}
			if scope == "broken" {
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
			for _, name := range []string{"PrintArea", "PrintTitleRows", "PrintTitleColumns", "CenterHeader", "RightHeader", "CenterFooter"} {
				member, ok := loaded.DB.ResolveMember("Excel.PageSetup", name)
				if scope != "matching" {
					if ok {
						t.Fatalf("inapplicable scope gained %s", name)
					}
					continue
				}
				want := "String"
				if !ok || member.ReturnType != want || member.ReadOnly || member.WriteOnly || len(member.Parameters) != 0 {
					t.Fatalf("%s: %+v", name, member)
				}
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownPageSetupPropertyValue", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			if scope != "matching" {
				return
			}
			edge, ok := loaded.DB.ResolveMember("Excel.Worksheet", "PageSetup")
			if !ok || edge.ReturnType != "Excel.PageSetup" {
				t.Fatalf("existing edge changed: %+v", edge)
			}
			add, _ := loaded.DB.ResolveMember("Excel.Shapes", "AddShape")
			if add.ReturnType != "Excel.Shape" || len(add.Parameters) != 5 || add.Parameters[0].Type != "Office.MsoAutoShapeType" {
				t.Fatalf("factory changed: %+v", add)
			}
			names, _ := loaded.DB.ResolveMember("Excel.Names", "Add")
			if len(names.Parameters) != 11 {
				t.Fatal("Names changed")
			}
			count, _ := loaded.DB.ResolveMember("Excel.ListRows", "Count")
			if count.ReturnType != "Long" {
				t.Fatal("Count correction changed")
			}
		})
	}
}
