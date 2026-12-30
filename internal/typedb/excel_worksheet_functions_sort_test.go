package typedb

import (
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestExcelWorksheetFunctionsAndSort(t *testing.T) {
	excel := PortableReferences()[1]
	loaded, err := LoadEmbeddedForProject(ReferenceInventory{References: []Reference{excel}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	if loaded.Complete || loaded.Symbols.Resolve("UnknownSortOption", SymbolValue).State != Incomplete {
		t.Fatal("partial Excel facts must not prove absence")
	}
	arg1 := vbadb.ParamInfo{Name: "Arg1", Type: "Excel.Range"}
	arg2 := vbadb.ParamInfo{Name: "Arg2", Type: "Variant"}
	arg3 := vbadb.ParamInfo{Name: "Arg3", Type: "Variant", Optional: true}
	number := vbadb.ParamInfo{Name: "Arg1", Type: "Double"}
	digits := vbadb.ParamInfo{Name: "Arg2", Type: "Double"}
	array := vbadb.ParamInfo{Name: "Arg1", Type: "Variant"}
	text := vbadb.ParamInfo{Name: "Arg1", Type: "String"}
	check := func(receiver, name, result string, readOnly bool, params ...vbadb.ParamInfo) {
		t.Helper()
		got, ok := loaded.DB.ResolveMember("Excel."+receiver, name)
		if !ok || got.ReturnType != result || got.ReadOnly != readOnly || got.WriteOnly || got.Default || !reflect.DeepEqual(got.Parameters, params) {
			t.Errorf("%s.%s: %+v", receiver, name, got)
		}
	}
	for _, name := range []string{"SumIf", "AverageIf"} {
		check("WorksheetFunction", name, "Double", false, arg1, arg2, arg3)
	}
	check("WorksheetFunction", "CountIf", "Double", false, arg1, arg2)
	check("WorksheetFunction", "CountBlank", "Double", false, arg1)
	for _, name := range []string{"Round", "RoundUp", "RoundDown"} {
		check("WorksheetFunction", name, "Double", false, number, digits)
	}
	for _, name := range []string{"Large", "Small"} {
		check("WorksheetFunction", name, "Double", false, array, digits)
	}
	check("WorksheetFunction", "Rank", "Double", false, number, vbadb.ParamInfo{Name: "Arg2", Type: "Excel.Range"}, arg3)
	check("WorksheetFunction", "IfError", "Variant", false, array, arg2)
	for _, name := range []string{"Trim", "Clean"} {
		check("WorksheetFunction", name, "String", false, text)
	}
	check("Sort", "SetRange", "", false, vbadb.ParamInfo{Name: "Rng", Type: "Excel.Range"})
	check("Sort", "Header", "Excel.XlYesNoGuess", false)
	check("Sort", "Orientation", "Excel.XlSortOrientation", false)
	check("Sort", "SortMethod", "Excel.XlSortMethod", false)
	check("ListObject", "ShowAutoFilter", "Boolean", false)
	check("ListObject", "ShowTableStyleRowStripes", "Boolean", false)
	check("AutoFilter", "FilterMode", "Boolean", true)
	for _, receiver := range []string{"AutoFilter", "Worksheet"} {
		check(receiver, "ShowAllData", "", false)
	}
	for _, receiver := range []string{"ListColumn", "ListRow"} {
		check(receiver, "Delete", "", false)
	}
	for _, tc := range []struct{ name, group, value string }{
		{"xlSortColumns", "XlSortOrientation", "1"}, {"xlSortRows", "XlSortOrientation", "2"},
		{"xlPinYin", "XlSortMethod", "1"}, {"xlStroke", "XlSortMethod", "2"},
	} {
		c, ok := loaded.DB.ResolveConstant(tc.name)
		if !ok || c.Library != "Excel" || c.EnumGroup != tc.group || c.Value != tc.value || c.Type != "Long" {
			t.Errorf("%s: %+v", tc.name, c)
		}
	}
}

func TestExcelWorksheetFunctionsAndSortScope(t *testing.T) {
	excel := PortableReferences()[1]
	version, locale, broken := excel, excel, excel
	version.Minor++
	locale.LCID = 1033
	broken.Broken = true
	for _, refs := range [][]Reference{nil, {version}, {locale}, {broken}} {
		loaded, err := LoadEmbeddedForProject(ReferenceInventory{References: refs, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		_, sum := loaded.DB.ResolveMember("Excel.WorksheetFunction", "SumIf")
		_, sort := loaded.DB.ResolveMember("Excel.Sort", "SetRange")
		_, orientation := loaded.DB.ResolveConstant("xlSortRows")
		if sum || sort || orientation {
			t.Fatalf("Excel metadata leaked into scope %+v", refs)
		}
	}
	dir := t.TempDir()
	const local = `{"types":[{"name":"Excel.WorksheetFunction","library":"Excel","source":"typelib","confidence":"generated","methods":[{"name":"SumIf","return_type":"Variant","parameters":[{"name":"LocalRange","type":"Excel.Range"}]}]}]}`
	if err := os.WriteFile(filepath.Join(dir, "excel.generated.json"), []byte(local), 0600); err != nil {
		t.Fatal(err)
	}
	lib := ManifestLibrary{Name: excel.Name, LibID: excel.LibID, Major: excel.Major, Minor: excel.Minor, Output: "excel.generated.json"}
	if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{lib}}); err != nil {
		t.Fatal(err)
	}
	loaded, err := LoadForProject(dir, ReferenceInventory{References: []Reference{excel}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	got, ok := loaded.DB.ResolveMember("Excel.WorksheetFunction", "SumIf")
	if !ok || got.ReturnType != "Variant" || len(got.Parameters) != 1 || got.Parameters[0].Name != "LocalRange" {
		t.Fatalf("lost local signature: %+v", got)
	}
}
