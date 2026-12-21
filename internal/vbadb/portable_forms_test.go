package vbadb_test

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

func TestPortableFormsInitializationProfilesAndHints(t *testing.T) {
	for _, mode := range []string{"applicable", "partial inventory", "unreferenced", "version", "locale", "identity", "broken"} {
		t.Run(mode, func(t *testing.T) {
			ref := typedb.PortableReferences()[3]
			inventory := typedb.ReferenceInventory{References: []typedb.Reference{ref}, Complete: true}
			switch mode {
			case "partial inventory":
				inventory.Complete = false
			case "unreferenced":
				inventory.References = nil
			case "version":
				inventory.References[0].Minor++
			case "locale":
				inventory.References[0].LCID = 1033
			case "identity":
				inventory.References[0].LibID = "{11111111-1111-1111-1111-111111111111}"
			case "broken":
				inventory.References[0].Broken = true
			}
			result, err := typedb.LoadForProject(t.TempDir(), inventory)
			if err != nil {
				t.Fatal(err)
			}
			want := typedb.Incomplete
			if mode == "applicable" || mode == "partial inventory" {
				want = typedb.Resolved
			}
			for _, name := range []string{"Frame", "MultiPage", "Image", "TabStrip", "ListBox", "CheckBox", "OptionButton", "ToggleButton", "ScrollBar", "SpinButton"} {
				got := result.Symbols.Resolve("MSForms."+name, typedb.SymbolType)
				if got.State != want || (want == typedb.Resolved && (got.Type == nil || got.Type.Confidence != "curated" || got.Type.Source != "xlflow")) {
					t.Errorf("%s: %+v, want %s", name, got, want)
				}
			}
			for _, name := range []string{"MSForms.UnknownInitializationType", "MSForms.ReturnInteger", "MSForms.ReturnBoolean"} {
				if got := result.Symbols.Resolve(name, typedb.SymbolType); got.State != typedb.Incomplete {
					t.Errorf("partial source proved absence or invented a type: %s %+v", name, got)
				}
			}
			if result.Complete || result.Generated {
				t.Fatal("documentation positives became complete/generated metadata")
			}
			if want == typedb.Resolved {
				for _, name := range []string{"ComboBox", "ListBox"} {
					typ, ok := result.DB.ResolveType("MSForms." + name)
					if !ok || typ.DefaultMember != "Value" || typ.DefaultMemberType != "Variant" {
						t.Fatalf("documented default missing: %+v", typ)
					}
				}
				controls, ok := result.DB.ResolveType("MSForms.Controls")
				if !ok || !controls.Collection || controls.ElementType != "MSForms.Control" || controls.DefaultMember != "Item" {
					t.Fatalf("collection lost legacy indexing or reviewed element: %+v", controls)
				}
				count, ok := result.DB.ResolveMember("MSForms.ListBox", "ListCount")
				if !ok || !count.ReadOnly || count.ReturnType != "Variant" {
					t.Fatalf("read-only/unspecified scalar projection: %+v", count)
				}
				for _, pair := range [][2]string{{"MSForms.TextBox", "Show"}, {"MSForms.TextBox", "ResizeAsTarget"}, {"MSForms.Control", "ListCount"}, {"MSForms.Control", "ScrollTop"}, {"MSForms.ListBox", "List"}} {
					if _, ok := result.DB.ResolveMember(pair[0], pair[1]); ok {
						t.Errorf("dynamic/ambiguous demand imported without evidence: %v", pair)
					}
				}
			}
		})
	}
}

func TestPortableFormsInitializationFeedsEditorAndPreservesShadowing(t *testing.T) {
	result, err := typedb.LoadForProject(t.TempDir(), typedb.ReferenceInventory{References: typedb.PortableReferences(), Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	analyzer := intel.Analyzer{RootDir: t.TempDir(), Config: config.Default(), DB: result.DB, ValueSymbols: result.Symbols}
	line := "    choices.Add"
	doc := intel.Document{Path: filepath.Join(t.TempDir(), "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nSub Main()\n    Dim choices As MSForms.ListBox\n" + line + "\nEnd Sub\n"}
	items, err := analyzer.Completions(doc, intel.Position{Line: 3, Character: len(line)}, []intel.Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	found := false
	for _, item := range items {
		found = found || item.Label == "AddItem"
	}
	if !found {
		t.Fatal("ListBox.AddItem absent from existing member completion")
	}
	line = "    choices.AddItem("
	doc.Source = "Option Explicit\nSub Main()\n    Dim choices As MSForms.ListBox\n" + line + "\nEnd Sub\n"
	help, err := analyzer.SignatureHelp(doc, intel.Position{Line: 3, Character: len(line)}, []intel.Document{doc})
	if err != nil || help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "Optional Item As Variant") || !strings.Contains(help.Signatures[0].Label, "Optional varIndex As Variant") {
		t.Fatalf("reviewed optional list population signature: %+v %v", help, err)
	}
	doc.Source = "Option Explicit\nSub Main()\n    Dim edit As MSForms.TextBox\n    edit.SelStart = 0\nEnd Sub\n"
	hover, err := analyzer.Hover(doc, intel.Position{Line: 3, Character: len("    edit.Sel")}, []intel.Document{doc})
	if err != nil || hover == nil || !strings.Contains(hover.Contents, "SelStart") || !strings.Contains(hover.Contents, "Long") {
		t.Fatalf("text selection hover: %+v %v", hover, err)
	}
	project := procedureir.NewResolverWithCompleteness([]procedureir.ResolverSymbol{
		{Name: "Main", Module: "Main", ModuleKind: "standard", Kind: "module"},
		{Name: "ListBox", Module: "Main", ModuleKind: "standard", Kind: "constant", Visibility: "Public", Type: "String"},
	}, true)
	local := semanticrefs.Resolver(project, result.Symbols).ResolveSymbol(procedureir.SymbolReference{Name: "ListBox", Module: "Main"})
	if local.Status != procedureir.ResolutionMatched {
		t.Fatalf("new external short name displaced project value: %+v", local)
	}
}
