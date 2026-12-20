package vbadb_test

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestDocumentationCatalogManifestAndLegacyIsolation(t *testing.T) {
	body, err := os.ReadFile("builtin/zz-portable-tier1.json")
	if err != nil {
		t.Fatal(err)
	}
	manifestBody, err := os.ReadFile("builtin/portable-tier1-provenance.json")
	if err != nil {
		t.Fatal(err)
	}
	var manifest struct {
		Coverage         string `json:"coverage"`
		SourceLockSHA256 string `json:"source_lock_sha256"`
		GeneratorSHA256  string `json:"generator_sha256"`
		Inputs           []struct {
			Path   string `json:"path"`
			SHA256 string `json:"sha256"`
		} `json:"inputs"`
		Licenses []struct {
			Path   string `json:"path"`
			SHA256 string `json:"sha256"`
		} `json:"licenses"`
		RetainedConstants []struct {
			Constant vbadb.ConstantInfo `json:"constant"`
		} `json:"retained_constants"`
		Output struct {
			SHA256 string `json:"sha256"`
		} `json:"output"`
	}
	if err := json.Unmarshal(manifestBody, &manifest); err != nil {
		t.Fatal(err)
	}
	digest := sha256.Sum256(body)
	if manifest.Output.SHA256 != hex.EncodeToString(digest[:]) || manifest.Coverage != "partial-positive-only" {
		t.Fatal("documentation metadata lost its exact partial-output provenance")
	}
	bundle := filepath.Join("..", "..", "scripts", "portable-catalog")
	for _, input := range append(manifest.Inputs, manifest.Licenses...) {
		content, err := os.ReadFile(filepath.Join(bundle, filepath.FromSlash(input.Path)))
		if err != nil {
			t.Fatal(err)
		}
		sum := sha256.Sum256(content)
		if hex.EncodeToString(sum[:]) != input.SHA256 {
			t.Errorf("pinned source selection changed: %s", input.Path)
		}
	}
	for path, want := range map[string]string{"sources.lock.json": manifest.SourceLockSHA256, "generate.py": manifest.GeneratorSHA256} {
		content, err := os.ReadFile(filepath.Join(bundle, path))
		if err != nil {
			t.Fatal(err)
		}
		sum := sha256.Sum256(content)
		if hex.EncodeToString(sum[:]) != want {
			t.Errorf("generation provenance changed: %s", path)
		}
	}
	legacy := vbadb.New()
	files, err := filepath.Glob("builtin/*.json")
	if err != nil {
		t.Fatal(err)
	}
	for _, file := range files {
		if filepath.Base(file) == "zz-portable-tier1.json" {
			continue
		}
		content, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		if err := legacy.MergeJSON(content); err != nil {
			t.Fatal(err)
		}
	}
	documentation := vbadb.New()
	if err := documentation.MergeJSON(body); err != nil {
		t.Fatal(err)
	}
	for _, constant := range documentation.AllConstantsList() {
		for _, old := range legacy.ResolveConstants(constant.Name) {
			if strings.EqualFold(old.Library, constant.Library) && old.Value != constant.Value {
				t.Errorf("legacy value changed for %s: %q -> %q", constant.Name, old.Value, constant.Value)
			}
		}
	}
	for _, typ := range documentation.Types {
		if typ.Confidence != "curated" || typ.Source != "xlflow" {
			t.Errorf("%s falsely claims stronger source/confidence: %+v", typ.Name, typ)
		}
	}
	for _, retained := range manifest.RetainedConstants {
		found := false
		for _, old := range legacy.ResolveConstants(retained.Constant.Name) {
			if strings.EqualFold(old.Library, retained.Constant.Library) && old.Value == retained.Constant.Value {
				found = true
			}
		}
		if !found {
			t.Errorf("retained legacy constant no longer agrees with source: %+v", retained.Constant)
		}
	}
}

func TestDocumentationCatalogPositiveAndIncompleteBoundaries(t *testing.T) {
	result, err := typedb.LoadForProject(t.TempDir(), typedb.ReferenceInventory{References: typedb.PortableReferences(), Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	for name, want := range map[string]string{
		"xlUp": "-4162", "Excel.xlR1C1": "-4150", "vbCrLf": `\r\n`,
		"VBA.vbMethod": "1", "VBA.vbKeyPageDown": "34", "vbFromUnicode": "128",
		"fmShowDropButtonWhenAlways": "2", "MSForms.fmScrollBarsBoth": "3",
	} {
		got := result.Symbols.Resolve(name, typedb.SymbolValue)
		if got.State != typedb.Resolved || got.Constant == nil || got.Constant.Value != want {
			t.Errorf("%s = %+v, want positive %q", name, got, want)
		}
	}
	for _, name := range []string{"fmShowDropButtonAlways", "UnknownDocumentationName", "Excel.UnknownDocumentationType"} {
		if got := result.Symbols.Resolve(name, typedb.SymbolAny); got.State != typedb.Incomplete {
			t.Errorf("partial documentation authorized absence: %s %+v", name, got)
		}
	}
	if result.Complete {
		t.Fatal("high positive coverage certified namespace completeness")
	}
	for _, name := range []string{"Excel.Range", "Excel.Worksheet", "MSForms.TextBox", "MSForms.ComboBox", "MSForms.CommandButton"} {
		got := result.Symbols.Resolve(name, typedb.SymbolType)
		if got.State != typedb.Resolved || got.Type == nil || got.Type.Confidence != "curated" {
			t.Errorf("required partial type missing: %s %+v", name, got)
		}
	}
	value, ok := result.DB.ResolveMember("Excel.Range", "Value")
	if !ok || value.ReturnType != "Variant" || len(value.Parameters) != 1 || !value.Parameters[0].Optional || value.ReadOnly || value.WriteOnly {
		t.Fatalf("reviewed read/write optional property = %+v", value)
	}
	row, ok := result.DB.ResolveMember("Excel.Range", "Row")
	if !ok || row.ReturnType != "Long" || !row.ReadOnly {
		t.Fatalf("reviewed read-only property = %+v", row)
	}
	open, ok := result.DB.ResolveMember("Excel.Workbooks", "Open")
	if !ok || len(open.Parameters) != 15 || open.Parameters[0].Optional || open.Parameters[0].Type != "String" {
		t.Fatal("conflicting documentation silently changed legacy Workbooks.Open")
	}
	forms := typedb.PortableReferences()[3]
	forms.Minor++
	unavailable, err := typedb.LoadForProject(t.TempDir(), typedb.ReferenceInventory{References: []typedb.Reference{forms}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	if unavailable.Symbols.Resolve("fmScrollBarsBoth", typedb.SymbolValue).State != typedb.Incomplete {
		t.Fatal("documentation substituted an unsupported version")
	}
	project := procedureir.NewResolverWithCompleteness([]procedureir.ResolverSymbol{
		{Name: "Main", Module: "Main", ModuleKind: "standard", Kind: "module"},
		{Name: "vbMethod", Module: "Main", ModuleKind: "standard", Kind: "constant", Visibility: "Public", Type: "String"},
	}, true)
	local := semanticrefs.Resolver(project, result.Symbols).ResolveSymbol(procedureir.SymbolReference{Name: "vbMethod", Module: "Main"})
	if local.Status != procedureir.ResolutionMatched {
		t.Fatalf("documentation constant displaced a project declaration: %+v", local)
	}
}

func TestDocumentationCatalogFeedsExistingEditorConsumers(t *testing.T) {
	result, err := typedb.LoadForProject(t.TempDir(), typedb.ReferenceInventory{References: typedb.PortableReferences(), Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	analyzer := intel.Analyzer{RootDir: t.TempDir(), Config: config.Default(), DB: result.DB, ValueSymbols: result.Symbols}
	for _, symbol := range []string{"xlR1C1", "vbMethod", "fmScrollBarsBoth"} {
		line := "    Debug.Print " + symbol
		doc := intel.Document{Path: filepath.Join(t.TempDir(), "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nSub Main()\n" + line + "\nEnd Sub\n"}
		items, err := analyzer.Completions(doc, intel.Position{Line: 2, Character: len(line)}, nil)
		if err != nil {
			t.Fatal(err)
		}
		found := false
		for _, item := range items {
			found = found || item.Label == symbol
		}
		if !found {
			t.Errorf("new catalog constant absent from completion: %s", symbol)
		}
		hover, err := analyzer.Hover(doc, intel.Position{Line: 2, Character: len(line) - 2}, nil)
		if err != nil || hover == nil || !strings.Contains(hover.Contents, symbol) {
			t.Errorf("new catalog constant absent from hover: %s %+v %v", symbol, hover, err)
		}
	}
	line := "    r.Find(1, "
	doc := intel.Document{Path: filepath.Join(t.TempDir(), "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nSub Main()\n    Dim r As Excel.Range\n" + line + "\nEnd Sub\n"}
	help, err := analyzer.SignatureHelp(doc, intel.Position{Line: 3, Character: len(line)}, []intel.Document{doc})
	if err != nil || help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "Optional After As Variant") {
		t.Fatalf("reviewed optional method signature absent from editor: %+v %v", help, err)
	}
	doc = intel.Document{Path: filepath.Join(t.TempDir(), "Property.bas"), ModuleKind: "standard", Source: "Option Explicit\nSub Main()\n    Dim r As Excel.Range\n    r.Value = 1\nEnd Sub\n"}
	hover, err := analyzer.Hover(doc, intel.Position{Line: 3, Character: len("    r.Val")}, []intel.Document{doc})
	if err != nil || hover == nil || !strings.Contains(hover.Contents, "Optional RangeValueDataType As Variant") {
		t.Fatalf("reviewed optional property metadata absent from hover: %+v %v", hover, err)
	}
}
