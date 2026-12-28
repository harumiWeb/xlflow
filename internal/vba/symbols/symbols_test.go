package symbols

import (
	"context"
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	vbaast "github.com/harumiWeb/xlflow/internal/vba/ast"
)

func TestInspectParsedMatchesInspectSource(t *testing.T) {
	dir := t.TempDir()
	opts := SourceOptions{RootDir: dir, Path: "Main.bas", ModuleKind: "standard", IncludePrivate: true, IncludeLabels: true}
	source := []byte("Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Run()\n10: Debug.Print \"ok\"\nEnd Sub\n")
	want, err := InspectSource(opts, source)
	if err != nil {
		t.Fatal(err)
	}
	doc, err := vbaast.ParseDocument(opts.Path, source)
	if err != nil {
		t.Fatal(err)
	}
	defer doc.Close()
	got, err := InspectParsed(opts, doc)
	if err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(got, want) {
		t.Fatalf("InspectParsed = %+v, want %+v", got, want)
	}
}

func TestConstDefaultVisibility(t *testing.T) {
	for _, declarationOnly := range []bool{false, true} {
		for _, includePrivate := range []bool{false, true} {
			file, err := InspectSource(SourceOptions{Path: "Main.bas", ModuleKind: "standard", IncludePrivate: includePrivate, DeclarationOnly: declarationOnly}, []byte("Const Hidden = 1\nPublic Const Visible = 2\n"))
			if err != nil {
				t.Fatal(err)
			}
			assertSymbol(t, file.Symbols, "Visible", "const")
			found := false
			for _, sym := range file.Symbols {
				if sym.Name == "Hidden" {
					found = true
					if sym.Visibility != "Private" {
						t.Errorf("default Const visibility = %q", sym.Visibility)
					}
				}
			}
			if found != includePrivate {
				t.Errorf("declarationOnly=%v includePrivate=%v hidden=%v", declarationOnly, includePrivate, found)
			}
		}
	}
}

func TestInspectProjectsConditionalCompilationFromProjectConfig(t *testing.T) {
	t.Parallel()
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(moduleDir, "Conditional.bas")
	source := []byte(`Attribute VB_Name = "Conditional"
#Const ModuleFeature = False
#If ModuleFeature Then
Public Sub HiddenByModuleConst()
End Sub
#End If
#If ProjectFeature Then
Public Sub HiddenByProjectConst()
End Sub
This is inactive prose, not VBA code.
#End If
Public Sub Run()
End Sub
`)
	if err := os.WriteFile(path, source, 0o644); err != nil {
		t.Fatal(err)
	}
	consumerPath := filepath.Join(moduleDir, "Consumer.bas")
	consumerSource := []byte(`Attribute VB_Name = "Consumer"
#Const ModuleFeature = True
#If ModuleFeature Then
Public Sub CrossFileVisible()
End Sub
#End If
Public Sub Caller()
End Sub
`)
	if err := os.WriteFile(consumerPath, consumerSource, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg := config.Default()
	cfg.VBA.ConditionalConstants = map[string]string{"ProjectFeature": "False"}
	result, err := Inspect(Options{RootDir: root, Config: cfg, IncludePrivate: true})
	if err != nil {
		t.Fatalf("Inspect failed: %v", err)
	}
	if result.Summary.ParseErrors != 0 || result.Summary.MissingNodes != 0 {
		t.Fatalf("parse summary = %+v, want no parser recovery", result.Summary)
	}
	if len(result.Files) != 2 {
		t.Fatalf("file count = %d, want 2", len(result.Files))
	}
	var runFound, callerFound, crossFileFound bool
	for _, file := range result.Files {
		for _, symbol := range file.Symbols {
			switch symbol.Name {
			case "Run":
				runFound = true
			case "Caller":
				callerFound = true
			case "CrossFileVisible":
				crossFileFound = true
			case "HiddenByModuleConst", "HiddenByProjectConst":
				t.Fatalf("inactive conditional declaration leaked into project symbols: %+v", symbol)
			}
		}
	}
	if !runFound || !callerFound || !crossFileFound {
		t.Fatalf("visible project symbols missing: Run=%v Caller=%v CrossFileVisible=%v", runFound, callerFound, crossFileFound)
	}
	got, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if string(got) != string(source) {
		t.Fatal("symbol inspection changed the source file")
	}
	got, err = os.ReadFile(consumerPath)
	if err != nil {
		t.Fatal(err)
	}
	if string(got) != string(consumerSource) {
		t.Fatal("project symbol inspection changed the consumer source file")
	}
}

func TestInspectKeepsUnspecifiedPlatformConditionalUnresolved(t *testing.T) {
	t.Parallel()
	file, err := InspectSource(SourceOptions{Path: "Platform.bas", ModuleKind: "standard"}, []byte(`#If Win64 Then
This branch is unknown until the target is configured.
#End If
`))
	if err != nil {
		t.Fatalf("InspectSource failed: %v", err)
	}
	if !file.Parse.HasError && !file.Parse.HasMissing {
		t.Fatal("unspecified Win64 should leave the branch unresolved")
	}
}

func TestInspectParsedDeclarationsSkipsProcedureBodies(t *testing.T) {
	path := filepath.Join(t.TempDir(), "Main.bas")
	source := []byte(`Attribute VB_Name = "Main"
Option Explicit
Private cache As Object
Public Function Calculate(ByVal value As Long, Optional ByRef label As String = "") As Long
    Dim localValue As Long
    Const localLimit As Long = 10
Start:
    Calculate = value
End Function
`)
	doc, err := vbaast.ParseDocument(path, source)
	if err != nil {
		t.Fatal(err)
	}
	defer doc.Close()
	file, err := InspectParsedDeclarationsContext(context.Background(), SourceOptions{
		RootDir: t.TempDir(), Path: path, ModuleKind: "standard", IncludePrivate: true, IncludeLabels: true,
	}, doc)
	if err != nil {
		t.Fatal(err)
	}
	calculate := assertSymbol(t, file.Symbols, "Calculate", "function")
	if len(calculate.Parameters) != 2 || calculate.Parameters[0].Name != "value" || calculate.Parameters[1].Name != "label" {
		t.Fatalf("procedure parameters = %+v", calculate.Parameters)
	}
	if calculate.ReturnType != "Long" || !strings.Contains(strings.ToLower(calculate.Signature), "function calculate") {
		t.Fatalf("procedure declaration metadata = %+v", calculate)
	}
	assertSymbol(t, file.Symbols, "Main", "module")
	assertSymbol(t, file.Symbols, "cache", "module_variable")
	assertNoSymbol(t, file.Symbols, "localValue")
	assertNoSymbol(t, file.Symbols, "localLimit")
	assertNoSymbol(t, file.Symbols, "Start")
}

func TestInspectNormalizesBangIdentifierDeclarationNames(t *testing.T) {
	file, err := InspectSource(SourceOptions{
		RootDir: t.TempDir(), Path: "Main.bas", ModuleKind: "standard", IncludePrivate: true,
	}, []byte(`Attribute VB_Name = "Main"
Option Explicit
Private moduleValue!
Public Function ProcedureValue!() As Single
End Function
Public Function InferredValue$()
End Function
Public Sub Run(moduleValue!, ProcedureValue!)
End Sub
`))
	if err != nil {
		t.Fatal(err)
	}
	if file.Parse.HasError || file.Parse.HasMissing {
		t.Fatalf("identifier type characters should not produce parser recovery: %+v", file.Parse)
	}
	moduleValue := assertSymbol(t, file.Symbols, "moduleValue", "module_variable")
	if moduleValue.ReturnType != "Single" {
		t.Fatalf("moduleValue return type = %q, want Single", moduleValue.ReturnType)
	}
	assertSymbol(t, file.Symbols, "ProcedureValue", "function")
	inferred := assertSymbol(t, file.Symbols, "InferredValue$", "function")
	if inferred.ReturnType != "String" {
		t.Fatalf("suffix-derived function return type = %q, want String", inferred.ReturnType)
	}
	run := assertSymbol(t, file.Symbols, "Run", "sub")
	if run.ReturnType != "" {
		t.Fatalf("sub return type = %q, want empty", run.ReturnType)
	}
	seen := map[string]bool{}
	parameterTypes := map[string]string{}
	for _, symbol := range file.Symbols {
		if symbol.Kind == "parameter" && symbol.Parent == run.Name {
			seen[symbol.Name] = true
			parameterTypes[symbol.Name] = symbol.ReturnType
		}
	}
	if !seen["moduleValue"] || !seen["ProcedureValue"] {
		t.Fatalf("parameter declaration names were not normalized: %+v", file.Symbols)
	}
	if parameterTypes["moduleValue"] != "Single" || parameterTypes["ProcedureValue"] != "Single" {
		t.Fatalf("parameter suffix types = %#v, want Single", parameterTypes)
	}
	assertNoSymbol(t, file.Symbols, "ProcedureValue!")
}

func TestInspectDoesNotInferDeclareSubReturnType(t *testing.T) {
	file, err := InspectSource(SourceOptions{
		RootDir: t.TempDir(), Path: "Main.bas", ModuleKind: "standard", IncludePrivate: true,
	}, []byte(`Attribute VB_Name = "Main"
Option Explicit
Public Declare Sub Native$ Lib "native" ()
Public Declare Function NativeFunction$ Lib "native" ()
`))
	if err != nil {
		t.Fatal(err)
	}
	if file.Parse.HasError || file.Parse.HasMissing {
		t.Fatalf("declare suffix identifiers should not produce parser recovery: %+v", file.Parse)
	}
	native := assertSymbol(t, file.Symbols, "Native$", "declare_sub")
	if native.ReturnType != "" {
		t.Fatalf("declare sub return type = %q, want empty", native.ReturnType)
	}
	nativeFunction := assertSymbol(t, file.Symbols, "NativeFunction$", "declare_function")
	if nativeFunction.ReturnType != "String" {
		t.Fatalf("declare function suffix return type = %q, want String", nativeFunction.ReturnType)
	}
}

func TestInspectExtractsRepresentativeStandardModuleSymbols(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	moduleDir := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	body := `Attribute VB_Name = "Main"
Option Explicit
Public Const MaxValue As Long = 10
Private cache As Object
Dim counts(1 To 3) As Long, title As String
Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
Public Type Customer
    Name As String
End Type
Public Enum Color
    Red = 1
End Enum
Public Function ParseJson(ByVal JsonString As String, Optional ByRef Strict As Boolean = False, ParamArray Extra() As Variant) As Object
    Dim localValue As Long = 1
    Static LocalCache As Object
    Const LocalLimit As Long = 2
Start:
10  Debug.Print JsonString
End Function
Public Function ReadBytes() As Byte()
End Function
Public Sub UseValues(ByVal values() As Variant, ByRef target As Object)
End Sub
Dim implicitValues()
Private Sub Hidden()
End Sub
`
	if err := os.WriteFile(filepath.Join(moduleDir, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	result, err := Inspect(Options{RootDir: dir, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	if result.Summary.Files != 1 {
		t.Fatalf("files = %d, want 1", result.Summary.Files)
	}
	file := result.Files[0]
	if file.ModuleName != "Main" || file.ModuleKind != "standard" {
		t.Fatalf("unexpected module metadata: %+v", file)
	}
	assertSymbol(t, file.Symbols, "Main", "module")
	assertSymbol(t, file.Symbols, "MaxValue", "const")
	sleep := assertSymbol(t, file.Symbols, "Sleep", "declare_sub")
	if len(sleep.Parameters) != 1 || sleep.Parameters[0].Name != "dwMilliseconds" || sleep.Parameters[0].Type != "Long" || sleep.Parameters[0].Passing != "ByVal" {
		t.Fatalf("unexpected declare sub parameters: %+v", sleep.Parameters)
	}
	assertSymbol(t, file.Symbols, "GetTickCount", "declare_function")
	assertSymbol(t, file.Symbols, "Customer", "type")
	assertSymbol(t, file.Symbols, "Color", "enum")
	parseJson := assertSymbol(t, file.Symbols, "ParseJson", "function")
	if parseJson.ReturnType != "Object" {
		t.Fatalf("return type = %q, want Object", parseJson.ReturnType)
	}
	if len(parseJson.Parameters) != 3 || parseJson.Parameters[0].Name != "JsonString" || parseJson.Parameters[0].Passing != "ByVal" || !parseJson.Parameters[1].Optional || parseJson.Parameters[1].Passing != "ByRef" || parseJson.Parameters[2].Name != "Extra" || parseJson.Parameters[2].Type != "Variant" || !parseJson.Parameters[2].IsArray || !parseJson.Parameters[2].ParamArray {
		t.Fatalf("unexpected parameters: %+v", parseJson.Parameters)
	}
	if parseJson.Parameters[1].Default == nil || *parseJson.Parameters[1].Default != "False" {
		t.Fatalf("unexpected optional default: %+v", parseJson.Parameters[1].Default)
	}
	readBytes := assertSymbol(t, file.Symbols, "ReadBytes", "function")
	if readBytes.ReturnType != "Byte" || !readBytes.IsArray {
		t.Fatalf("ReadBytes = %+v, want Byte array return", readBytes)
	}
	assertNoSymbol(t, file.Symbols, "Hidden")
	assertNoSymbol(t, file.Symbols, "Start")
	assertNoSymbol(t, file.Symbols, "LocalLimit")

	withPrivate, err := Inspect(Options{RootDir: dir, Config: cfg, IncludePrivate: true, IncludeLabels: true})
	if err != nil {
		t.Fatal(err)
	}
	privateFile := withPrivate.Files[0]
	assertSymbol(t, privateFile.Symbols, "cache", "module_variable")
	counts := assertSymbol(t, privateFile.Symbols, "counts", "module_variable")
	if counts.ReturnType != "Long" || !counts.IsArray {
		t.Fatalf("counts return type = %q, want Long", counts.ReturnType)
	}
	implicitValues := assertSymbol(t, privateFile.Symbols, "implicitValues", "module_variable")
	if implicitValues.ReturnType != "Variant" || !implicitValues.IsArray {
		t.Fatalf("implicitValues = %+v, want Variant array", implicitValues)
	}
	assertSymbol(t, privateFile.Symbols, "title", "module_variable")
	useValues := assertSymbol(t, privateFile.Symbols, "UseValues", "sub")
	if len(useValues.Parameters) != 2 || !useValues.Parameters[0].IsArray || useValues.Parameters[0].Type != "Variant" || useValues.Parameters[1].IsArray || useValues.Parameters[1].Type != "Object" {
		t.Fatalf("unexpected array parameter metadata: %+v", useValues.Parameters)
	}
	values := assertSymbol(t, privateFile.Symbols, "values", "parameter")
	if values.Parent != "UseValues" || values.ReturnType != "Variant" || !values.IsArray {
		t.Fatalf("values parameter = %+v, want Variant array parameter", values)
	}
	localValue := assertSymbol(t, privateFile.Symbols, "localValue", "local_variable")
	if localValue.ReturnType != "Long" {
		t.Fatalf("localValue return type = %q, want Long", localValue.ReturnType)
	}
	localCache := assertSymbol(t, privateFile.Symbols, "LocalCache", "local_variable")
	if !localCache.Static {
		t.Fatalf("LocalCache static = false, want true")
	}
	jsonString := assertSymbol(t, privateFile.Symbols, "JsonString", "parameter")
	if jsonString.Parent != "ParseJson" || jsonString.ReturnType != "String" {
		t.Fatalf("JsonString parameter = %+v, want parent ParseJson and type String", jsonString)
	}
	strict := assertSymbol(t, privateFile.Symbols, "Strict", "parameter")
	if strict.StartLine != 14 || strict.StartColumn <= 0 || strict.ReturnType != "Boolean" {
		t.Fatalf("Strict parameter = %+v, want identifier range and Boolean type", strict)
	}
	assertSymbol(t, privateFile.Symbols, "Hidden", "sub")
	assertSymbol(t, privateFile.Symbols, "Start", "label")
	assertSymbol(t, privateFile.Symbols, "10", "line_number_label")
	assertSymbol(t, privateFile.Symbols, "LocalLimit", "const")
}

func TestInspectAttachesDocCommentsAndRubberduckDescriptions(t *testing.T) {
	file, err := InspectSource(SourceOptions{
		RootDir:        t.TempDir(),
		Path:           "Main.bas",
		ModuleKind:     "standard",
		IncludePrivate: true,
	}, []byte(`Attribute VB_Name = "Main"
'@ModuleDescription("Provides sales aggregation.")
Option Explicit

''' Calculates sales for the requested sheet.
'''
''' Args:
'''     ws: Worksheet to aggregate.
'''
''' Returns:
'''     Aggregated amount.
'@Description("Rubberduck fallback")
Public Function CalculateSales(ByVal ws As Worksheet) As Currency
End Function

'@Description("Legacy description.")
Public Sub Legacy()
End Sub

'@VariableDescription("Current workbook.")
Private currentWorkbook As Workbook
`))
	if err != nil {
		t.Fatal(err)
	}

	module := assertSymbol(t, file.Symbols, "Main", "module")
	if module.Documentation == nil || module.Documentation.Summary != "Provides sales aggregation." {
		t.Fatalf("module documentation = %+v", module.Documentation)
	}
	calc := assertSymbol(t, file.Symbols, "CalculateSales", "function")
	if calc.Documentation == nil || calc.Documentation.Summary != "Calculates sales for the requested sheet." || calc.Documentation.Parameters["ws"] == "" || calc.Documentation.Returns == "" {
		t.Fatalf("function documentation = %+v", calc.Documentation)
	}
	legacy := assertSymbol(t, file.Symbols, "Legacy", "sub")
	if legacy.Documentation == nil || legacy.Documentation.Summary != "Legacy description." || legacy.Documentation.Source != "rubberduck" {
		t.Fatalf("legacy documentation = %+v", legacy.Documentation)
	}
	current := assertSymbol(t, file.Symbols, "currentWorkbook", "module_variable")
	if current.Documentation == nil || current.Documentation.Summary != "Current workbook." {
		t.Fatalf("variable documentation = %+v", current.Documentation)
	}
}

func TestInspectOmitsEmptyDocumentationFromJSON(t *testing.T) {
	file, err := InspectSource(SourceOptions{
		RootDir:    t.TempDir(),
		Path:       "Main.bas",
		ModuleKind: "standard",
	}, []byte(`Attribute VB_Name = "Main"
Option Explicit
Public Sub Run()
End Sub
`))
	if err != nil {
		t.Fatal(err)
	}
	run := assertSymbol(t, file.Symbols, "Run", "sub")
	if run.Documentation != nil {
		t.Fatalf("documentation = %+v, want nil", run.Documentation)
	}
	payload, err := json.Marshal(run)
	if err != nil {
		t.Fatal(err)
	}
	if strings.Contains(string(payload), `"documentation"`) {
		t.Fatalf("payload should omit documentation: %s", payload)
	}
}

func TestInspectKeepsFullProcedureSignatureAcrossLineContinuations(t *testing.T) {
	file, err := InspectSource(SourceOptions{
		RootDir:        t.TempDir(),
		Path:           "Main.bas",
		ModuleKind:     "standard",
		IncludePrivate: true,
	}, []byte(`Attribute VB_Name = "Main"
Option Explicit

Public Function CalculateSales( _
    ByVal ws As Worksheet, _
    Optional ByVal includeTax As Boolean = False _
) As Currency
End Function
`))
	if err != nil {
		t.Fatal(err)
	}

	calc := assertSymbol(t, file.Symbols, "CalculateSales", "function")
	want := "Public Function CalculateSales(ByVal ws As Worksheet, Optional ByVal includeTax As Boolean = False) As Currency"
	if calc.Signature != want {
		t.Fatalf("signature = %q, want %q", calc.Signature, want)
	}
}

func TestInspectExtractsSymbolsInsideConditionalCompilationBlocks(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	moduleDir := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	body := `Attribute VB_Name = "Main"
Option Explicit
#If VBA7 Then
Private Declare PtrSafe Function SetTimer Lib "user32" () As LongPtr
Private mTimerId As LongPtr
#Else
Private Declare Function SetTimer Lib "user32" () As Long
Private mTimerId As Long
Private Sub Shadow()
End Sub
#End If ' keep the following declarations unconditional

Public Sub Run()
End Sub
`
	if err := os.WriteFile(filepath.Join(moduleDir, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	result, err := Inspect(Options{RootDir: dir, Config: cfg, IncludePrivate: true})
	if err != nil {
		t.Fatal(err)
	}
	file := result.Files[0]
	assertSymbol(t, file.Symbols, "SetTimer", "declare_function")
	assertSymbol(t, file.Symbols, "mTimerId", "module_variable")
	shadow := assertSymbol(t, file.Symbols, "Shadow", "sub")
	if len(shadow.ConditionalBranches) == 0 {
		t.Fatalf("conditional procedure lacks resolver metadata: %+v", shadow)
	}
	run := assertSymbol(t, file.Symbols, "Run", "sub")
	if len(run.ConditionalBranches) != 0 {
		t.Fatalf("trailing comment on #End If kept later procedure conditional: %+v", run)
	}
}

func TestInspectExtractsSymbolsInsideWhitespaceSeparatedConditionalBlocks(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	moduleDir := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	body := "Attribute VB_Name = \"Main\"\nOption Explicit\n#If\tVBA7\tThen\nPrivate Sub First()\nEnd Sub\n#ElseIf\tWin64\tThen\nPrivate Sub Second()\nEnd Sub\n#End\tIf\nPublic Sub Run()\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(moduleDir, "Main.bas"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	result, err := Inspect(Options{RootDir: dir, Config: cfg, IncludePrivate: true})
	if err != nil {
		t.Fatal(err)
	}
	file := result.Files[0]
	for _, name := range []string{"First", "Second"} {
		symbol := assertSymbol(t, file.Symbols, name, "sub")
		if len(symbol.ConditionalBranches) == 0 {
			t.Fatalf("whitespace-separated conditional procedure %s lacks resolver metadata: %+v", name, symbol)
		}
	}
	run := assertSymbol(t, file.Symbols, "Run", "sub")
	if len(run.ConditionalBranches) != 0 {
		t.Fatalf("procedure after whitespace-separated #End If kept conditional: %+v", run)
	}
}

func TestInspectExtractsClassFieldsPropertiesAndImplements(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	classDir := filepath.Join(dir, "src", "classes")
	if err := os.MkdirAll(classDir, 0o755); err != nil {
		t.Fatal(err)
	}
	body := `VERSION 1.0 CLASS
Attribute VB_Name = "OrderService"
Option Explicit
Implements Contracts.IService
Public WithEvents App As Excel.Application
Private mCount As Long, mName As String
Public Static Property Get Count(ByVal Prefix As String) As Long
End Property
Public Property Let Count(ByVal Value As Long)
End Property
Public Property Let Title$(ByVal Value As String)
End Property
Public Property Set Service(ByRef Value As Object)
End Property
Public Property Set Widget@(ByRef Value As Object)
End Property
`
	if err := os.WriteFile(filepath.Join(classDir, "OrderService.cls"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	result, err := Inspect(Options{RootDir: dir, Config: cfg, IncludePrivate: true})
	if err != nil {
		t.Fatal(err)
	}
	file := result.Files[0]
	if file.ModuleKind != "class" {
		t.Fatalf("module kind = %q, want class", file.ModuleKind)
	}
	assertSymbol(t, file.Symbols, "Contracts.IService", "implements")
	app := assertSymbol(t, file.Symbols, "App", "withevents_field")
	if app.ReturnType != "Excel.Application" {
		t.Fatalf("App return type = %q, want Excel.Application", app.ReturnType)
	}
	assertSymbol(t, file.Symbols, "mCount", "field")
	assertSymbol(t, file.Symbols, "mName", "field")
	getter := assertSymbol(t, file.Symbols, "Count", "property_get")
	if !getter.Static || getter.ReturnType != "Long" || len(getter.Parameters) != 1 || getter.Parameters[0].Name != "Prefix" {
		t.Fatalf("unexpected property get symbol: %+v", getter)
	}
	setter := assertSymbol(t, file.Symbols, "Count", "property_let")
	if len(setter.Parameters) != 1 || setter.Parameters[0].Name != "Value" || setter.Parameters[0].Type != "Long" {
		t.Fatalf("unexpected property let symbol: %+v", setter)
	}
	service := assertSymbol(t, file.Symbols, "Service", "property_set")
	if len(service.Parameters) != 1 || service.Parameters[0].Passing != "ByRef" || service.Parameters[0].Type != "Object" {
		t.Fatalf("unexpected property set symbol: %+v", service)
	}
	title := assertSymbol(t, file.Symbols, "Title$", "property_let")
	if title.ReturnType != "" {
		t.Fatalf("property let return type = %q, want empty", title.ReturnType)
	}
	widget := assertSymbol(t, file.Symbols, "Widget@", "property_set")
	if widget.ReturnType != "" {
		t.Fatalf("property set return type = %q, want empty", widget.ReturnType)
	}
}

func TestInspectIncludesImplicitlyPublicEventDeclarations(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	classDir := filepath.Join(dir, "src", "classes")
	if err := os.MkdirAll(classDir, 0o755); err != nil {
		t.Fatal(err)
	}
	body := `VERSION 1.0 CLASS
Attribute VB_Name = "Notifier"
Option Explicit
Event Changed(ByVal Value As Long)
`
	if err := os.WriteFile(filepath.Join(classDir, "Notifier.cls"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	result, err := Inspect(Options{RootDir: dir, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	if len(result.Files) != 1 {
		t.Fatalf("files = %+v, want one class module", result.Files)
	}
	event := assertSymbol(t, result.Files[0].Symbols, "Changed", "event")
	if event.Visibility != "" {
		t.Fatalf("implicit event visibility = %q, want empty/default-public metadata", event.Visibility)
	}
}

func TestInspectSidecarFormCodeAvoidsDuplicateFrmSymbols(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.UserForm.CodeSource = "sidecar"
	formsDir := filepath.Join(dir, "src", "forms")
	if err := os.MkdirAll(filepath.Join(formsDir, "code"), 0o755); err != nil {
		t.Fatal(err)
	}
	frm := "VERSION 5.00\nBegin {GUID} UserForm1\nEnd\nAttribute VB_Name = \"UserForm1\"\n\nPrivate Sub StaleFrm()\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(formsDir, "UserForm1.frm"), []byte(frm), 0o644); err != nil {
		t.Fatal(err)
	}
	sidecar := "Option Explicit\nPublic Sub UserForm_Initialize()\nEnd Sub\n"
	if err := os.WriteFile(filepath.Join(formsDir, "code", "UserForm1.bas"), []byte(sidecar), 0o644); err != nil {
		t.Fatal(err)
	}

	result, err := Inspect(Options{RootDir: dir, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	if result.Summary.Files != 1 {
		t.Fatalf("files = %d, want 1: %+v", result.Summary.Files, result.Files)
	}
	file := result.Files[0]
	if file.ModuleKind != "form" || file.Path != "src/forms/code/UserForm1.bas" {
		t.Fatalf("unexpected form sidecar file: %+v", file)
	}
	assertSymbol(t, file.Symbols, "UserForm_Initialize", "sub")
	assertNoSymbol(t, file.Symbols, "StaleFrm")
}

func TestDiscoverSidecarFormCodeWithoutDesignerArtifact(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.UserForm.CodeSource = "sidecar"
	formsCode := filepath.Join(dir, "src", "forms", "code")
	if err := os.MkdirAll(formsCode, 0o755); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(formsCode, "Settings.bas")
	if err := os.WriteFile(path, []byte("Option Explicit\nPrivate Sub UserForm_Initialize()\nEnd Sub\n"), 0o644); err != nil {
		t.Fatal(err)
	}

	files, err := DiscoverSourceFiles(Options{RootDir: dir, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	if len(files) != 1 || files[0].ModuleKind != "form" || files[0].Path != filepath.Clean(path) {
		t.Fatalf("unexpected sidecar classification: %+v", files)
	}
	file, included, err := SourceFileForPath(dir, cfg, path)
	if err != nil {
		t.Fatal(err)
	}
	if !included || file.ModuleKind != "form" {
		t.Fatalf("unexpected direct sidecar classification: included=%v file=%+v", included, file)
	}
}

func TestConfiguredFormRootClassificationAndRelatedPaths(t *testing.T) {
	for _, location := range []string{"relative", "absolute inside", "absolute outside"} {
		t.Run(location, func(t *testing.T) {
			root := t.TempDir()
			cfg := config.Default()
			cfg.UserForm.CodeSource = "sidecar"
			formsRoot := filepath.Join(root, "src", "forms")
			if location == "absolute outside" {
				formsRoot = filepath.Join(t.TempDir(), "forms")
			}
			if location != "relative" {
				cfg.Src.Forms = formsRoot
			}
			code := filepath.Join(formsRoot, "code", "Dialog.bas")
			frm := filepath.Join(formsRoot, "Dialog.frm")
			standard := filepath.Join(root, "src", "modules", "Main.bas")
			class := filepath.Join(root, "src", "classes", "Widget.cls")
			for _, path := range []string{code, frm, standard, class} {
				if err := os.MkdirAll(filepath.Dir(path), 0755); err != nil {
					t.Fatal(err)
				}
				if err := os.WriteFile(path, []byte("Option Explicit\nSub Probe()\nEnd Sub\n"), 0644); err != nil {
					t.Fatal(err)
				}
			}
			for _, tc := range []struct{ path, kind string }{{code, "form"}, {standard, "standard"}, {class, "class"}} {
				file, included, err := SourceFileForPath(root, cfg, tc.path)
				if err != nil || !included || string(file.ModuleKind) != tc.kind {
					t.Fatalf("direct %s: %+v %v %v", tc.path, file, included, err)
				}
				if got := kindForPath(root, cfg, tc.path); got != tc.kind {
					t.Fatalf("kind %s=%s, want %s", tc.path, got, tc.kind)
				}
			}
			if _, included, err := SourceFileForPath(root, cfg, filepath.Join(t.TempDir(), "Unknown.bas")); err != nil || included {
				t.Fatalf("unowned source included: %v %v", included, err)
			}
			files, err := DiscoverSourceFiles(Options{RootDir: root, Config: cfg})
			if err != nil || len(files) != 3 {
				t.Fatalf("discovered: %+v %v", files, err)
			}
			found := false
			for _, file := range files {
				if file.Path == code {
					found = file.ModuleKind == "form"
				}
				if file.Path == frm {
					t.Fatal("stale .frm duplicated sidecar")
				}
			}
			if !found {
				t.Fatal("configured form sidecar not discovered")
			}
			for _, pair := range [][2]string{{code, frm}, {frm, code}} {
				paths, err := RelatedSourcePaths(root, cfg, pair[0])
				if err != nil || len(paths) != 2 || paths[1] != pair[1] {
					t.Fatalf("related paths=%v %v", paths, err)
				}
			}
			// A watcher deletion still classifies the configured code path, and
			// removing its sidecar restores eligibility of the saved .frm.
			if err := os.Remove(code); err != nil {
				t.Fatal(err)
			}
			file, included, err := SourceFileForPath(root, cfg, code)
			if err != nil || !included || file.ModuleKind != "form" {
				t.Fatalf("deleted sidecar: %+v %v %v", file, included, err)
			}
			file, included, err = SourceFileForPath(root, cfg, frm)
			if err != nil || !included || file.ModuleKind != "form" {
				t.Fatalf("restored .frm: %+v %v %v", file, included, err)
			}
		})
	}
}

func TestInspectModuleFilter(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	moduleDir := filepath.Join(dir, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(moduleDir, "A.bas"), []byte("Attribute VB_Name = \"A\"\nPublic Sub RunA()\nEnd Sub\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(moduleDir, "B.bas"), []byte("Attribute VB_Name = \"B\"\nPublic Sub RunB()\nEnd Sub\n"), 0o644); err != nil {
		t.Fatal(err)
	}

	result, err := Inspect(Options{RootDir: dir, Config: cfg, Module: "b"})
	if err != nil {
		t.Fatal(err)
	}
	if len(result.Files) != 1 || result.Files[0].ModuleName != "B" {
		t.Fatalf("unexpected module filter result: %+v", result.Files)
	}
}

func TestInspectClassFileUnderWorkbookRootIsDocumentModule(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	workbookDir := filepath.Join(dir, "src", "workbook")
	if err := os.MkdirAll(workbookDir, 0o755); err != nil {
		t.Fatal(err)
	}
	body := `VERSION 1.0 CLASS
Attribute VB_Name = "ThisWorkbook"
Option Explicit
Public Sub Workbook_Open()
End Sub
`
	if err := os.WriteFile(filepath.Join(workbookDir, "ThisWorkbook.cls"), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}

	result, err := Inspect(Options{RootDir: dir, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	if len(result.Files) != 1 {
		t.Fatalf("files = %+v, want one workbook document", result.Files)
	}
	if result.Files[0].ModuleKind != "document" {
		t.Fatalf("module kind = %q, want document", result.Files[0].ModuleKind)
	}
}

func assertSymbol(t *testing.T, symbols []Symbol, name, kind string) Symbol {
	t.Helper()
	for _, symbol := range symbols {
		if symbol.Name == name && symbol.Kind == kind {
			return symbol
		}
	}
	t.Fatalf("missing symbol %s/%s in %+v", name, kind, symbols)
	return Symbol{}
}

func assertNoSymbol(t *testing.T, symbols []Symbol, name string) {
	t.Helper()
	for _, symbol := range symbols {
		if symbol.Name == name {
			t.Fatalf("unexpected symbol %s in %+v", name, symbols)
		}
	}
}
