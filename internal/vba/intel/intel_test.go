package intel

import (
	"context"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"
	"time"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/lint"
	vbaast "github.com/harumiWeb/xlflow/internal/vba/ast"
	vbacfg "github.com/harumiWeb/xlflow/internal/vba/cfg"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestDiagnosticsContextReturnsNoPartialResultsWhenAlreadyCanceled(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	ctx, cancel := context.WithCancel(context.Background())
	cancel()
	diagnostics := analyzer.DiagnosticsContext(ctx, Document{
		Path:   filepath.Join(t.TempDir(), "Main.bas"),
		Source: "Option Explicit\nSub Broken(\n",
	})
	if len(diagnostics) != 0 {
		t.Fatalf("canceled diagnostics = %+v, want none", diagnostics)
	}
}

func TestDocumentSymbolsContextChecksCancellationBeforeParsing(t *testing.T) {
	snapshot := NewAnalysisSnapshot(Document{Path: "Main.bas", Source: "Sub Main()\nEnd Sub\n"})
	parsed := false
	snapshot.parseDocument = func(path string, source []byte) (*vbaast.ParsedDocument, error) {
		parsed = true
		return vbaast.ParseDocument(path, source)
	}
	ctx, cancel := context.WithCancel(context.Background())
	cancel()
	_, err := (Analyzer{}).DocumentSymbolsContext(ctx, snapshot.Document())
	if !errors.Is(err, context.Canceled) {
		t.Fatalf("canceled document symbols = %v, want context.Canceled", err)
	}
	if parsed {
		t.Fatal("canceled document symbols started parsing")
	}
}

func TestDiagnosticsWrapperMatchesDiagnosticsContext(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:   filepath.Join(t.TempDir(), "Main.bas"),
		Source: "Option Explicit\nSub Test()\n    Dim dict As Scripting.Dictionary\n    dict.Add \"A\"\nEnd Sub\n",
	}
	legacy := analyzer.Diagnostics(doc)
	contextual := analyzer.DiagnosticsContext(context.Background(), doc)
	if !reflect.DeepEqual(legacy, contextual) {
		t.Fatalf("Diagnostics wrapper changed results:\nlegacy=%+v\ncontextual=%+v", legacy, contextual)
	}
}

func TestDiagnosticsHandlesMalformedSourceAndJapaneseText(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		URI:    "file:///C:/work/%E6%97%A5%E6%9C%AC/Main.bas",
		Path:   filepath.Join(t.TempDir(), "日本", "Main.bas"),
		Source: "Sub Broken()\n    Debug.Print \"日本語\"\n",
	}

	diagnostics := analyzer.Diagnostics(doc)
	if len(diagnostics) == 0 {
		t.Fatal("expected diagnostics for malformed source")
	}
	for _, diag := range diagnostics {
		if diag.Source != "xlflow" {
			t.Fatalf("diagnostic source = %q, want xlflow", diag.Source)
		}
		if diag.Range.Start.Character < 0 || diag.Range.End.Character < 0 {
			t.Fatalf("negative range in diagnostic: %+v", diag)
		}
	}
}

func TestDiagnosticsExposeParserRecoveryContext(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Main(
    Range("A1").Value = 1
End Sub
`,
	}

	recovery := diagnosticsByCode(analyzer.Diagnostics(doc), "VB014")
	if len(recovery) != 1 {
		t.Fatalf("VB014 diagnostics = %+v, want one parser recovery diagnostic", recovery)
	}
	if recovery[0].Range.Start.Line < 0 || recovery[0].Range.Start.Character < 0 {
		t.Fatalf("VB014 range = %+v, want a concrete recovery location", recovery[0].Range)
	}
	if !strings.Contains(recovery[0].Message, "Parser recovery:") || !strings.Contains(recovery[0].Message, "context") {
		t.Fatalf("VB014 message = %q, want parser node and source context", recovery[0].Message)
	}
}

func TestDiagnosticsKeepDeclarationRecoveryAndTypeCharacterSemantics(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	malformed := Document{
		Path:   filepath.Join(t.TempDir(), "Malformed.bas"),
		Source: "Attribute VB_Name = \"Malformed\"\nOption Explicit\nSub Main()\n    Dim x As Double, Dim i As Long\n    x = 1: i = 1\nEnd Sub\n",
	}
	malformedDiagnostics := analyzer.Diagnostics(malformed)
	if got := diagnosticsByCode(malformedDiagnostics, "VB014"); len(got) != 1 {
		t.Fatalf("malformed declaration diagnostics = %+v, want one VB014", malformedDiagnostics)
	}
	for _, code := range []string{"VB005", "VB019", "VB020"} {
		if got := diagnosticsByCode(malformedDiagnostics, code); len(got) != 0 {
			t.Fatalf("malformed declaration should not synthesize %s: %+v", code, got)
		}
	}

	typed := Document{
		Path:   filepath.Join(t.TempDir(), "Typed.bas"),
		Source: "Attribute VB_Name = \"Typed\"\nOption Explicit\nSub Main()\n    Dim text$, whole%, longValue&, singleValue!, doubleValue#, money@, longLong^\nEnd Sub\n",
	}
	typedDiagnostics := analyzer.Diagnostics(typed)
	for _, code := range []string{"VB005", "VB014", "VB019"} {
		if got := diagnosticsByCode(typedDiagnostics, code); len(got) != 0 {
			t.Fatalf("identifier type character should suppress %s: %+v", code, got)
		}
	}
}

func TestLintDiagnosticMessagePreservesRecoveryMetadataWithoutContext(t *testing.T) {
	message := lintDiagnosticMessage(lint.Issue{
		Code:        "VB014",
		Message:     "VBA parser recovery detected.",
		ParserNode:  "MISSING",
		ParserToken: ")",
	})
	if !strings.Contains(message, "Parser recovery: MISSING") || !strings.Contains(message, `near ")"`) {
		t.Fatalf("parser recovery metadata was dropped without context: %q", message)
	}
}

func TestDiagnosticsUseSharedLintRulesForUnsavedContent(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Range("A1").Select
End Sub
`,
	}

	diagnostics := analyzer.Diagnostics(doc)
	if !hasDiagnostic(diagnostics, "VB002") {
		t.Fatalf("VB002 diagnostic missing: %+v", diagnostics)
	}

	doc.Source = `Option Explicit
Public Sub Run()
    missingValue = 1
End Sub
`
	diagnostics = analyzer.Diagnostics(doc)
	if !hasDiagnostic(diagnostics, "VB029") {
		t.Fatalf("VB029 diagnostic missing: %+v", diagnostics)
	}

	doc.Source = `Option Explicit
Public Sub Run()
    ?? "hoge"
End Sub
`
	diagnostics = analyzer.Diagnostics(doc)
	if !hasDiagnostic(diagnostics, "VB032") {
		t.Fatalf("VB032 diagnostic missing: %+v", diagnostics)
	}

	doc.Source = `Option Explicit
Public Sub Run()
    Dim missingValue As Long
    missingValue = 1
    Debug.Print missingValue
End Sub
`
	doc.Source = `Attribute VB_Name = "Main"
` + doc.Source
	if diagnostics := analyzer.Diagnostics(doc); len(diagnostics) != 0 {
		t.Fatalf("expected undeclared diagnostic to clear, got %+v", diagnostics)
	}

	doc.Source = `Attribute VB_Name = "Main"
Option Explicit
Public Sub Run()
    Range("A1").Value = 1
End Sub
`
	if diagnostics := analyzer.Diagnostics(doc); len(diagnostics) != 0 {
		t.Fatalf("expected diagnostics to clear, got %+v", diagnostics)
	}
}

func TestDiagnosticsVB009AllowsClosedVBAStringsWithBackslashEscapedQuotes(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	valid := Document{
		Path: filepath.Join(t.TempDir(), "Valid.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim value As String
    value = "prefix \""quoted\"""
End Sub
`,
	}
	if got := diagnosticsByCode(analyzer.Diagnostics(valid), "VB009"); len(got) != 0 {
		t.Fatalf("closed VBA string diagnostic = %+v, want none", got)
	}

	invalid := Document{
		Path: filepath.Join(t.TempDir(), "Invalid.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim value As String
    value = "prefix \""
End Sub
`,
	}
	if got := diagnosticsByCode(analyzer.Diagnostics(invalid), "VB009"); len(got) != 1 {
		t.Fatalf("unclosed C-style quote escape diagnostic = %+v, want one", got)
	}
}

func TestDiagnosticsVB026MatchesParsedHandlerContext(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub TrailingColon()
  On Error GoTo Handler:
  Exit Sub
Handler:
  Resume Next
End Sub

Sub SingleLineIf()
  If True Then On Error GoTo Handler
  Exit Sub
Handler:
  Resume Next
End Sub

Sub ResetHandler()
  On Error GoTo Handler
  On Error GoTo 0
Handler:
  Resume Next
End Sub

Sub RetargetHandler()
  On Error GoTo FirstHandler
  On Error GoTo SecondHandler
FirstHandler:
  Resume Next
SecondHandler:
  Resume Next
End Sub

Sub BareResume()
  Resume Next
End Sub
`,
	}

	vb026 := diagnosticsByCode(analyzer.Diagnostics(doc), "VB026")
	if len(vb026) != 3 {
		t.Fatalf("VB026 diagnostics = %+v, want only resumes without an active On Error GoTo handler", vb026)
	}
	for _, line := range []int{19, 26, 32} {
		if !hasDiagnosticAtLine(vb026, line) {
			t.Fatalf("VB026 diagnostics = %+v, missing zero-based line %d", vb026, line)
		}
	}
	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB014"); len(got) != 0 {
		t.Fatalf("valid handler syntax should not trigger parser recovery: %+v", got)
	}
}

func TestDiagnosticsPreserveLintResultsWhenProcedureIRBuildFails(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	snapshot := NewAnalysisSnapshot(Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Range("A1").Select
End Sub
`,
		Version: 1,
	})
	wantErr := errors.New("procedure IR unavailable")
	if _, _, err := snapshot.ProcedureIR(func() (procedureir.DocumentIR, error) {
		return procedureir.DocumentIR{}, wantErr
	}); !errors.Is(err, wantErr) {
		t.Fatalf("seed procedure IR error = %v, want %v", err, wantErr)
	}

	diagnostics := analyzer.Diagnostics(snapshot.Document())
	if !hasDiagnostic(diagnostics, "VB002") {
		t.Fatalf("lint diagnostic was discarded: %+v", diagnostics)
	}
	vba000 := diagnosticsByCode(diagnostics, "VBA000")
	if len(vba000) != 1 || !strings.Contains(vba000[0].Message, wantErr.Error()) {
		t.Fatalf("procedure IR error diagnostic = %+v, want %q", vba000, wantErr)
	}
}

func TestProcedureNameConstantQuickFixPreservesCRLFRange(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.Config.Lint.ProcedureNameConstant = config.ProcedureNameConstantConfig{
		Enabled:      true,
		ConstantName: "PROCEDURE_NAME",
	}
	line := "    Const PROCEDURE_NAME As String = \"OldName\""
	source := "Option Explicit\r\nPublic Sub Foo()\r\n" + line + "\r\nEnd Sub\r\n"
	start := strings.Index(line, "\"OldName\"")
	if start < 0 {
		t.Fatal("test literal missing")
	}
	wantRange := Range{
		Start: Position{Line: 2, Character: utf16Len(line[:start])},
		End:   Position{Line: 2, Character: utf16Len(line[:start+len("\"OldName\"")])},
	}
	actions, err := analyzer.CodeActions(Document{
		Path:   filepath.Join(t.TempDir(), "Main.bas"),
		Source: source,
	}, wantRange)
	if err != nil {
		t.Fatal(err)
	}
	for _, action := range actions {
		if action.Kind == "quickfix" {
			if len(action.Edits) != 1 || action.Edits[0].Range != wantRange || action.Edits[0].NewText != "\"Foo\"" {
				t.Fatalf("quick fix = %+v, want range %+v and replacement %q", action, wantRange, "\"Foo\"")
			}
			return
		}
	}
	t.Fatalf("VB044 quick fix missing: %+v", actions)
}

func TestCodeActionsContextFiltersKindsBeforeParsing(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.Config.Lint.ProcedureNameConstant = config.ProcedureNameConstantConfig{
		Enabled: true, ConstantName: "PROCEDURE_NAME",
	}
	doc := Document{
		Path:   filepath.Join(analyzer.RootDir, "Main.bas"),
		Source: "Public Sub Run()\n    Const PROCEDURE_NAME As String = \"Old\"\nEnd Sub\n",
	}
	snapshot := NewAnalysisSnapshot(doc)
	doc.Snapshot = snapshot
	defer snapshot.Retire()

	for _, only := range [][]string{{"source.organizeImports"}, {"refactor.extract"}, {"quickfix.other"}} {
		actions, err := analyzer.CodeActionsContext(context.Background(), doc, Range{}, only)
		if err != nil {
			t.Fatalf("CodeActionsContext(%v) error = %v", only, err)
		}
		if len(actions) != 0 {
			t.Fatalf("CodeActionsContext(%v) = %+v, want no actions", only, actions)
		}
	}
	if got := snapshot.ParseCount(); got != 0 {
		t.Fatalf("unsupported code-action kinds parsed document %d times", got)
	}
}

func TestCodeActionsContextDisabledVB044QuickFixSkipsParsing(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.DB = nil // No type-backed correction provider is available.
	analyzer.Config.Lint.RequireOptionExplicit = false
	analyzer.Config.Lint.DetectUnusedLocalVariables = false
	doc := Document{
		Path:   filepath.Join(analyzer.RootDir, "Main.bas"),
		Source: "Public Sub Run()\n    Const PROCEDURE_NAME As String = \"Old\"\nEnd Sub\n",
	}
	snapshot := NewAnalysisSnapshot(doc)
	doc.Snapshot = snapshot
	defer snapshot.Retire()

	actions, err := analyzer.CodeActionsContext(context.Background(), doc, Range{}, []string{"quickfix"})
	if err != nil {
		t.Fatal(err)
	}
	if len(actions) != 0 {
		t.Fatalf("disabled VB044 quickfix actions = %+v, want none", actions)
	}
	if got := snapshot.ParseCount(); got != 0 {
		t.Fatalf("disabled VB044 quickfix parsed document %d times", got)
	}
}

func TestCodeActionKindMatchingPreservesProtocolStrings(t *testing.T) {
	tests := []struct {
		name string
		kind string
		only []string
		want bool
	}{
		{name: "empty request kind is root", kind: "quickfix", only: []string{""}, want: true},
		{name: "exact", kind: "quickfix", only: []string{"quickfix"}, want: true},
		{name: "hierarchical parent", kind: "refactor.rewrite", only: []string{"refactor"}, want: true},
		{name: "hierarchical exact", kind: "refactor.rewrite", only: []string{"refactor.rewrite"}, want: true},
		{name: "child does not match parent action", kind: "refactor.rewrite", only: []string{"refactor.rewrite.more"}, want: false},
		{name: "case is significant", kind: "quickfix", only: []string{"QuickFix"}, want: false},
		{name: "spacing is significant", kind: "quickfix", only: []string{" quickfix"}, want: false},
	}
	for _, test := range tests {
		t.Run(test.name, func(t *testing.T) {
			if got := codeActionKindAllowed(test.kind, test.only); got != test.want {
				t.Fatalf("codeActionKindAllowed(%q, %#v) = %v, want %v", test.kind, test.only, got, test.want)
			}
		})
	}
}

func TestCodeActionsContextQuickFixDoesNotBuildProcedureIR(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.Config.Lint.ProcedureNameConstant = config.ProcedureNameConstantConfig{
		Enabled: true, ConstantName: "PROCEDURE_NAME",
	}
	doc := Document{
		Path:   filepath.Join(analyzer.RootDir, "Main.bas"),
		Source: "Public Sub Run()\n    Const PROCEDURE_NAME As String = \"Old\"\nEnd Sub\n",
	}
	snapshot := NewAnalysisSnapshot(doc)
	doc.Snapshot = snapshot
	defer snapshot.Retire()

	actions, err := analyzer.CodeActionsContext(context.Background(), doc, Range{
		Start: Position{Line: 1}, End: Position{Line: 1, Character: 100},
	}, []string{"quickfix"})
	if err != nil {
		t.Fatal(err)
	}
	if len(actions) != 1 || actions[0].Kind != "quickfix" || len(actions[0].Edits) != 1 || actions[0].Edits[0].NewText != `"Run"` {
		t.Fatalf("quickfix actions = %+v, want one VB044 quickfix", actions)
	}
	if got := snapshot.ProcedureArtifactStats(); got.IRBuild != 0 || got.CFGBuild != 0 {
		t.Fatalf("CodeActionsContext built procedure artifacts: %+v", got)
	}
}

func TestCodeActionsContextRespectsProcedureNameConstantSuppression(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.Config.Lint.ProcedureNameConstant = config.ProcedureNameConstantConfig{
		Enabled: true, ConstantName: "PROCEDURE_NAME",
	}
	source := "Public Sub Run()\n    Const PROCEDURE_NAME As String = \"Old\" ' xlflow:disable-line VB044\nEnd Sub\n"
	doc := Document{Path: filepath.Join(analyzer.RootDir, "Main.bas"), Source: source}
	start := strings.Index(source, `"Old"`)
	selection := Range{
		Start: positionForDocumentByteOffset(doc, start),
		End:   positionForDocumentByteOffset(doc, start+len(`"Old"`)),
	}
	actions, err := analyzer.CodeActionsContext(context.Background(), doc, selection, []string{"quickfix"})
	if err != nil {
		t.Fatal(err)
	}
	if len(actions) != 0 {
		t.Fatalf("suppressed VB044 actions = %+v, want none", actions)
	}
}

func TestCodeActionsContextMatchesLintVB044VisibilityAcrossSuppressions(t *testing.T) {
	tests := []struct {
		name       string
		beforeLine string
		suffix     string
	}{
		{name: "unsuppressed", beforeLine: "", suffix: ""},
		{name: "disable-line", beforeLine: "", suffix: " ' xlflow:disable-line VB044"},
		{name: "disable-next-line", beforeLine: "    ' xlflow:disable-next-line VB044\n", suffix: ""},
		// These controls are intentionally unrecognized by the current
		// suppression parser. Keep them in the compatibility table so the
		// CodeAction path cannot invent suppression semantics that lint lacks.
		{name: "unrecognized-block-control", beforeLine: "    ' xlflow:disable-block VB044\n", suffix: ""},
		{name: "unrecognized-file-control", beforeLine: "    ' xlflow:disable-file VB044\n", suffix: ""},
		{name: "unrecognized-family-control", beforeLine: "    ' xlflow:disable-family VB044\n", suffix: ""},
	}
	for _, test := range tests {
		t.Run(test.name, func(t *testing.T) {
			analyzer := newTestAnalyzer(t)
			analyzer.Config.Lint.ProcedureNameConstant = config.ProcedureNameConstantConfig{
				Enabled: true, ConstantName: "PROCEDURE_NAME",
			}
			root := analyzer.RootDir
			source := "Public Sub Run()\n" + test.beforeLine + "    Const PROCEDURE_NAME As String = \"Old\"" + test.suffix + "\nEnd Sub\n"
			doc := Document{Path: filepath.Join(root, "Main.bas"), Source: source}
			start := strings.Index(source, `"Old"`)
			if start < 0 {
				t.Fatal("test literal missing")
			}
			selection := Range{
				Start: positionForDocumentByteOffset(doc, start),
				End:   positionForDocumentByteOffset(doc, start+len(`"Old"`)),
			}

			parsed, err := vbaast.ParseDocument(doc.Path, []byte(doc.Source))
			if err != nil {
				t.Fatal(err)
			}
			defer parsed.Close()
			linter := lint.Linter{RootDir: root, Config: analyzer.Config}
			issues, err := linter.LintParsed(parsed)
			if err != nil {
				t.Fatal(err)
			}
			want := 0
			for _, issue := range issues {
				if issue.Code == "VB044" {
					want++
				}
			}

			actions, err := analyzer.CodeActionsContext(context.Background(), doc, selection, []string{"quickfix"})
			if err != nil {
				t.Fatal(err)
			}
			if len(actions) != want {
				t.Fatalf("CodeActionsContext actions = %+v, want %d actions matching LintParsed VB044 visibility", actions, want)
			}
		})
	}
}

func TestCodeActionsContextCancellationReturnsWithoutWork(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.Config.Lint.ProcedureNameConstant = config.ProcedureNameConstantConfig{
		Enabled: true, ConstantName: "PROCEDURE_NAME",
	}
	ctx, cancel := context.WithCancel(context.Background())
	cancel()
	actions, err := analyzer.CodeActionsContext(ctx, Document{Source: "Public Sub Run()\nEnd Sub\n"}, Range{}, nil)
	if !errors.Is(err, context.Canceled) {
		t.Fatalf("canceled CodeActionsContext error = %v, want context.Canceled", err)
	}
	if actions != nil {
		t.Fatalf("canceled CodeActionsContext actions = %+v, want nil", actions)
	}
}

func TestDiagnosticsIncludeAnalyzerNonShortCircuitObjectGuard(t *testing.T) {
	analyzer := withRealtimeFindings(newTestAnalyzer(t), []RealtimeFinding{{
		Code: "VBA212", Severity: "warning", Line: 4,
		Message: "deck.Count dereferences deck in the same non-short-circuit boolean expression (OR).",
	}})
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim deck As Collection
    If deck Is Nothing Or deck.Count = 0 Then Exit Sub
End Sub
`,
	}

	diagnostics := analyzer.Diagnostics(doc)
	vba212 := diagnosticsByCode(diagnostics, "VBA212")
	if len(vba212) != 1 || !strings.Contains(vba212[0].Message, "deck.Count dereferences deck") {
		t.Fatalf("VBA212 diagnostic missing: %+v", diagnostics)
	}
	if vba212[0].Range.Start.Line != 3 {
		t.Fatalf("VBA212 range line = %+v, want zero-based line 3", vba212[0].Range)
	}
}

func TestDiagnosticsIncludeAnalyzerRealtimeRuntimeRiskRules(t *testing.T) {
	analyzer := withRealtimeFindings(newTestAnalyzer(t), []RealtimeFinding{
		{Code: "VBA201", Severity: "warning", Line: 7, Message: "Range.Find result found is dereferenced before a Nothing check."},
		{Code: "VBA204", Severity: "warning", Line: 12, Message: "Normal execution can fall through into an error handler."},
		{Code: "VBA208", Severity: "warning", Line: 9, Message: "ReDim Preserve is used on a multi-dimensional array."},
		{Code: "VBA209", Severity: "warning", Line: 10, Message: "deck is compared to Nothing with =."},
		{Code: "VBA224", Severity: "warning", Line: 14, Message: "Conservative analysis found InputBox flowing to Shell."},
	})
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim found As Range
    Dim values() As Variant
    Dim deck As Collection
    Set found = Range("A:A").Find("x")
    Debug.Print found.Address
    ReDim Preserve values(1, 2)
    If deck = Nothing Then Exit Sub
    On Error GoTo Handler
    Debug.Print "ok"
Handler:
    Debug.Print Err.Description
End Sub
`,
	}

	diagnostics := analyzer.Diagnostics(doc)
	for _, code := range []string{"VBA201", "VBA204", "VBA208", "VBA209", "VBA224"} {
		if got := diagnosticsByCode(diagnostics, code); len(got) != 1 {
			t.Fatalf("%s diagnostic count = %d, want 1; all diagnostics: %+v", code, len(got), diagnostics)
		}
	}
}

func TestDiagnosticsVBA204IgnoresHandlerSkippedByGoto(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    On Error GoTo Handler
    Debug.Print "work"
    GoTo Done
Handler:
    Debug.Print Err.Description
Done:
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VBA204"); len(diagnostics) != 0 {
		t.Fatalf("VBA204 should not report a handler skipped by GoTo: %+v", diagnostics)
	}
}

func TestDiagnosticsVBA204IgnoresExplicitGotoHandler(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    On Error GoTo Handler
    GoTo Handler
    Exit Sub
Handler:
    Debug.Print Err.Description
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VBA204"); len(diagnostics) != 0 {
		t.Fatalf("VBA204 should not treat explicit GoTo Handler as fallthrough: %+v", diagnostics)
	}
}

func TestDiagnosticsSuppressAnalyzerNonShortCircuitObjectGuard(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim deck As Collection
    ' xlflow:disable-next-line VBA212
    If deck Is Nothing Or deck.Count = 0 Then Exit Sub
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VBA212"); len(diagnostics) != 0 {
		t.Fatalf("VBA212 should be suppressed for unsaved LSP diagnostics, got %+v", diagnostics)
	}
}

func TestDiagnosticsConvertLintByteColumnsToUTF16AfterJapaneseText(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	line := `    Debug.Print "😀日本": Range("A1").Select`
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: "Option Explicit\nPublic Sub Run()\n" +
			line + "\n" +
			"End Sub\n",
	}

	diagnostics := analyzer.Diagnostics(doc)
	var selectDiag Diagnostic
	foundSelectDiag := false
	for i := range diagnostics {
		if diagnostics[i].Code == "VB002" {
			selectDiag = diagnostics[i]
			foundSelectDiag = true
			break
		}
	}
	if !foundSelectDiag {
		t.Fatalf("VB002 diagnostic missing: %+v", diagnostics)
	}
	want := utf16Len(line[:strings.Index(line, "Select")])
	if selectDiag.Range.Start.Line != 2 || selectDiag.Range.Start.Character != want {
		t.Fatalf("VB002 range start = %+v, want line 2 character %d", selectDiag.Range.Start, want)
	}
}

func TestSignatureHelpResolvesBuiltinMembersAndActiveParameter(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Dim ws As Worksheet
    ws.Range("A1",
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	line := `    ws.Range("A1",`

	help, err := analyzer.SignatureHelp(doc, Position{Line: 3, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one signature", help)
	}
	if got := help.Signatures[0].Label; got != "Excel.Worksheet.Range(Cell1 As Variant, Optional Cell2 As Variant) As Excel.Range" {
		t.Fatalf("signature label = %q", got)
	}
	if help.ActiveParameter != 1 {
		t.Fatalf("active parameter = %d, want 1", help.ActiveParameter)
	}
}

func TestSignatureHelpResolvesParenlessMemberCall(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Dim dict As Scripting.Dictionary
    dict.Add "A",
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	line := `    dict.Add "A",`

	help, err := analyzer.SignatureHelp(doc, Position{Line: 3, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one signature", help)
	}
	if got := help.Signatures[0].Label; got != "Scripting.Dictionary.Add(Key As Variant, Item As Variant) As void" {
		t.Fatalf("signature label = %q", got)
	}
	if help.ActiveParameter != 1 {
		t.Fatalf("active parameter = %d, want 1", help.ActiveParameter)
	}
}

func TestSignatureHelpResolvesParenlessMemberCallAfterSpace(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := "Option Explicit\nSub Test()\n    Dim dict As Scripting.Dictionary\n    dict.Add \nEnd Sub\n"
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	line := "    dict.Add "

	help, err := analyzer.SignatureHelp(doc, Position{Line: 3, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one signature", help)
	}
	if got := help.Signatures[0].Label; got != "Scripting.Dictionary.Add(Key As Variant, Item As Variant) As void" {
		t.Fatalf("signature label = %q", got)
	}
	if help.ActiveParameter != 0 {
		t.Fatalf("active parameter = %d, want 0", help.ActiveParameter)
	}
}

func TestSignatureHelpResolvesProjectFunctionAndNamedArgument(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Function Foo(name As String, count As Long) As Boolean
End Function
Sub Test()
    Foo(name:=
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	line := `    Foo(name:=`

	help, err := analyzer.SignatureHelp(doc, Position{Line: 4, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one signature", help)
	}
	if !strings.Contains(help.Signatures[0].Label, "Foo(name As String, count As Long) As Boolean") {
		t.Fatalf("signature label = %q", help.Signatures[0].Label)
	}
	if help.ActiveParameter != 0 {
		t.Fatalf("active parameter = %d, want named argument index 0", help.ActiveParameter)
	}
}

func TestDocumentationFeedsHoverSignatureCompletionAndDiagnostics(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
''' Calculates sales for the requested sheet.
'''
''' Args:
'''     wss: typo.
'''     ws: Worksheet to aggregate.
'''     includeTax: True to include tax.
'''
''' Returns:
'''     Aggregated amount.
Public Function CalculateSales(ByVal ws As Worksheet, Optional ByVal includeTax As Boolean = False) As Currency
End Function

Public Sub Caller()
    Dim ws As Worksheet
    CalculateSales ws, 
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	hover, err := analyzer.Hover(doc, Position{Line: 15, Character: utf16Len("    Calculate")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Calculates sales") || !strings.Contains(hover.Contents, "Worksheet to aggregate") || !strings.Contains(hover.Contents, "Aggregated amount") {
		t.Fatalf("hover missing documentation: %+v", hover)
	}

	line := "    CalculateSales ws, "
	help, err := analyzer.SignatureHelp(doc, Position{Line: 15, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || help.ActiveParameter != 1 || !strings.Contains(help.Signatures[0].Documentation, "include tax") {
		t.Fatalf("signature help documentation = %+v", help)
	}

	doc.Source = source + "\nSub Complete()\n    Calcul\nEnd Sub\n"
	items, err := analyzer.Completions(doc, Position{Line: 19, Character: utf16Len("    Calcul")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	item, ok := findCompletion(items, "CalculateSales")
	if !ok || !strings.Contains(item.Documentation, "Calculates sales") {
		t.Fatalf("completion documentation missing: %+v", item)
	}

	diagnostics := analyzer.Diagnostics(doc)
	vb040 := diagnosticsByCode(diagnostics, "VB040")
	if len(vb040) != 1 || !strings.Contains(vb040[0].Message, `Did you mean "ws"`) {
		t.Fatalf("VB040 diagnostic missing suggestion: %+v", vb040)
	}
}

func TestHoverShowsFullMultilineProcedureDeclaration(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
''' Calculates sales for the requested sheet.
'''
''' Args:
'''     ws: Worksheet to aggregate.
'''     includeTax: True to include tax.
'''
''' Returns:
'''     Aggregated amount.
Public Function CalculateSales( _
    ByVal ws As Worksheet, _
    Optional ByVal includeTax As Boolean = False _
) As Currency
End Function

Public Sub Caller()
    CalculateSales
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	hoverLine := "    CalculateSales"
	hover, err := analyzer.Hover(doc, Position{Line: 16, Character: utf16Len(hoverLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil {
		t.Fatal("hover = nil")
	}
	for _, want := range []string{
		"Public Function CalculateSales(ByVal ws As Worksheet, Optional ByVal includeTax As Boolean = False) As Currency",
		"Worksheet to aggregate.",
		"Aggregated amount.",
	} {
		if !strings.Contains(hover.Contents, want) {
			t.Fatalf("hover contents missing %q:\n%s", want, hover.Contents)
		}
	}
}

func TestDocumentationSnippetCompletion(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
'''
Public Function FindCustomer(ByVal customerCode As String) As Customer
End Function
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	items, err := analyzer.Completions(doc, Position{Line: 1, Character: utf16Len("'''")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	item, ok := findCompletion(items, "Generate documentation comment for FindCustomer")
	if !ok {
		t.Fatalf("documentation snippet missing: %+v", items)
	}
	if !item.Snippet || item.ReplaceRange == nil || !strings.Contains(item.InsertText, "customerCode: ${2:Parameter description.}") || !strings.Contains(item.InsertText, "Returns:") {
		t.Fatalf("unexpected documentation snippet: %+v", item)
	}
}

func TestRubberduckAnnotationCompletionInComments(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := "Option Explicit\n'@D\n"
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	items, err := analyzer.Completions(doc, Position{Line: 1, Character: utf16Len("'@D")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	item, ok := findCompletion(items, "@Description")
	if !ok {
		t.Fatalf("@Description completion missing: %+v", items)
	}
	if !item.Snippet || item.InsertText != `@Description("${1:Description.}")` || item.ReplaceRange == nil {
		t.Fatalf("unexpected @Description completion: %+v", item)
	}
	if item.ReplaceRange.Start.Character != utf16Len("'") || item.ReplaceRange.End.Character != utf16Len("'@D") {
		t.Fatalf("replace range = %+v", item.ReplaceRange)
	}
	if hasCompletion(items, "@ModuleDescription") {
		t.Fatalf("@ModuleDescription should not match @D prefix: %+v", items)
	}
	if hasCompletion(items, "@ExpectedError") {
		t.Fatalf("@ExpectedError should not match @D prefix: %+v", items)
	}

	source = "Option Explicit\n'@\n"
	doc.Source = source
	items, err = analyzer.Completions(doc, Position{Line: 1, Character: utf16Len("'@")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	for _, want := range []string{"@Description", "@ModuleDescription", "@VariableDescription", "@ExpectedError", "@TestCase", "@Skip", "@Todo"} {
		if !hasCompletion(items, want) {
			t.Fatalf("%s completion missing: %+v", want, items)
		}
	}
	item, ok = findCompletion(items, "@ExpectedError")
	if !ok || !item.Snippet || item.InsertText != `@ExpectedError(${1:5})` || item.ReplaceRange == nil {
		t.Fatalf("unexpected @ExpectedError completion: %+v", item)
	}

	source = "Option Explicit\n'@S\n"
	doc.Source = source
	items, err = analyzer.Completions(doc, Position{Line: 1, Character: utf16Len("'@S")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	item, ok = findCompletion(items, "@Skip")
	if !ok || !item.Snippet || item.InsertText != `@Skip("${1:Reason}")` || item.ReplaceRange == nil {
		t.Fatalf("unexpected @Skip completion: %+v", item)
	}
	if hasCompletion(items, "@Todo") {
		t.Fatalf("@Todo should not match @S prefix: %+v", items)
	}

	source = "Option Explicit\n'@T\n"
	doc.Source = source
	items, err = analyzer.Completions(doc, Position{Line: 1, Character: utf16Len("'@T")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	item, ok = findCompletion(items, "@Todo")
	if !ok || !item.Snippet || item.InsertText != `@Todo("${1:Reason}")` || item.ReplaceRange == nil {
		t.Fatalf("unexpected @Todo completion: %+v", item)
	}
	item, ok = findCompletion(items, "@TestCase")
	if !ok || !item.Snippet || item.InsertText != `@TestCase(${1:1, 2, 3})` || item.ReplaceRange == nil {
		t.Fatalf("unexpected @TestCase completion: %+v", item)
	}
}

func TestRubberduckAnnotationCompletionIgnoresStrings(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := "Option Explicit\nPublic Sub Run()\n    Debug.Print \"@D\"\nEnd Sub\n"
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(`    Debug.Print "@D`)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hasCompletion(items, "@Description") {
		t.Fatalf("annotation completion should not appear in strings: %+v", items)
	}

	doc.Source = "Option Explicit\n'@Description(\"email@example.com\")\n"
	items, err = analyzer.Completions(doc, Position{Line: 1, Character: utf16Len(`'@Description("email@`)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hasCompletion(items, "@Description") {
		t.Fatalf("annotation completion should not appear inside annotation text: %+v", items)
	}
}

func TestDocumentationMarkerSuppressesOrdinaryCompletionsWithoutTarget(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := "Option Explicit\n'''\nPub\n"
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	items, err := analyzer.Completions(doc, Position{Line: 1, Character: utf16Len("'''")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if len(items) != 0 {
		t.Fatalf("doc marker should not fall through to ordinary completions: %+v", items)
	}
}

func TestCommentCompletionSuppressesOrdinarySuggestions(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := "Option Explicit\n' TODO\nPublic Sub Run()\nEnd Sub\n"
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	items, err := analyzer.Completions(doc, Position{Line: 1, Character: utf16Len("' T")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if len(items) != 0 {
		t.Fatalf("ordinary comment should not fall through to completions: %+v", items)
	}

	items, err = analyzer.Completions(doc, Position{Line: 1, Character: utf16Len("'")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if len(items) != 0 {
		t.Fatalf("apostrophe trigger should not fall through to completions: %+v", items)
	}
}

func TestHoverUsesRubberduckDescriptionOnProjectCall(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
'@Description("This is documentation text.")
Public Sub Run()
End Sub

Public Sub Caller()
    Call Run
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	hoverLine := "    Call Run"
	hover, err := analyzer.Hover(doc, Position{Line: 6, Character: utf16Len(hoverLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "This is documentation text.") {
		t.Fatalf("rubberduck description missing from hover: %+v", hover)
	}
}

func TestSignatureHelpResolvesVBABuiltinFunction(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    MsgBox "Hello",
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	line := `    MsgBox "Hello",`

	help, err := analyzer.SignatureHelp(doc, Position{Line: 2, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one signature", help)
	}
	if got := help.Signatures[0].Label; got != "VBA.Global.MsgBox(Prompt As Variant, Optional Buttons As VbMsgBoxStyle, Optional Title As Variant, Optional HelpFile As Variant, Optional Context As Variant) As VbMsgBoxResult" {
		t.Fatalf("signature label = %q", got)
	}
	if help.ActiveParameter != 1 {
		t.Fatalf("active parameter = %d, want 1", help.ActiveParameter)
	}
}

func TestSignatureHelpResolvesFormattedNestedCallTarget(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Debug.Print IIf(True, MsgBox(
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	line := `    Debug.Print IIf(True, MsgBox(`

	help, err := analyzer.SignatureHelp(doc, Position{Line: 2, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one MsgBox signature", help)
	}
	if got := help.Signatures[0].Label; !strings.HasPrefix(got, "VBA.Global.MsgBox(") {
		t.Fatalf("signature label = %q, want MsgBox signature", got)
	}
}

func TestDiagnosticsTreatErrAsBuiltinGlobal(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test(expected As Variant, actual As Variant)
    If IsObject(expected) Or IsObject(actual) Then
        Err.Raise vbObjectError + 514, "XlflowAssert.AssertEquals", "AssertEquals supports scalar values only. Compare object properties such as Range.Value2."
    End If
End Sub
`,
	}

	diagnostics := analyzer.Diagnostics(doc)
	if hasDiagnosticMessage(diagnostics, `Undeclared identifier "Err"`) {
		t.Fatalf("Err should be treated as a built-in global, got %+v", diagnostics)
	}

	line := `        Err.Raise vbObjectError + 514, "XlflowAssert.AssertEquals",`
	help, err := analyzer.SignatureHelp(doc, Position{Line: 3, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one Err.Raise signature", help)
	}
	if got := help.Signatures[0].Label; got != "VBA.ErrObject.Raise(Number As Long, Optional Source As String, Optional Description As String, Optional HelpFile As String, Optional HelpContext As Long) As void" {
		t.Fatalf("signature label = %q", got)
	}
}

func TestSignatureHelpResolvesRangeFindNamedArgument(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Dim rng As Range
    rng.Find(What:="A", LookAt:=
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	line := `    rng.Find(What:="A", LookAt:=`

	help, err := analyzer.SignatureHelp(doc, Position{Line: 3, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one signature", help)
	}
	if !strings.Contains(help.Signatures[0].Label, "Excel.Range.Find(What As Variant, Optional After As Variant, Optional LookIn As Variant, Optional LookAt As Variant") {
		t.Fatalf("signature label = %q", help.Signatures[0].Label)
	}
	if help.ActiveParameter != 3 {
		t.Fatalf("active parameter = %d, want named argument index 3", help.ActiveParameter)
	}
}

func TestSignatureHelpResolvesExcelNamedArgument(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Application.Workbooks.Open(Filename:=path, ReadOnly:=
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	line := `    Application.Workbooks.Open(Filename:=path, ReadOnly:=`

	help, err := analyzer.SignatureHelp(doc, Position{Line: 2, Character: utf16Len(line)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one signature", help)
	}
	if !strings.Contains(help.Signatures[0].Label, "Excel.Workbooks.Open(Filename As String, Optional UpdateLinks As Variant, Optional ReadOnly As Variant") {
		t.Fatalf("signature label = %q", help.Signatures[0].Label)
	}
	if help.ActiveParameter != 2 {
		t.Fatalf("active parameter = %d, want named argument index 2", help.ActiveParameter)
	}
}

func TestDiagnosticsIncludeArgumentCountAndNamedArgumentWarnings(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim dict As Scripting.Dictionary
    dict.Add "A"
    Range()
    dict.Add Key:="A", Iteem:=1
End Sub
`,
	}

	diagnostics := analyzer.Diagnostics(doc)
	vb045 := diagnosticsByCode(diagnostics, "VB045")
	if len(vb045) < 3 {
		t.Fatalf("expected argument diagnostics, got %+v", diagnostics)
	}
	if !hasDiagnosticMessage(vb045, "expects at least 2 argument") {
		t.Fatalf("missing Dictionary.Add argument count diagnostic: %+v", vb045)
	}
	if !hasDiagnosticMessage(vb045, "Range expects at least 1 argument") {
		t.Fatalf("missing Range argument count diagnostic: %+v", vb045)
	}
	if !hasDiagnosticMessage(vb045, `Unknown named argument: Iteem. Did you mean "Item"?`) {
		t.Fatalf("missing unknown named argument diagnostic: %+v", vb045)
	}
}

func TestArgumentDiagnosticsRespectLocalShadowingAndDeclarationSyntax(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Private Type RECT
    Left As Long
    Right As Long
End Type

Private Function List(ByVal first As String, ByVal second As String) As String
End Function

Private Function chunk(ByVal first As String, ByVal second As String) As Byte
End Function

Private Sub RequiresTwo(ByVal first As String, ByVal second As String)
End Sub

Public Sub Run()
    Dim rect As RECT
    Dim List() As RECT
    Dim match As Object
    Dim chunk() As Byte
    Debug.Print List(0)
    Debug.Print match("Y2")
    RequiresTwo "only-one"
End Sub
`,
	}

	vb045 := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045")
	if len(vb045) != 1 || !hasDiagnosticMessage(vb045, "RequiresTwo expects at least 2 argument") {
		t.Fatalf("local shadowing and declaration syntax produced incorrect VB045 diagnostics: %+v", vb045)
	}
}

func TestArgumentDiagnosticsPreferCurrentClassProcedureOverStandardModule(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "PrintMsgOverrideRepro.cls"),
		ModuleKind: "class",
		Source: `VERSION 1.0 CLASS
Attribute VB_Name = "PrintMsgOverrideRepro"
Option Explicit

Private Sub printMsg(ByVal level As Long, ByVal text As String, ByVal fromProcedure As String, Optional ByVal isHeader As Boolean = False)
End Sub

Public Sub CallIt()
    printMsg 1, "hello", "CallIt"
End Sub
`,
	}
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "printMsg") {
			return nil, nil
		}
		return []Symbol{
			{
				Name: "printMsg", Kind: "sub", Module: "PrintMsgOverrideRepro", ModuleKind: "class", Visibility: "Private", File: doc.Path,
				Parameters: []Parameter{{Name: "level"}, {Name: "text"}, {Name: "fromProcedure"}, {Name: "isHeader", Optional: true}},
			},
			{
				Name: "printMsg", Kind: "sub", Module: "CDPHelpers", ModuleKind: "standard", Visibility: "Public", File: "CDPHelpers.bas",
				Parameters: []Parameter{{Name: "level"}, {Name: "text"}, {Name: "fromProcedure"}, {Name: "logFileExtension"}},
			},
		}, nil
	}

	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(got) != 0 {
		t.Fatalf("same-class procedure was resolved as the standard-module procedure: %+v", got)
	}
}

func TestArgumentDiagnosticsFailClosedForConditionalProjectOverloads(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
#If Win64 Then
Private Function PlatformCall(ByVal point As LongLong) As Long
End Function
#Else
Private Function PlatformCall(ByVal x As Long, ByVal y As Long) As Long
End Function
#End If

Public Sub Run()
    Dim value As Long
    value = PlatformCall(1)
End Sub
`,
	}
	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(got) != 0 {
		t.Fatalf("conditional project overload produced VB045: %+v", got)
	}
}

func TestArgumentDiagnosticsFailClosedForConditionalLocalShadowOfExternalProcedure(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "PrintMsgOverrideRepro.cls"),
		ModuleKind: "class",
		Source: `Option Explicit
#If Win64 Then
Private Sub printMsg(ByVal first As Long, ByVal second As Long, ByVal third As Long, ByVal fourth As Long)
End Sub
#End If

Public Sub CallIt()
    printMsg 1, 2, 3
End Sub
`,
	}
	local := Symbol{
		Name: "printMsg", Kind: "sub", Module: "PrintMsgOverrideRepro", ModuleKind: "class", Visibility: "Private", File: doc.Path,
		Range:      Range{Start: Position{Line: lineIndex(doc.Source, "Private Sub printMsg")}},
		Parameters: []Parameter{{Name: "first"}, {Name: "second"}, {Name: "third"}, {Name: "fourth"}},
	}
	analyzer.DocumentSymbolsFunc = func(Document, DocumentSymbolLoader) ([]Symbol, error) {
		return []Symbol{local}, nil
	}
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "printMsg") {
			return nil, nil
		}
		return []Symbol{
			local,
			{Name: "printMsg", Kind: "sub", Module: "CDPHelpers", ModuleKind: "standard", Visibility: "Public", File: "CDPHelpers.bas", Parameters: []Parameter{{Name: "first"}, {Name: "second"}, {Name: "third"}}},
		}, nil
	}

	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(got) != 0 {
		t.Fatalf("conditional local procedure must not make a signature claim: %+v", got)
	}
}

func TestArgumentDiagnosticsFailClosedForConditionalLocalProcedureWithoutExternalCandidate(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
#If Win64 Then
Private Sub TakeValue(ByVal first As Long, ByVal second As Long, ByVal third As Long, ByVal fourth As Long)
End Sub
#End If

Public Sub Run()
    TakeValue 1, 2, 3
End Sub
`,
	}
	local := Symbol{
		Name: "TakeValue", Kind: "sub", Module: "Main", ModuleKind: "standard", Visibility: "Private", File: doc.Path,
		Range:      Range{Start: Position{Line: lineIndex(doc.Source, "Private Sub TakeValue")}},
		Parameters: []Parameter{{Name: "first"}, {Name: "second"}, {Name: "third"}, {Name: "fourth"}},
	}
	analyzer.DocumentSymbolsFunc = func(Document, DocumentSymbolLoader) ([]Symbol, error) {
		return []Symbol{local}, nil
	}

	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(got) != 0 {
		t.Fatalf("conditional local procedure without an external candidate must not make a signature claim: %+v", got)
	}
}

func TestArgumentDiagnosticsFailClosedForConditionalExternalProcedures(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    printMsg 1, 2, 3
    Helpers.printMsg 1, 2, 3
End Sub
`,
	}
	external := Symbol{
		Name: "printMsg", Kind: "sub", Module: "Helpers", ModuleKind: "standard", Visibility: "Public", File: "Helpers.bas",
		Parameters:          []Parameter{{Name: "first"}, {Name: "second"}, {Name: "third"}, {Name: "fourth"}},
		ConditionalBranches: []procedureir.ConditionalBranch{{Group: "platform", Branch: 0}},
	}
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "printMsg") {
			return nil, nil
		}
		return []Symbol{external}, nil
	}

	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(got) != 0 {
		t.Fatalf("conditional external procedures must not make a qualified or unqualified signature claim: %+v", got)
	}
}

func TestArgumentDiagnosticsFailClosedForConditionalProjectMemberWithBuiltinFallback(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim rng As Range
    rng.SpecialCells()
End Sub
`,
	}
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "SpecialCells") {
			return nil, nil
		}
		return []Symbol{{
			Name: "SpecialCells", Kind: "function", Module: "Range", ModuleKind: "class", Visibility: "Public",
			Parameters:          []Parameter{{Name: "Type"}, {Name: "Value", Optional: true}},
			ConditionalBranches: []procedureir.ConditionalBranch{{Group: "platform", Branch: 0}},
		}}, nil
	}

	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(got) != 0 {
		t.Fatalf("conditional project member must not fall back to a built-in signature: %+v", got)
	}
}

func TestArgumentDiagnosticsPreferLocalReceiverOverProjectModuleQualifier(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "TakeValue") {
			return nil, nil
		}
		return []Symbol{
			{Name: "TakeValue", Kind: "sub", Module: "Helpers", ModuleKind: "standard", Visibility: "Public", Parameters: []Parameter{{Name: "first"}, {Name: "second"}}},
			{Name: "TakeValue", Kind: "sub", Module: "SomeClass", ModuleKind: "class", Visibility: "Public", Parameters: []Parameter{{Name: "value", Type: "String"}}},
		}, nil
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim Helpers As SomeClass
    Helpers.TakeValue "value"
End Sub
`,
	}

	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(got) != 0 {
		t.Fatalf("local receiver must shadow a same-named project module: %+v", got)
	}
}

func TestConditionalCompilationLinesIgnoreTrailingComments(t *testing.T) {
	t.Parallel()
	source := `#If Win64 Then
Private Sub Shadow()
End Sub
#End If ' keep following code unconditional
Public Sub Run()
End Sub
`
	lines := conditionalCompilationLines(source)
	if lines[lineIndex(source, "Public Sub Run")] {
		t.Fatalf("procedure after commented #End If was marked conditional: %#v", lines)
	}
}

func TestConditionalCompilationLinesAcceptWhitespaceSeparatedDirectives(t *testing.T) {
	t.Parallel()
	source := "#If\tWin64\tThen\n#If VBA7 Then\nPrivate Sub Inner()\nEnd Sub\n#EndIf\n#ElseIf\tMac\tThen\nPrivate Sub Alternate()\nEnd Sub\n#End\tIf\nPublic Sub Run()\nEnd Sub\n"
	lines := conditionalCompilationLines(source)
	for _, declaration := range []string{"Private Sub Inner()", "Private Sub Alternate()"} {
		if !lines[lineIndex(source, declaration)] {
			t.Fatalf("%s was not marked conditional: %#v", declaration, lines)
		}
	}
	if lines[lineIndex(source, "Public Sub Run()")] {
		t.Fatalf("procedure after whitespace-separated directives was marked conditional: %#v", lines)
	}
}

func TestResolveDocumentExpressionTypeLocalShadowsBuiltinGlobal(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Sub Run()
    Dim lines As String
    Debug.Print lines
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source, ModuleKind: "standard"}
	offset := strings.Index(source, "Debug.Print lines") + len("Debug.Print ")
	if got, ok := analyzer.resolveDocumentExpressionTypeAt(doc, "lines", offset); !ok || !strings.EqualFold(got, "String") {
		t.Fatalf("local lines type = %q, %v; want String, true", got, ok)
	}
}

func TestResolveDocumentExpressionTypeAtPrefersLocalCollectionOverCellsGlobal(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: "Main.bas",
		Source: `Option Explicit
Public Sub Run()
    Dim cells As Collection
    Dim columns As Collection
    Debug.Print cells.Item(1)
    Debug.Print columns.Item(1)
End Sub
`,
	}
	for _, expression := range []string{"cells", "columns"} {
		if got, ok := analyzer.ResolveDocumentExpressionTypeAt(doc, expression, 4); !ok || !strings.EqualFold(got, "Collection") {
			t.Fatalf("local %s type = %q, %v; want Collection, true", expression, got, ok)
		}
	}
	globalDoc := Document{
		Path: "Global.bas",
		Source: `Option Explicit
Public Sub Run()
    Debug.Print Cells(1, 1).Value2
End Sub
`,
	}
	if got, ok := analyzer.ResolveDocumentExpressionTypeAt(globalDoc, "Cells(1, 1)", 2); !ok || !strings.EqualFold(got, "Excel.Range") {
		t.Fatalf("built-in Cells type = %q, %v; want Excel.Range, true", got, ok)
	}
}

func TestArgumentDiagnosticsResolveProjectClassMembersByReceiverType(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "Add") {
			return nil, nil
		}
		return []Symbol{{
			Name:       "Add",
			Kind:       "function",
			Module:     "ROneCOne",
			ModuleKind: "class",
			Visibility: "Public",
			Parameters: []Parameter{
				{Name: "operand", Optional: true},
				{Name: "value", Optional: true},
			},
		}}, nil
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim lines As ROneCOne
    lines.Add vbNullString
End Sub
`,
	}
	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(got) != 0 {
		t.Fatalf("project class member with optional arguments produced VB045: %+v", got)
	}
}

func TestArgumentDiagnosticsPreferProjectClassOverBuiltinAlias(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		var parameters []Parameter
		switch strings.ToLower(query.Text) {
		case "add":
			parameters = []Parameter{{Name: "Key"}, {Name: "Item"}, {Name: "IgnoreErrors", Optional: true}}
		case "exists", "remove":
			parameters = []Parameter{{Name: "Key"}, {Name: "IgnoreErrors", Optional: true}}
		default:
			return nil, nil
		}
		return []Symbol{{
			Name: query.Text, Kind: "function", Module: "Dictionary", ModuleKind: "class", Visibility: "Public", Parameters: parameters,
		}}, nil
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim custom As New Dictionary
    custom.Add "key", 1, IgnoreErrors:=True
    custom.Exists "key", IgnoreErrors:=True
    custom.Remove "key", IgnoreErrors:=True
    Dim builtin As Scripting.Dictionary
    builtin.Add "key", 1, IgnoreErrors:=True
End Sub
`,
	}
	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045")
	if len(diagnostics) != 1 || !strings.Contains(diagnostics[0].Message, "expects at most 2 argument") {
		t.Fatalf("project Dictionary and qualified Scripting.Dictionary resolution = %+v, want only the qualified built-in error", diagnostics)
	}
}

func TestArgumentDiagnosticsTreatIndexedDefaultMemberAsItsResult(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim dict As Scripting.Dictionary
    dict("items").Add 1
End Sub
`,
	}
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(diagnostics) != 0 {
		t.Fatalf("indexed Dictionary.Item result was validated as the container: %+v", diagnostics)
	}
	if got, ok := analyzer.resolveDocumentExpressionTypeAt(doc, `dict("items")`, strings.Index(doc.Source, `dict("items")`)); !ok || !strings.EqualFold(got, "Variant") {
		t.Fatalf("indexed Dictionary.Item type = %q, %v; want Variant, true", got, ok)
	}
}

func TestProjectMemberSignatureCompletenessRejectsTruncatedSymbol(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	path := filepath.Join(t.TempDir(), "Widget.cls")
	if analyzer.projectMemberSignatureComplete(Symbol{
		Name:       "Execute",
		File:       path,
		Detail:     "Public Sub Execute(ByVal first As String, ByVal second As String, ByVal third As String)",
		Parameters: []Parameter{{Name: "first"}},
	}) {
		t.Fatal("truncated project member symbol was accepted")
	}
	if !analyzer.projectMemberSignatureComplete(Symbol{
		Name:       "Execute",
		File:       filepath.Join(t.TempDir(), "unsaved.cls"),
		Detail:     "Public Sub Execute(ByVal first As String)",
		Parameters: []Parameter{{Name: "first"}},
	}) {
		t.Fatal("complete parsed project member symbol should not require a filesystem read")
	}
	if declarationContainsCallableName("Public Sub ExecuteAll(ByVal first As String)", "Execute") {
		t.Fatal("Execute must not match the bounded ExecuteAll declaration")
	}
}

func TestDeclarationContainsCallableNameAcceptsPropertyWhitespace(t *testing.T) {
	tests := []string{
		"Public Property  Get Value()",
		"Public Property\tGet Value()",
		"Public Property  Let Value(ByVal value As String)",
		"Public Property\tLet Value(ByVal value As String)",
		"Public Property  Set Value(ByVal value As Object)",
		"Public Property\tSet Value(ByVal value As Object)",
	}
	for _, declaration := range tests {
		if !declarationContainsCallableName(declaration, "Value") {
			t.Errorf("declarationContainsCallableName(%q, Value) = false", declaration)
		}
	}
}

func TestDiagnosticsDoNotApplyInlineSuppressionToCompileEquivalentRules(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	dir := t.TempDir()
	doc := Document{
		Path: filepath.Join(dir, "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim dict As Scripting.Dictionary
	    ' xlflow:disable-next-line VB045
	    dict.Add "A"
End Sub
`,
	}
	analyzer.RootDir = dir
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(diagnostics) != 1 {
		t.Fatalf("VB045 must not be suppressed by an inline directive: %+v", diagnostics)
	}
}

func TestDiagnosticsIncludeDeclarationCompileEquivalentFindings(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Attribute VB_Name = "Main"
Option Explicit
Sub Test()
    Dim value As Long
    Dim VALUE As String
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB046")
	if len(diagnostics) != 1 {
		t.Fatalf("expected one duplicate declaration diagnostic, got %+v", diagnostics)
	}
	if diagnostics[0].Severity != "error" || diagnostics[0].Range.Start.Line != 4 || diagnostics[0].Range.Start.Character != 8 {
		t.Fatalf("unexpected declaration diagnostic projection: %+v", diagnostics[0])
	}
}

func TestDiagnosticsIncludeInvalidDeclarationPlacementFindings(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Attribute VB_Name = "Main"
Sub Run()
End Sub
Option Explicit
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB047")
	if len(diagnostics) != 1 {
		t.Fatalf("expected one invalid declaration placement diagnostic, got %+v", diagnostics)
	}
	if diagnostics[0].Severity != "error" || diagnostics[0].Range.Start.Line != 3 || diagnostics[0].Range.Start.Character != 0 {
		t.Fatalf("unexpected declaration placement diagnostic projection: %+v", diagnostics[0])
	}
}

func TestArgumentDiagnosticsAllowParamArray(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	if err := analyzer.DB.MergeJSON([]byte(`{
  "types": [{
    "name": "Test.ParamArrayHost",
    "library": "Test",
    "kind": "interface",
    "methods": [{
      "name": "Log",
      "parameters": [
        { "name": "Level", "type": "String" },
        { "name": "Parts", "type": "Variant", "optional": true, "param_array": true }
      ]
    }]
  }],
  "global_values": { "Logger": "Test.ParamArrayHost" }
}`)); err != nil {
		t.Fatal(err)
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Logger.Log "info", "a", "b", "c"
    Logger.Log "info"
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(diagnostics) != 0 {
		t.Fatalf("ParamArray call should not produce argument diagnostics: %+v", diagnostics)
	}

	help, err := analyzer.SignatureHelp(doc, Position{Line: 2, Character: utf16Len(`    Logger.Log "info", `)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "ParamArray Parts As Variant") {
		t.Fatalf("ParamArray signature missing: %+v", help)
	}
}

func TestArgumentDiagnosticsAllowBuiltinArrayParamArray(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim values As Variant
    values = Array()
    values = Array(1)
    values = Array(1, 2, 3, 4)
    values = Array("a", 10, True, Empty)
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB030"); len(diagnostics) != 0 {
		t.Fatalf("built-in Array ParamArray calls should not produce argument diagnostics: %+v", diagnostics)
	}
}

func TestArgumentDiagnosticsReportProjectArrayObjectMismatch(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	if err := analyzer.DB.MergeJSON([]byte(`{
  "types": [{
    "name": "Test.ExternalHost",
    "library": "Test",
    "kind": "interface",
    "methods": [{ "name": "Process", "parameters": [{ "name": "target", "type": "Object" }] }]
  }],
  "global_values": { "ExternalHost": "Test.ExternalHost" }
}`)); err != nil {
		t.Fatal(err)
	}
	source := `Option Explicit
Public Sub TakeByValue(ByVal target As Object)
End Sub

Public Sub TakeByReference(ByRef target As Object)
End Sub

Public Sub TakeNamed(ByVal namedTarget As Object)
End Sub

Public Sub TakeArray(ByVal target() As Variant)
End Sub

Public Sub Test()
    Dim values() As Variant
    Dim widgets() As Widget
    Dim scalar As Variant
    TakeByValue values
    TakeByReference widgets
    TakeNamed namedTarget:=values
    TakeByValue scalar
    TakeArray values
    ExternalHost.Process values
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB030")
	if len(diagnostics) != 3 {
		t.Fatalf("VB030 diagnostics = %+v, want three project array/Object mismatches", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, "Argument `values` has type Variant(), but parameter `target` expects Object.") {
		t.Fatalf("missing ByVal array/Object mismatch: %+v", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, "Argument `widgets` has type Widget(), but parameter `target` expects Object.") {
		t.Fatalf("missing ByRef array/Object mismatch: %+v", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, "Argument `values` has type Variant(), but parameter `namedTarget` expects Object.") {
		t.Fatalf("missing named array/Object mismatch: %+v", diagnostics)
	}
	for _, diagnostic := range diagnostics {
		if diagnostic.Range.Start.Line != lineIndex(source, "    TakeByValue values") && diagnostic.Range.Start.Line != lineIndex(source, "    TakeByReference widgets") && diagnostic.Range.Start.Line != lineIndex(source, "    TakeNamed namedTarget:=values") {
			t.Fatalf("array/Object diagnostic range = %+v, want call range", diagnostic.Range)
		}
	}
}

func TestByRefArgumentDiagnosticsUseResolvedProjectSignatures(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Sub TakeLong(ByRef value As Long)
End Sub

Public Sub TakeString(ByRef value As String)
End Sub

Public Sub TakeValues(ByRef values() As Long)
End Sub

Public Sub TakeLongPtr(ByRef value As LongPtr)
End Sub

Public Sub TakeLongLong(ByRef value As LongLong)
End Sub

Public Sub TakeAny(ByRef value As Any)
End Sub

Public Sub TakeByValue(ByVal value As Long)
End Sub

Public Sub TakeRest(ByRef first As Long, ParamArray rest())
End Sub

Public Sub Run()
    Dim number As Long
    Dim pointer As LongPtr
    Dim text As String
    Dim values() As Long
    TakeLong text
    TakeLong value:=text
    TakeString "literal"
    TakeLong (number)
    TakeLong number + 1
    TakeLong Application.Caption
    TakeValues values(0)
    TakeLong pointer
    TakeLongPtr number
    TakeLongLong number
    TakeValues number
    TakeAny text
    TakeByValue "allowed"
    TakeRest number, "allowed"
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	diagnostics := analyzer.ByRefArgumentDiagnostics(doc)
	if len(diagnostics) != 11 {
		t.Fatalf("VBA206 diagnostics = %+v, want eleven", diagnostics)
	}
	for _, diagnostic := range diagnostics {
		wantCode, wantSeverity := "VBA206", "warning"
		if strings.Contains(diagnostic.Message, "has type") {
			wantCode, wantSeverity = "VBA228", "error"
		}
		if diagnostic.Code != wantCode || diagnostic.Severity != wantSeverity || diagnostic.Confidence != "high" {
			t.Fatalf("unexpected ByRef diagnostic: %+v", diagnostic)
		}
	}
	for _, want := range []string{
		"has type String, but ByRef parameter `value` requires Long",
		"is a literal",
		"is parenthesized. VBA evaluates it into a temporary value",
		"is an expression rather than a writable variable",
		"is a property or member expression",
		"is an array element or indexed expression",
		"requires LongPtr",
		"requires LongLong",
		"requires Long()",
	} {
		if !hasDiagnosticMessage(diagnostics, want) {
			t.Fatalf("missing %q in %+v", want, diagnostics)
		}
	}
}

func TestByRefArgumentDiagnosticsIgnoreExplicitByValDLLArguments(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Private Declare PtrSafe Function send Lib "wsock32.dll" (ByVal socket As Long, buffer As String, ByVal bufferLength As Long, ByVal flags As Long) As Long

Public Function SendString(ByVal message As String) As Long
    SendString = send(0, ByVal message, Len(message), 0)
End Function
`
	source = strings.Replace(source, "ByVal message, Len", "ByVal\tmessage, Len", 1)
	doc := Document{Path: filepath.Join(t.TempDir(), "TcpClient.cls"), Source: source}
	diagnostics := analyzer.ByRefArgumentDiagnostics(doc)
	if len(diagnostics) != 0 {
		t.Fatalf("explicit DLL ByVal argument must not produce VBA206: %+v", diagnostics)
	}
}

func TestByRefArgumentDiagnosticsAvoidUncertainTypesAndExternalCalls(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Sub TakeLong(ByRef value As Long)
End Sub

Public Sub Run()
    Dim unknown
    Dim dynamicValue As Object
    Dim flexible As Variant
    TakeLong unknown
    TakeLong dynamicValue
    TakeLong flexible
    Debug.Print dynamicValue
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	if diagnostics := analyzer.ByRefArgumentDiagnostics(doc); len(diagnostics) != 0 {
		t.Fatalf("uncertain or external calls must not make certain ByRef claims: %+v", diagnostics)
	}
}

func TestByRefArgumentDiagnosticsPreferCurrentModuleProcedure(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "TakeValue") {
			return nil, nil
		}
		return []Symbol{
			{Name: "TakeValue", Kind: "sub", Module: "Main", Parameters: []Parameter{{Name: "value", Type: "Long", Passing: "ByRef"}}},
			{Name: "TakeValue", Kind: "sub", Module: "Other", Parameters: []Parameter{{Name: "value", Type: "String", Passing: "ByRef"}}},
		}, nil
	}
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: `Option Explicit
Public Sub Run()
    Dim text As String
    TakeValue text
End Sub
`}
	diagnostics := analyzer.ByRefArgumentDiagnostics(doc)
	if len(diagnostics) != 1 || !strings.Contains(diagnostics[0].Message, "requires Long") {
		t.Fatalf("current-module ByRef diagnostic = %+v", diagnostics)
	}
}

func TestByRefArgumentDiagnosticsIgnoreUnqualifiedUnrelatedClassMembers(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "Split") {
			return nil, nil
		}
		return []Symbol{{
			Name:       "Split",
			Kind:       "function",
			Module:     "STD_Types_String",
			ModuleKind: "class",
			Visibility: "Public",
			Parameters: []Parameter{
				{Name: "Expression", Type: "String", Passing: "ByRef"},
				{Name: "Delimiter", Type: "String", Passing: "ByRef"},
			},
		}}, nil
	}

	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source: `Option Explicit
Public Sub Run()
    Dim parts As Variant
    parts = Split("a,b", ",")
End Sub
`,
	}
	if diagnostics := analyzer.ByRefArgumentDiagnostics(doc); len(diagnostics) != 0 {
		t.Fatalf("an unrelated class member must not shadow the built-in Split for VBA206: %+v", diagnostics)
	}
}

func TestByRefArgumentDiagnosticsFailClosedForConditionalLocalShadowOfExternalProcedure(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
#If Win64 Then
Private Sub TakeValue(ByRef value As Long)
End Sub
#End If

Public Sub Run()
    Dim text As String
    TakeValue text
End Sub
`,
	}
	local := Symbol{
		Name: "TakeValue", Kind: "sub", Module: "Main", ModuleKind: "standard", Visibility: "Private", File: doc.Path,
		Range:      Range{Start: Position{Line: lineIndex(doc.Source, "Private Sub TakeValue")}},
		Parameters: []Parameter{{Name: "value", Type: "Long", Passing: "ByRef"}},
	}
	analyzer.DocumentSymbolsFunc = func(Document, DocumentSymbolLoader) ([]Symbol, error) {
		return []Symbol{local}, nil
	}
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "TakeValue") {
			return nil, nil
		}
		return []Symbol{
			local,
			{Name: "TakeValue", Kind: "sub", Module: "Helpers", ModuleKind: "standard", Visibility: "Public", File: "Helpers.bas", Parameters: []Parameter{{Name: "value", Type: "String", Passing: "ByRef"}}},
		}, nil
	}

	if got := analyzer.ByRefArgumentDiagnostics(doc); len(got) != 0 {
		t.Fatalf("conditional local procedure must not make a ByRef claim: %+v", got)
	}
}

func TestByRefArgumentDiagnosticsFailClosedForConditionalLocalProcedureWithoutExternalCandidate(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
#If Win64 Then
Private Sub TakeValue(ByRef value As Long)
End Sub
#End If

Public Sub Run()
    Dim text As String
    TakeValue text
End Sub
`,
	}
	local := Symbol{
		Name: "TakeValue", Kind: "sub", Module: "Main", ModuleKind: "standard", Visibility: "Private", File: doc.Path,
		Range:      Range{Start: Position{Line: lineIndex(doc.Source, "Private Sub TakeValue")}},
		Parameters: []Parameter{{Name: "value", Type: "Long", Passing: "ByRef"}},
	}
	analyzer.DocumentSymbolsFunc = func(Document, DocumentSymbolLoader) ([]Symbol, error) {
		return []Symbol{local}, nil
	}

	if got := analyzer.ByRefArgumentDiagnostics(doc); len(got) != 0 {
		t.Fatalf("conditional local procedure without an external candidate must not make a ByRef claim: %+v", got)
	}
}

func TestByRefArgumentDiagnosticsFailClosedForConditionalExternalProcedures(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim text As String
    TakeValue text
    Helpers.TakeValue text
End Sub
`,
	}
	external := Symbol{
		Name: "TakeValue", Kind: "sub", Module: "Helpers", ModuleKind: "standard", Visibility: "Public", File: "Helpers.bas",
		Parameters:          []Parameter{{Name: "value", Type: "Long", Passing: "ByRef"}},
		ConditionalBranches: []procedureir.ConditionalBranch{{Group: "platform", Branch: 0}},
	}
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "TakeValue") {
			return nil, nil
		}
		return []Symbol{external}, nil
	}

	if got := analyzer.ByRefArgumentDiagnostics(doc); len(got) != 0 {
		t.Fatalf("conditional external procedures must not make a qualified or unqualified ByRef claim: %+v", got)
	}
}

func TestByRefArgumentDiagnosticsPreferLocalReceiverOverProjectModuleQualifier(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "TakeValue") {
			return nil, nil
		}
		return []Symbol{
			{Name: "TakeValue", Kind: "sub", Module: "Helpers", ModuleKind: "standard", Visibility: "Public", Parameters: []Parameter{{Name: "value", Type: "Long", Passing: "ByRef"}}},
			{Name: "TakeValue", Kind: "sub", Module: "SomeClass", ModuleKind: "class", Visibility: "Public", Parameters: []Parameter{{Name: "value", Type: "String", Passing: "ByRef"}}},
		}, nil
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim Helpers As SomeClass
    Dim text As String
    Helpers.TakeValue text
End Sub
`,
	}

	if got := analyzer.ByRefArgumentDiagnostics(doc); len(got) != 0 {
		t.Fatalf("local receiver must shadow a same-named project module for ByRef resolution: %+v", got)
	}
}

func TestByRefArgumentDiagnosticsClassifyDecimalLiteralsAndExpressions(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Sub TakeDouble(ByRef value As Double)
End Sub

Public Sub TakeLong(ByRef value As Long)
End Sub

Public Sub Run()
    Dim number As Long
    TakeDouble 1.5
    TakeLong number + 1.5
End Sub
`
	diagnostics := analyzer.ByRefArgumentDiagnostics(Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source})
	if len(diagnostics) != 2 {
		t.Fatalf("decimal ByRef diagnostics = %+v, want two", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, "Argument `1.5` for ByRef parameter `value` is a literal") || hasDiagnosticMessage(diagnostics, "Argument `1.5` has type Long") {
		t.Fatalf("decimal literal type was misclassified: %+v", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, "Argument `number + 1.5` for ByRef parameter `value` is an expression rather than a writable variable") {
		t.Fatalf("decimal expression was misclassified as member access: %+v", diagnostics)
	}
}

func TestByRefArgumentDiagnosticsTreatLiteralsAsTemporaryValues(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Sub TakeInteger(ByRef value As Integer)
End Sub
Public Sub TakeByte(ByRef value As Byte)
End Sub
Public Sub TakeString(ByRef value As String)
End Sub
Public Sub TakeLong(ByRef value As Long)
End Sub
Public Sub Run()
    TakeInteger -1
    TakeByte 255
    TakeString 0
    TakeLong "abc"
    Dim text As String
    TakeLong text
End Sub
`
	diagnostics := analyzer.ByRefArgumentDiagnostics(Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source})
	var warnings, errors int
	for _, diagnostic := range diagnostics {
		switch diagnostic.Code {
		case "VBA206":
			warnings++
		case "VBA228":
			errors++
		}
	}
	if warnings != 4 || errors != 1 {
		t.Fatalf("literal and variable ByRef diagnostics = %+v, want four VBA206 warnings and one VBA228 error", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, "Argument `text` has type String, but ByRef parameter `value` requires Long") {
		t.Fatalf("bare incompatible variable must remain VBA228: %+v", diagnostics)
	}
}

func TestByRefArgumentDiagnosticsPreserveArrayFunctionReturnsAndLocalShadows(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "HashBytes") {
			return nil, nil
		}
		return []Symbol{{
			Name:       "HashBytes",
			Kind:       "function",
			Module:     "Other",
			Visibility: "Public",
			Parameters: []Parameter{{Name: "Block", Type: "Byte", IsArray: true, Passing: "ByRef"}},
		}}, nil
	}
	source := `Attribute VB_Name = "ShellWait"
Option Explicit
Private Sub TakeBytes(ByRef values() As Byte)
End Sub
Public Function ReadBytes() As Byte()
    ReDim ReadBytes(0)
    TakeBytes ReadBytes
End Function
Public Sub Run()
    Dim HashBytes() As Byte
    ReDim HashBytes(0)
    Debug.Print HashBytes(0)
End Sub
Public Function ShellWait(ByRef value As Long) As Long
    ShellWait = ShellWait(value)
End Function
`
	diagnostics := analyzer.ByRefArgumentDiagnostics(Document{Path: filepath.Join(t.TempDir(), "ShellWait.bas"), Source: source})
	if len(diagnostics) != 0 {
		t.Fatalf("array return and local array index must not be treated as incompatible calls: %+v", diagnostics)
	}
}

func TestByRefArgumentDiagnosticsIgnoreFunctionReturnArrayAssignments(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Function Split(Expression As String) As String()
    ReDim Preserve Split(0 To 0)
    Split(0) = Expression
End Function
`

	if diagnostics := analyzer.ByRefArgumentDiagnostics(Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}); len(diagnostics) != 0 {
		t.Fatalf("function return array assignments must not be treated as ByRef calls: %+v", diagnostics)
	}
}

func TestByRefArgumentDiagnosticsCompareQualifiedTypesInDeclaringModule(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "Connect") {
			return nil, nil
		}
		return []Symbol{{
			Name:       "Connect",
			Kind:       "sub",
			Module:     "wsock32",
			Visibility: "Public",
			Parameters: []Parameter{{Name: "address", Type: "sockaddr_in", Passing: "ByRef"}},
		}}, nil
	}
	source := `Option Explicit
Public Sub Run()
    Dim matching As wsock32.sockaddr_in
    Dim different As other.sockaddr_in
    wsock32.Connect matching
    wsock32.Connect different
End Sub
`
	diagnostics := analyzer.ByRefArgumentDiagnostics(Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source})
	if len(diagnostics) != 1 || diagnostics[0].Code != "VBA228" || !strings.Contains(diagnostics[0].Message, "other.sockaddr_in") {
		t.Fatalf("qualified ByRef type diagnostics = %+v, want only the different-module type mismatch", diagnostics)
	}
}

func TestByRefArgumentDiagnosticsCheckPtrSafePointerWidths(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare PtrSafe Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As Long, ByVal lpszClass As String, ByVal lpszWindow As String) As LongPtr
Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongPtrA" (ByVal hWnd As Long, ByVal nIndex As Long) As LongPtr
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Api.bas"), Source: source}
	diagnostics := analyzer.ByRefArgumentDiagnostics(doc)
	if len(diagnostics) != 3 {
		t.Fatalf("PtrSafe VBA206 diagnostics = %+v, want three", diagnostics)
	}
	for _, want := range []string{"FindWindow` returns a pointer-sized value", "FindWindowEx` parameter `hWndChildAfter`", "GetWindowLongPtr` parameter `hWnd`"} {
		if !hasDiagnosticMessage(diagnostics, want) {
			t.Fatalf("missing %q in %+v", want, diagnostics)
		}
	}
}

func TestByRefArgumentDiagnosticsPtrSafeWhitespaceAndFallbackConfidence(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Private Declare  PtrSafe Function CustomHandle Lib "custom" (ByVal handle As Long) As LongPtr
`
	diagnostics := analyzer.ByRefArgumentDiagnostics(Document{Path: filepath.Join(t.TempDir(), "Api.bas"), Source: source})
	if len(diagnostics) != 1 || diagnostics[0].Confidence != "medium" || !strings.Contains(diagnostics[0].Message, "parameter `handle`") {
		t.Fatalf("PtrSafe fallback diagnostic = %+v", diagnostics)
	}
}

func TestArgumentDiagnosticsReportArrayObjectMismatchForArrayParametersAndImplicitVariantArrays(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Sub TakeObject(ByVal target As Object)
End Sub

Public Sub Forward(values() As Variant)
    TakeObject values
End Sub

Public Sub Test()
    Dim implicitValues()
    TakeObject implicitValues
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB030")
	if len(diagnostics) != 2 {
		t.Fatalf("VB030 diagnostics = %+v, want two array/Object mismatches", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, "Argument `values` has type Variant(), but parameter `target` expects Object.") {
		t.Fatalf("missing array parameter/Object mismatch: %+v", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, "Argument `implicitValues` has type Variant(), but parameter `target` expects Object.") {
		t.Fatalf("missing implicit Variant array/Object mismatch: %+v", diagnostics)
	}
}

func TestArgumentDiagnosticsAcceptLineContinuedParenlessCalls(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub PopulateAttendanceMetricsForMainRows(ByVal mainSheet As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal jworkSheet As Worksheet, ByVal jworkLayout As Object, ByVal annualPlanSheet As Worksheet, ByVal annualPlanLayout As Object, ByVal annualActualSheet As Worksheet, ByVal annualActualLayout As Object)
End Sub

Public Sub Test()
    PopulateAttendanceMetricsForMainRows _
        mainSheet, _
        12, _
        11 + mainRowCount, _
        jworkWorkbook.Worksheets(1), _
        jworkLayout, _
        annualPlanWorkbook.Worksheets(1), _
        annualPlanLayout, _
        annualActualWorkbook.Worksheets(1), _
        annualActualLayout
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB030"); len(diagnostics) != 0 {
		t.Fatalf("line-continued parenless call should not produce argument diagnostics: %+v", diagnostics)
	}
}

func TestArgumentDiagnosticsMapNestedContinuedCallToPhysicalLine(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub NeedsTwo(ByVal first As Variant, ByVal second As Variant)
End Sub

Public Sub Test()
    Wrapper _
        NeedsTwo(1), _
        2
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045")
	if len(diagnostics) != 1 || !strings.Contains(diagnostics[0].Message, "NeedsTwo expects at least 2 argument(s), got 1") {
		t.Fatalf("nested continued call should report its argument mismatch: %+v", diagnostics)
	}
	if diagnostics[0].Range.Start.Line != 6 {
		t.Fatalf("nested continued call diagnostic line = %d, want 6", diagnostics[0].Range.Start.Line)
	}
}

func TestDiagnosticsIncludeUnknownMemberOnKnownConcreteType(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	if err := analyzer.DB.MergeJSON([]byte(`{
  "types": [
    {
      "name": "Test.Worksheet",
      "library": "Test",
      "kind": "interface",
      "confidence": "generated",
      "source": "typelib",
      "properties": [{ "name": "Range", "return_type": "Test.Range" }]
    },
    {
      "name": "Test.Range",
      "library": "Test",
      "kind": "interface",
      "confidence": "generated",
      "source": "typelib",
      "properties": [{ "name": "Value", "return_type": "Variant" }]
    },
    {
      "name": "Test.Application",
      "library": "Test",
      "kind": "interface",
      "confidence": "generated",
      "source": "typelib",
      "properties": [{ "name": "Workbooks", "return_type": "Test.Workbooks" }]
    },
    {
      "name": "Test.Workbooks",
      "library": "Test",
      "kind": "interface",
      "confidence": "generated",
      "source": "typelib",
      "methods": [{ "name": "Open", "return_type": "Test.Workbook", "parameters": [{ "name": "Filename", "type": "String" }] }]
    },
    {
      "name": "Test.Workbook",
      "library": "Test",
      "kind": "interface",
      "confidence": "generated",
      "source": "typelib"
    }
  ],
  "global_values": { "TestApplication": "Test.Application" }
}`)); err != nil {
		t.Fatal(err)
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim ws As Test.Worksheet
    ws.Ragne("A1").Value = 1
    TestApplication.Workbooks.Opne Filename:="C:\temp\a.xlsx"
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB033")
	if len(diagnostics) != 2 {
		t.Fatalf("unknown member diagnostics = %+v, want 2", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, `Unknown member "Ragne" on Test.Worksheet. Did you mean "Range"?`) {
		t.Fatalf("missing Worksheet.Ragne diagnostic: %+v", diagnostics)
	}
	if !hasDiagnosticMessage(diagnostics, `Unknown member "Opne" on Test.Workbooks. Did you mean "Open"?`) {
		t.Fatalf("missing Workbooks.Opne diagnostic: %+v", diagnostics)
	}
	for _, diag := range diagnostics {
		if diag.Rule != "vba/type/unknown-member" || diag.Confidence != "high" {
			t.Fatalf("unexpected diagnostic metadata: %+v", diag)
		}
	}
}

func TestUnknownMemberDiagnosticsSkipIncompleteDBTypesAndStrings(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim ws As Excel.Worksheet
    Debug.Print ws.Name
    Debug.Print "ws.Ragne"
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB033"); len(diagnostics) != 0 {
		t.Fatalf("curated DB gaps and string literals should not produce unknown member diagnostics: %+v", diagnostics)
	}
}

func TestUnknownMemberDiagnosticsUseGeneratedExcelWorksheetType(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	if err := analyzer.DB.MergeJSON([]byte(`{
  "types": [{
    "name": "Excel.Worksheet",
    "library": "Excel",
    "kind": "interface",
    "confidence": "generated",
    "source": "typelib",
    "properties": [{ "name": "Range", "return_type": "Excel.Range" }]
  }]
}`)); err != nil {
		t.Fatal(err)
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim ws As Excel.Worksheet
    ws.LastRow
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB033")
	if len(diagnostics) != 1 || !hasDiagnosticMessage(diagnostics, `Unknown member "LastRow" on Excel.Worksheet.`) {
		t.Fatalf("generated Excel.Worksheet unknown-member diagnostic = %+v", diagnostics)
	}
}

func TestUnknownMemberDiagnosticsSkipLowConfidenceReceivers(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim x As Object
    x.SomeMember
    Dim v As Variant
    v.OtherMember
    ThisWorkbook.Sheets(1).MaybeWorksheetMember
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB033"); len(diagnostics) != 0 {
		t.Fatalf("low-confidence receivers should not produce unknown member diagnostics: %+v", diagnostics)
	}
}

func TestDiagnosticsIncludePropertyAccessMisuse(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	if err := analyzer.DB.MergeJSON([]byte(`{
  "types": [{
    "name": "Test.SecretBox",
    "library": "Test",
    "kind": "interface",
    "properties": [
      { "name": "Count", "return_type": "Long", "read_only": true },
      { "name": "Secret", "return_type": "String", "write_only": true }
    ]
  }],
  "global_values": { "Box": "Test.SecretBox" }
}`)); err != nil {
		t.Fatal(err)
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Box.Count = 1
    Debug.Print Box.Secret
    Box.Secret = "ok"
End Sub
`,
	}

	readOnly := diagnosticsByCode(analyzer.Diagnostics(doc), "VB034")
	if len(readOnly) != 1 || !hasDiagnosticMessage(readOnly, `Property "Count" on Test.SecretBox is read-only.`) {
		t.Fatalf("read-only diagnostic missing: %+v", readOnly)
	}
	writeOnly := diagnosticsByCode(analyzer.Diagnostics(doc), "VB035")
	if len(writeOnly) != 1 || !hasDiagnosticMessage(writeOnly, `Property "Secret" on Test.SecretBox is write-only.`) {
		t.Fatalf("write-only diagnostic missing: %+v", writeOnly)
	}
}

func TestDiagnosticsIncludeSetAssignmentMisuse(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim ws As Excel.Worksheet
    ws = Application.Worksheets(1)
    Dim n As Long
    Set n = 1
End Sub
`,
	}

	setRequired := diagnosticsByCode(analyzer.Diagnostics(doc), "VB036")
	if len(setRequired) != 1 || !hasDiagnosticMessage(setRequired, "Object assignment requires 'Set'.") {
		t.Fatalf("set-required diagnostic missing: %+v", setRequired)
	}
	setNotAllowed := diagnosticsByCode(analyzer.Diagnostics(doc), "VB037")
	if len(setNotAllowed) != 1 || !hasDiagnosticMessage(setNotAllowed, `'Set' cannot be used with value type "Long".`) {
		t.Fatalf("set-not-allowed diagnostic missing: %+v", setNotAllowed)
	}
}

func TestSetAssignmentDiagnosticsSkipAmbiguousTypes(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim x As Object
    x = GetSomething()
    Dim v As Variant
    Set v = GetSomething()
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB036"); len(diagnostics) != 0 {
		t.Fatalf("Object fallback should not produce set-required diagnostics: %+v", diagnostics)
	}
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB037"); len(diagnostics) != 0 {
		t.Fatalf("Variant should not produce set-not-allowed diagnostics: %+v", diagnostics)
	}
}

func TestDiagnosticsIncludeIncompatibleObjectAssignment(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	if err := analyzer.DB.MergeJSON([]byte(`{
  "types": [
    { "name": "Test.Control", "library": "Test", "kind": "interface" },
    { "name": "Test.TextBox", "library": "Test", "kind": "interface", "assignable_to": ["Test.Control"] },
    { "name": "Test.Worksheet", "library": "Test", "kind": "interface" },
    { "name": "Test.Factory", "library": "Test", "kind": "interface", "methods": [
      { "name": "TextBox", "return_type": "Test.TextBox" }
    ] }
  ],
  "global_values": { "Factory": "Test.Factory" }
}`)); err != nil {
		t.Fatal(err)
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim control As Test.Control
    Set control = Factory.TextBox()
    Dim ws As Test.Worksheet
    Set ws = Factory.TextBox()
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB038")
	if len(diagnostics) != 1 || !hasDiagnosticMessage(diagnostics, "Cannot assign Test.TextBox to Test.Worksheet.") {
		t.Fatalf("incompatible assignment diagnostic missing: %+v", diagnostics)
	}
}

func TestDiagnosticsIncludeNoReturnValueMisuse(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	// Use an explicit void fixture. Range.ClearContents and Copy return Variant.
	if err := analyzer.DB.MergeJSON([]byte(`{"types":[{"name":"Vendor.Widget","library":"Vendor","kind":"class","methods":[{"name":"Reset"}]}]}`)); err != nil {
		t.Fatal(err)
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim rng As Excel.Range
    Dim widget As Vendor.Widget
    Dim result As Variant
    result = rng.ClearContents
    rng.ClearContents
    result = rng.Copy
    result = widget.Reset
    widget.Reset
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB039")
	if len(diagnostics) != 1 || !hasDiagnosticMessage(diagnostics, `Method "Reset" on Vendor.Widget does not return a value.`) {
		t.Fatalf("no-return-value diagnostic missing: %+v", diagnostics)
	}
}

func TestDiagnosticsIncludeParenlessCallAfterSpace(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:   filepath.Join(t.TempDir(), "Main.bas"),
		Source: "Option Explicit\nSub Test()\n    Dim dict As Scripting.Dictionary\n    dict.Add \nEnd Sub\n",
	}

	diagnostics := analyzer.Diagnostics(doc)
	vb045 := diagnosticsByCode(diagnostics, "VB045")
	if !hasDiagnosticMessage(vb045, "expects at least 2 argument") {
		t.Fatalf("missing parenless empty argument diagnostic: %+v", diagnostics)
	}
}

func TestArgumentDiagnosticsDoNotDoubleCountParenthesizedByRefArguments(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "DecryptData") {
			return nil, nil
		}
		return []Symbol{{
			Name: "DecryptData", Kind: "sub", Module: "Main", ModuleKind: "standard", Visibility: "Public",
			Parameters: []Parameter{{Name: "EncryptedData"}, {Name: "KeyData"}, {Name: "DecryptedData"}},
		}}, nil
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim first As Long
    Dim second As Long
    Dim third As Long
    DecryptData (first), (second), third
End Sub
`,
	}
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(diagnostics) != 0 {
		t.Fatalf("parenthesized ByRef arguments were double-counted as a nested call: %+v", diagnostics)
	}
	calls := callsOnLine("    DecryptData (first), (second), third")
	if len(calls) != 1 || !strings.EqualFold(calls[0].Target, "DecryptData") || len(calls[0].Arguments) != 3 {
		t.Fatalf("parsed ByRef call = %+v, want one three-argument call", calls)
	}
}

func TestArgumentDiagnosticsDoNotDoubleCountSingleParenthesizedArgument(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact || !strings.EqualFold(query.Text, "Foo") {
			return nil, nil
		}
		return []Symbol{{
			Name: "Foo", Kind: "sub", Module: "Main", ModuleKind: "standard", Visibility: "Public",
			Parameters: []Parameter{{Name: "First"}, {Name: "Second"}},
		}}, nil
	}
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim value As Long
    Foo (value)
End Sub
`,
	}
	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045")
	if len(diagnostics) != 1 || !hasDiagnosticMessage(diagnostics, "expects at least 2 argument") {
		t.Fatalf("single parenthesized argument should produce one arity diagnostic: diagnostics=%+v calls=%+v", diagnostics, callsOnLine("    Foo (value)"))
	}
	if calls := callsOnLine("    Foo (value)"); len(calls) != 1 || len(calls[0].Arguments) != 1 {
		t.Fatalf("parsed call = %+v, want one one-argument call", calls)
	}
}

func TestCallParserIgnoresBracketedMemberTextAndAssignments(t *testing.T) {
	bracketed := callsOnLine(`    sb.[string which can even include " ' # ! / \ without    ]`)
	if len(bracketed) != 0 {
		t.Fatalf("bracketed member text was parsed as a call: %+v", bracketed)
	}
	assignment := callsOnLine(`web_GetUrlEncodedKeyValue = UrlEncode(Key, EncodingMode:=EncodingMode) & "=" & UrlEncode(Value, EncodingMode:=EncodingMode)`)
	for _, call := range assignment {
		if strings.EqualFold(call.Target, "web_GetUrlEncodedKeyValue") {
			t.Fatalf("assignment target was parsed as a parenless call: %+v", assignment)
		}
	}
	comparison := callsOnLine("    Debug.Assert Foo(value) = 1")
	if len(comparison) != 1 || !strings.EqualFold(comparison[0].Target, "Foo") {
		t.Fatalf("comparison call before equality was filtered as an assignment target: %+v", comparison)
	}
}

func TestArgumentDiagnosticsAcceptSeekStatementAndFunctionForms(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim position As Long
    Seek #1, position
    position = Seek(1)
End Sub
`,
	}
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045"); len(diagnostics) != 0 {
		t.Fatalf("Seek statement/function forms produced argument diagnostics: %+v", diagnostics)
	}
}

func TestArgumentDiagnosticsRejectInvalidSeekStatementAndFunctionArities(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim position As Long
    Seek #1
    position = Seek(1, 2)
End Sub
`,
	}
	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045")
	if len(diagnostics) != 2 {
		t.Fatalf("invalid Seek statement/function forms should each produce one argument diagnostic: %+v", diagnostics)
	}
}

func TestArgumentDiagnosticsIgnoreDeclarationsAndKeepControlFlowCalls(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Private Declare PtrSafe Function MessageBox Lib "user32" Alias "MessageBoxA" (ByVal hwnd As LongPtr, ByVal lpText As String, ByVal lpCaption As String, ByVal wType As Long) As Long

Public Property Get Title() As String
    Title = "ok"
End Property

Sub Run()
    Dim rng As Range
    If Len("abc") > 0 Then
        rng.Find()
    End If
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045")
	if len(diagnostics) != 1 {
		t.Fatalf("VB045 diagnostics = %+v, want only Range.Find argument error", diagnostics)
	}
	if !strings.Contains(diagnostics[0].Message, "Find expects at least 1 argument") {
		t.Fatalf("VB045 diagnostic = %+v, want Range.Find argument error", diagnostics[0])
	}
	if diagnostics[0].Range.Start.Line != 10 {
		t.Fatalf("VB030 range = %+v, want Range.Find line", diagnostics[0].Range)
	}
}

func TestByRefArgumentDiagnosticsIgnoreUserDefinedTypeArrayMemberDeclarations(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Private Const groupSize As Long = 4
Private Type Group
    Index(0 To groupSize - 1) As Long
End Type

Public Function Index(ByRef Key As Variant) As Long
End Function

Public Sub Run()
    Dim value As Variant: value = Index(1)
End Sub
`
	diagnostics := analyzer.ByRefArgumentDiagnostics(Document{
		Path:   filepath.Join(t.TempDir(), "Main.bas"),
		Source: source,
	})
	if len(diagnostics) != 1 {
		t.Fatalf("VBA206 diagnostics = %+v, want only the real Index call", diagnostics)
	}
	if diagnostics[0].Code != "VBA206" || diagnostics[0].Range.Start.Line != lineIndex(source, "    Dim value As Variant: value = Index(1)") {
		t.Fatalf("VBA206 diagnostic = %+v, want the call line", diagnostics[0])
	}
}

func TestIDESmokeCoversCompletionHoverSignatureAndDiagnostics(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Smoke()
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.Add "A"
    Dim rng As Range
    rng.Find()
    rng.Find(What:="A", LookAt:=
    rng.Font.Co
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Smoke.bas"), Source: source}

	hoverLine := `    Set dict = CreateObject("Scripting.Dictionary")`
	hover, err := analyzer.Hover(doc, Position{Line: 3, Character: utf16Len(hoverLine[:strings.Index(hoverLine, "dict")+2])}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "dict As Scripting.Dictionary") {
		t.Fatalf("unexpected dict hover: %+v", hover)
	}

	signatureLine := `    rng.Find(What:="A", LookAt:=`
	help, err := analyzer.SignatureHelp(doc, Position{Line: 7, Character: utf16Len(signatureLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 || help.ActiveParameter != 3 {
		t.Fatalf("signature help = %+v, want Range.Find LookAt parameter", help)
	}

	completionLine := `    rng.Font.Co`
	items, err := analyzer.Completions(doc, Position{Line: 8, Character: utf16Len(completionLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Color") {
		t.Fatalf("Font.Color completion missing: %+v", items)
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB045")
	if !hasDiagnosticMessage(diagnostics, "Add expects at least 2 argument") || !hasDiagnosticMessage(diagnostics, "Find expects at least 1 argument") {
		t.Fatalf("expected Dictionary.Add and Range.Find argument diagnostics, got %+v", diagnostics)
	}
}

func TestDiagnosticsIncludeProcedureAndPropertySignatureContracts(t *testing.T) {
	source := `Option Explicit
Public Sub Bad(Optional first As Long = 1, ByVal required As Long)
End Sub
Public Property Get Item(ByVal index As Long) As String
End Property
Public Property Let Item(ByRef index As String, ByVal value As Long)
End Property
`
	analyzer := Analyzer{DB: vbadb.New()}
	diagnostics := analyzer.Diagnostics(Document{Path: filepath.Join(t.TempDir(), "Thing.cls"), Source: source})
	if got := diagnosticsByCode(diagnostics, "VB048"); len(got) == 0 {
		t.Fatalf("VB048 missing from full LSP diagnostics: %+v", diagnostics)
	}
	if got := diagnosticsByCode(diagnostics, "VB049"); len(got) == 0 {
		t.Fatalf("VB049 missing from full LSP diagnostics: %+v", diagnostics)
	}
	for _, diagnostic := range append(diagnosticsByCode(diagnostics, "VB048"), diagnosticsByCode(diagnostics, "VB049")...) {
		if diagnostic.Severity != "error" {
			t.Fatalf("signature diagnostic severity = %q, want error: %+v", diagnostic.Severity, diagnostic)
		}
		if diagnostic.Range.Start.Line < 1 || diagnostic.Range.Start.Character < 0 {
			t.Fatalf("invalid UTF-16 diagnostic range: %+v", diagnostic)
		}
	}
}

func TestE2ESmokeMemberCompletionsAfterInferredTypes(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit

Private Sub Sample()
    Dim wb As Excel.Workbook
    Set wb = Application.Workbooks.Open("sample.txt")

    Dim ws As Excel.Worksheet
    Set ws = wb.Worksheets("Input")

    Dim rng As Excel.Range
    Set rng = ws.Range("A1").Resize(10,3)

    Dim lo As Excel.ListObject
    Set lo = ws.ListObjects("SalesTable")

    Dim amountRange As Excel.Range
    Set amountRange = lo.ListColumns("Amount").DataBodyRange

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim rs As Object
    Set rs = CreateObject("ADODB.Recordset")

    dict.
    amountRange.
    rs.
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Smoke.bas"), Source: source}
	cases := []struct {
		lineNo int
		line   string
		want   string
	}{
		{24, `    dict.`, "Exists"},
		{25, `    amountRange.`, "Cells"},
		{26, `    rs.`, "Fields"},
	}
	for _, tc := range cases {
		items, err := analyzer.Completions(doc, Position{Line: tc.lineNo, Character: utf16Len(tc.line)}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if !hasCompletion(items, tc.want) {
			t.Fatalf("%s completion missing %s: %+v", strings.TrimSpace(tc.line), tc.want, items)
		}
	}
}

func TestDiagnosticsWithholdOutOfScopeMemberReceiverWithoutReferenceCoverage(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Smoke.bas"),
		Source: `Option Explicit

Private Sub Sample()
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.Add "Workbook", "Book1"
End Sub

Private Sub DiagnosticSmoke()
    dict.Add "OnlyKey"
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB029")
	if len(diagnostics) != 0 {
		t.Fatalf("an unavailable external value namespace cannot prove dict absent: %+v", diagnostics)
	}
}

func TestDiagnosticsDoNotReportDeclaredUDTMemberReceiver(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "CDPContext.cls"),
		ModuleKind: "class",
		Source: `Option Explicit

Private Type cacheResultCDP
    response As Object
    Limit As Long
End Type

Private ResultCDP_Tab As cacheResultCDP

Private Sub AddResult(ByVal id As Long, ByVal RawJson As String)
    If ResultCDP_Tab.response.Count + 1 > ResultCDP_Tab.Limit Then
        ResultCDP_Tab.response.RemoveAll
    End If
    ResultCDP_Tab.response.Add id, RawJson
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB029"); len(diagnostics) != 0 {
		t.Fatalf("declared UDT member receiver should not produce VB029: %+v", diagnostics)
	}
}

func TestDiagnosticsTreatBuiltinFunctionAsKnownMemberReceiver(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit

Private Sub FindProcess()
    Dim proc As Object
    For Each proc In GetObject("winmgmts:").ExecQuery("Select * from Win32_Process")
        Debug.Print proc.Name
    Next proc
End Sub
`,
	}

	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB029"); len(diagnostics) != 0 {
		t.Fatalf("VBA.GetObject member chain should not produce VB029: %+v", diagnostics)
	}
}

func TestDiagnosticsResolveMeInWorkbookDocumentModules(t *testing.T) {
	root := t.TempDir()
	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	analyzer.Config = config.Default()

	sheetDoc := Document{
		Path:       filepath.Join(root, "src", "workbook", "Sheet1.bas"),
		ModuleKind: "standard",
		Source: `Attribute VB_Name = "Sheet1"
Option Explicit
Private Sub HideTemplate()
    Dim TemplateRow As Long
    TemplateRow = 3
    Me.Rows(TemplateRow).Hidden = True
End Sub
`,
	}
	if got, ok := analyzer.resolveDocumentExpressionTypeAt(sheetDoc, "Me.Rows(TemplateRow)", len(sheetDoc.Source)); !ok || got != "Excel.Range" {
		t.Fatalf("Me.Rows(...) type = %q, %v; want Excel.Range", got, ok)
	}
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(sheetDoc), "VB029"); len(diagnostics) != 0 {
		t.Fatalf("worksheet Me should not produce undeclared diagnostics: %+v", diagnostics)
	}

	workbookDoc := Document{
		Path:       filepath.Join(root, "src", "workbook", "ThisWorkbook.cls"),
		ModuleKind: "standard",
		Source: `VERSION 1.0 CLASS
Attribute VB_Name = "ThisWorkbook"
Option Explicit
Private Sub Workbook_Open()
    Me.Worksheets(1).Range("A1").Value = 1
End Sub
`,
	}
	if got, ok := analyzer.resolveDocumentExpressionTypeAt(workbookDoc, "Me.Worksheets(1)", len(workbookDoc.Source)); !ok || got != "Excel.Worksheet" {
		t.Fatalf("Me.Worksheets(...) type = %q, %v; want Excel.Worksheet", got, ok)
	}
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(workbookDoc), "VB029"); len(diagnostics) != 0 {
		t.Fatalf("workbook Me should not produce undeclared diagnostics: %+v", diagnostics)
	}

	chartDoc := Document{
		Path:       filepath.Join(root, "src", "workbook", "Chart1.cls"),
		ModuleKind: "standard",
		Source: `VERSION 1.0 CLASS
Attribute VB_Name = "Chart1"
Option Explicit
Private Sub Chart_Activate()
    Me.ChartArea.Select
End Sub
`,
	}
	if got, ok := analyzer.resolveDocumentExpressionTypeAt(chartDoc, "Me.ChartArea", len(chartDoc.Source)); !ok || got != "Excel.ChartArea" {
		t.Fatalf("Me.ChartArea type = %q, %v; want Excel.ChartArea", got, ok)
	}
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(chartDoc), "VB029"); len(diagnostics) != 0 {
		t.Fatalf("chart Me should not produce undeclared diagnostics: %+v", diagnostics)
	}

	unknownHostDoc := Document{
		Path:       filepath.Join(root, "src", "workbook", "Report.cls"),
		ModuleKind: "standard",
		Source: `VERSION 1.0 CLASS
Attribute VB_Name = "Report"
Option Explicit
Private Sub Activate()
    Me.ChartArea.Select
End Sub
`,
	}
	if got, ok := analyzer.resolveDocumentExpressionTypeAt(unknownHostDoc, "Me.ChartArea", len(unknownHostDoc.Source)); ok {
		t.Fatalf("unknown document host should not resolve Me.ChartArea, got %q", got)
	}
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(unknownHostDoc), "VB029"); len(diagnostics) != 0 {
		t.Fatalf("unknown document host Me should not produce undeclared diagnostics: %+v", diagnostics)
	}
	if diagnostics := diagnosticsByCode(analyzer.Diagnostics(unknownHostDoc), "VB033"); len(diagnostics) != 0 {
		t.Fatalf("unknown document host Me should not produce unknown-member diagnostics: %+v", diagnostics)
	}
}

func TestDiagnosticsTreatUnknownProjectMeAsCurrentInstanceFallback(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "PlainModule.bas"),
		Source: `Option Explicit
Private Sub Run()
    Me.Anything
End Sub
`,
	}

	diagnostics := analyzer.Diagnostics(doc)
	if got := diagnosticsByCode(diagnostics, "VB029"); len(got) != 0 {
		t.Fatalf("fallback Me should not produce undeclared diagnostics: %+v", got)
	}
	if got := diagnosticsByCode(diagnostics, "VB033"); len(got) != 0 {
		t.Fatalf("fallback Me should not produce unknown-member diagnostics: %+v", got)
	}
}

func TestDiagnosticsIncludeUnusedLocalVariables(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim staleValue As Long
    Dim usedValue As Long
    usedValue = usedValue + 1
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB020")
	if len(diagnostics) != 1 || !strings.Contains(diagnostics[0].Message, "Procedure-local variable") {
		t.Fatalf("expected one VB020 diagnostic for staleValue, got %+v", diagnostics)
	}
}

func TestInitialFastDiagnosticsUseBoundedProcedureLocalPreview(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	snapshotCalls := 0
	analyzer.WorkspaceSymbolsSnapshotFunc = func([]Document) ([]Symbol, error) {
		snapshotCalls++
		return nil, nil
	}
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source: `Attribute VB_Name = "Main"
Option Explicit
Public Sub First()
    Dim staleFirst As Long
End Sub

Public Sub Second()
    Dim staleSecond As Long
End Sub
`,
	}
	result := analyzer.DiagnosticsRequestContext(context.Background(), DiagnosticRequest{
		Document:    doc,
		Mode:        DiagnosticModeFast,
		InitialFast: true,
	})
	got := diagnosticsByCode(result.Diagnostics, "VB020")
	if len(got) != 1 || got[0].Range.Start.Line != 3 {
		t.Fatalf("initial Fast diagnostics = %+v, want only First procedure's VB020", result.Diagnostics)
	}
	if snapshotCalls != 0 {
		t.Fatalf("initial Fast workspace snapshots = %d, want 0", snapshotCalls)
	}
}

func TestDiagnosticsIgnoreUsedIdentifierTypeCharacters(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim text$, whole%, longValue&, singleValue!, doubleValue#, money@, longLong^
    Debug.Print text, whole, longValue, singleValue, doubleValue, money, longLong
End Sub
`,
	}

	if got := diagnosticsByCode(analyzer.Diagnostics(doc), "VB020"); len(got) != 0 {
		t.Fatalf("used identifier type characters should not produce VB020, got %+v", got)
	}
}

func TestDiagnosticsApplyInlineSuppressionsForUnsavedContent(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim x As Integer ' xlflow:disable-line VB020
    x = 2
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB020")
	if len(diagnostics) != 0 {
		t.Fatalf("VB020 should be suppressed for unsaved LSP diagnostics, got %+v", diagnostics)
	}
}

func TestDiagnosticsDoNotReportExcelRangeCallChainArgumentsAsUndeclared(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub TestLastRow()
    Dim ws As Worksheet
    Dim lastRowA As Long

    lastRowA = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    lastRowA = Cells(ws.Rows.Count, 1).End(xlUp).Row
    Debug.Print ws.Range("A1").Value
    Debug.Print ws.Range("A1:B10").Rows.Count
    Debug.Print ThisWorkbook.Worksheets("Sheet1").Cells(1, "A").Value
End Sub
`,
	}

	diagnostics := diagnosticsByCode(analyzer.Diagnostics(doc), "VB029")
	if len(diagnostics) != 0 {
		t.Fatalf("expected no undeclared diagnostics for Excel member chains, got %+v", diagnostics)
	}
}

func TestE2ESmokeNamespaceBuiltinAndWithSignatureCompletions(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit

Private Sub Sample()
    Dim wb As Excel.
    Dim rng As Excel.Range
    With rng
        .Offset(
        .Offset(1,0).
        .Font.Bold = Tr
        .Value = No
    End With
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    lblStatus.Caption = CS
    lblStatus.Caption = CStr(dict.
    ts.WriteLine CStr(dict.
    Deb
End Sub

Private Function BuildMessage(ByVal title As String, By
End Function
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Smoke.bas"), Source: source}

	cases := []struct {
		lineNo int
		line   string
		want   string
	}{
		{3, `    Dim wb As Excel.`, "Workbook"},
		{7, `        .Offset(1,0).`, "Value"},
		{8, `        .Font.Bold = Tr`, "True"},
		{9, `        .Value = No`, "Now"},
		{13, `    lblStatus.Caption = CS`, "CStr"},
		{14, `    lblStatus.Caption = CStr(dict.`, "Item"},
		{15, `    ts.WriteLine CStr(dict.`, "Count"},
		{16, `    Deb`, "Debug.Print"},
		{19, `Private Function BuildMessage(ByVal title As String, By`, "ByVal"},
	}
	for _, tc := range cases {
		items, err := analyzer.Completions(doc, Position{Line: tc.lineNo, Character: utf16Len(tc.line)}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if !hasCompletion(items, tc.want) {
			t.Fatalf("%s completion missing %s: %+v", strings.TrimSpace(tc.line), tc.want, items)
		}
	}

	offsetLine := `        .Offset(`
	help, err := analyzer.SignatureHelp(doc, Position{Line: 6, Character: utf16Len(offsetLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "Excel.Range.Offset(Optional RowOffset As Variant, Optional ColumnOffset As Variant)") {
		t.Fatalf("Offset signature help = %+v", help)
	}
}

func TestExcelIdiomsSignatureHelpAndNamedArgumentCompletions(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit

Public Sub TestWithBlockInference()
    Dim ws As Excel.Worksheet
    Set ws = ThisWorkbook.Worksheets(1)

    With ws.Range("A1:D10")
        .Offset(1,0).Resize(
    End With

    With ThisWorkbook.Worksheets(1).ListObjects(
        .ListColumns(1).DataBodyRange.Font.Bold = True
    End With
End Sub

Public Sub TestSignatureHelp()
    Dim wb As Excel.Workbook
    Set wb = Workbooks.Open( _
    Filename:="sample.xlsx", _
    ReadOnly:=True, _
    AddToMru:=False _
    )
End Sub

Public Sub TestCommonExcelIdioms()
    Dim ws As Worksheet
    Dim r As Range
    Set ws = ThisWorkbook.Worksheets("Data")
    Set r = ws.Range(ws.Cells(1,1), ws.Cells(10, 5))

    r.AutoFilter Field:=1, Criteria1:="<>"
    r.Sort O

    ws.ListObjects("Table1").DataBodyRange.Copy D

    Dim shell As Object
    Set shell = CreateObject("WScript.Shell")
    shell.

    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Idioms.bas"), Source: source}

	resizeLine := `        .Offset(1,0).Resize(`
	help, err := analyzer.SignatureHelp(doc, Position{Line: 7, Character: utf16Len(resizeLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "Excel.Range.Resize(Optional RowSize As Variant, Optional ColumnSize As Variant)") {
		t.Fatalf("Resize signature help = %+v", help)
	}

	listObjectsLine := `    With ThisWorkbook.Worksheets(1).ListObjects(`
	help, err = analyzer.SignatureHelp(doc, Position{Line: 10, Character: utf16Len(listObjectsLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "Excel.ListObjects.Item(Index As Variant) As Excel.ListObject") {
		t.Fatalf("ListObjects default member signature help = %+v", help)
	}

	readOnlyLine := `    ReadOnly:=True, _`
	help, err = analyzer.SignatureHelp(doc, Position{Line: 19, Character: utf16Len(readOnlyLine[:strings.Index(readOnlyLine, "True")])}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "Excel.Workbooks.Open(Filename As String, Optional UpdateLinks As Variant, Optional ReadOnly As Variant") || help.ActiveParameter != 2 {
		t.Fatalf("multi-line Workbooks.Open signature help = %+v", help)
	}

	sortLine := `    r.Sort O`
	items, err := analyzer.Completions(doc, Position{Line: 31, Character: utf16Len(sortLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Order1:=") {
		t.Fatalf("Sort named argument completion missing Order1:= %+v", items)
	}

	copyLine := `    ws.ListObjects("Table1").DataBodyRange.Copy D`
	items, err = analyzer.Completions(doc, Position{Line: 33, Character: utf16Len(copyLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Destination:=") {
		t.Fatalf("Copy named argument completion missing Destination:= %+v", items)
	}

	shellLine := `    shell.`
	items, err = analyzer.Completions(doc, Position{Line: 37, Character: utf16Len(shellLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Run") {
		t.Fatalf("WScript.Shell completion missing Run: %+v", items)
	}

	reLine := `    re.`
	items, err = analyzer.Completions(doc, Position{Line: 41, Character: utf16Len(reLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Pattern") || !hasCompletion(items, "Test") {
		t.Fatalf("VBScript.RegExp completion missing Pattern/Test: %+v", items)
	}
}

func TestDocumentSymbolsUseUnsavedDocumentContent(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source: `Attribute VB_Name = "Main"
Option Explicit
Public Sub RunReport()
End Sub
`,
	}

	symbols, err := analyzer.DocumentSymbols(doc)
	if err != nil {
		t.Fatal(err)
	}
	if !hasSymbol(symbols, "RunReport") {
		t.Fatalf("RunReport not found in symbols: %+v", symbols)
	}
}

func TestRunnableProceduresFiltersCodeLensTargets(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		URI:        "file:///C:/work/src/modules/Main.bas",
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source: `Attribute VB_Name = "Main"
Option Explicit
Public Sub RunReport()
End Sub
Private Sub HiddenRunner()
End Sub
Public Sub WithArg(ByVal value As Long)
End Sub
Public Function Build() As String
End Function
Public Property Get Title() As String
End Property
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Public Sub Test_RunReport()
End Sub
Public Sub Totals_Test()
End Sub
Public Sub totals_test()
End Sub
Public Sub TEST_Total()
End Sub
`,
	}

	procedures, err := analyzer.RunnableProcedures(doc, DefaultCodeLensConfig())
	if err != nil {
		t.Fatal(err)
	}
	if got := runnableProcedureNames(procedures); !reflect.DeepEqual(got, []string{"RunReport:sub", "HiddenRunner:sub", "Test_RunReport:test", "Totals_Test:test", "totals_test:test", "TEST_Total:test"}) {
		t.Fatalf("runnable procedures = %#v", got)
	}
	for _, procedure := range procedures {
		if procedure.URI != doc.URI || procedure.ModuleName != "Main" || !strings.HasPrefix(procedure.QualifiedName, "Main.") {
			t.Fatalf("unexpected runnable procedure metadata: %+v", procedure)
		}
	}

	noTestsCfg := DefaultCodeLensConfig()
	noTestsCfg.RunTests = false
	procedures, err = analyzer.RunnableProcedures(doc, noTestsCfg)
	if err != nil {
		t.Fatal(err)
	}
	if got := runnableProcedureNames(procedures); !reflect.DeepEqual(got, []string{"RunReport:sub", "HiddenRunner:sub"}) {
		t.Fatalf("runnable procedures without tests = %#v", got)
	}

	disabledCfg := DefaultCodeLensConfig()
	disabledCfg.Enabled = false
	procedures, err = analyzer.RunnableProcedures(doc, disabledCfg)
	if err != nil {
		t.Fatal(err)
	}
	if len(procedures) != 0 {
		t.Fatalf("disabled runnable procedures = %+v, want none", procedures)
	}
}

func TestRunnableProceduresAllowPrivateDocumentProceduresAndHideWorkbookEvents(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Sheet1.bas"),
		ModuleKind: "document",
		Source: `Attribute VB_Name = "Sheet1"
Option Explicit
Private Sub PrivateProbe()
End Sub
Public Sub PublicProbe()
End Sub
Private Sub Worksheet_Activate()
End Sub
Public Sub workbook_Open()
End Sub
Public Sub Auto_Open()
End Sub
`,
	}

	procedures, err := analyzer.RunnableProcedures(doc, DefaultCodeLensConfig())
	if err != nil {
		t.Fatal(err)
	}
	if got := runnableProcedureNames(procedures); !reflect.DeepEqual(got, []string{"PrivateProbe:sub", "PublicProbe:sub"}) {
		t.Fatalf("runnable document procedures = %#v", got)
	}
}

func TestRunnableProceduresKeepWorkbookPrefixedTestsInStandardModules(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source: `Attribute VB_Name = "Main"
Option Explicit
Public Sub Worksheet_Change_Test()
End Sub
`,
	}

	procedures, err := analyzer.RunnableProcedures(doc, DefaultCodeLensConfig())
	if err != nil {
		t.Fatal(err)
	}
	if got := runnableProcedureNames(procedures); !reflect.DeepEqual(got, []string{"Worksheet_Change_Test:test"}) {
		t.Fatalf("runnable standard procedures = %#v", got)
	}
}

func TestRunnableProceduresUserFormEventsAreConfigurable(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "CustomerForm.frm"),
		ModuleKind: "form",
		Source: `VERSION 5.00
Begin VB.UserForm CustomerForm
End
Attribute VB_Name = "CustomerForm"
Option Explicit
Private Sub UserForm_Initialize()
End Sub
Private Sub cmdOK_Click()
End Sub
Private Sub cmd_OK_Click()
End Sub
Public Sub ShowForTest()
End Sub
Public Sub Test_Form()
End Sub
`,
	}

	procedures, err := analyzer.RunnableProcedures(doc, DefaultCodeLensConfig())
	if err != nil {
		t.Fatal(err)
	}
	if got := runnableProcedureNames(procedures); !reflect.DeepEqual(got, []string{"ShowForTest:sub", "Test_Form:test"}) {
		t.Fatalf("default form runnable procedures = %#v", got)
	}

	cfg := DefaultCodeLensConfig()
	cfg.UserFormEvents = true
	procedures, err = analyzer.RunnableProcedures(doc, cfg)
	if err != nil {
		t.Fatal(err)
	}
	if got := runnableProcedureNames(procedures); !reflect.DeepEqual(got, []string{"UserForm_Initialize:sub", "cmdOK_Click:sub", "cmd_OK_Click:sub", "ShowForTest:sub", "Test_Form:test"}) {
		t.Fatalf("form runnable procedures with events = %#v", got)
	}
}

func TestDocumentSymbolsSkipEmptyNamesFromIncompleteSource(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     "Option Explicit\nPublic Sub \n    Dim \nEnd Sub\n",
	}

	symbols, err := analyzer.DocumentSymbols(doc)
	if err != nil {
		t.Fatal(err)
	}
	for _, sym := range symbols {
		if strings.TrimSpace(sym.Name) == "" {
			t.Fatalf("empty symbol name should not be returned: %+v", symbols)
		}
		if !rangeContains(sym.Range, sym.Selection) {
			t.Fatalf("symbol selection range must be contained in full range: %+v", sym)
		}
	}
}

func TestDocumentSymbolsKeepSelectionInsideRangeForBareIncompleteSource(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     "P",
	}

	symbols, err := analyzer.DocumentSymbols(doc)
	if err != nil {
		t.Fatal(err)
	}
	for _, sym := range symbols {
		if !rangeContains(sym.Range, sym.Selection) {
			t.Fatalf("symbol selection range must be contained in full range: %+v", sym)
		}
	}
}

func TestWorkspaceSymbolsPreferOpenDocumentOverFilesystemContent(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(moduleDir, "Main.bas")
	if err := os.WriteFile(path, []byte("Option Explicit\nPublic Sub OldName()\nEnd Sub\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	open := Document{
		URI:    "file:///C:/work/src/modules/Main.bas",
		Path:   path,
		Source: "Option Explicit\nPublic Sub NewName()\nEnd Sub\n",
	}

	symbols, err := analyzer.WorkspaceSymbols([]Document{open}, "")
	if err != nil {
		t.Fatal(err)
	}
	if hasSymbol(symbols, "OldName") {
		t.Fatalf("stale filesystem symbol should be hidden while document is open: %+v", symbols)
	}
	if !hasSymbol(symbols, "NewName") {
		t.Fatalf("open document symbol missing: %+v", symbols)
	}
}

func TestResolveDocumentExpressionTypeAtUsesLocalExcelDeclarations(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: "Main.bas",
		Source: `Option Explicit
Public Sub Run()
    Dim rng As Excel.Range
    Debug.Print rng.Cells(1, 1).Value2
End Sub
`,
	}
	if got, ok := analyzer.ResolveDocumentExpressionTypeAt(doc, "rng.Cells(1, 1)", 3); !ok || got != "Excel.Range" {
		t.Fatalf("local Excel range type = %q, %v; want Excel.Range", got, ok)
	}
}

func TestDocumentExpressionTypeResolverReusesSnapshotIndex(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		URI:     "file:///Main.bas",
		Path:    "Main.bas",
		Version: 1,
		Source: `Option Explicit
Public Sub Run()
    Dim rng As Excel.Range
    Debug.Print rng.Cells(1, 1).Value2
End Sub
`,
	}
	snapshot := NewAnalysisSnapshot(doc)
	defer snapshot.RetireAndWait()
	doc = snapshot.Document()
	resolver, ok := analyzer.NewDocumentExpressionTypeResolver(doc)
	if !ok {
		t.Fatal("failed to prepare document expression type resolver")
	}
	for range 10 {
		if got, resolved := resolver.ResolveAt("rng.Cells(1, 1)", 3); !resolved || got != "Excel.Range" {
			t.Fatalf("local Excel range type = %q, %v; want Excel.Range", got, resolved)
		}
	}
	if got := snapshot.ParseCount(); got != 1 {
		t.Fatalf("snapshot parse count = %d, want one parse for repeated type queries", got)
	}
}

func TestResolveExpressionTypeHandlesExcelCollectionsAndCreateObject(t *testing.T) {
	analyzer := newTestAnalyzer(t)

	if got, ok := analyzer.ResolveExpressionType(`Worksheets("Input").Range("A1")`); !ok || got != "Excel.Range" {
		t.Fatalf("Worksheets(...).Range(...) = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`Workbooks.Open("book.xlsx")`); !ok || got != "Excel.Workbook" {
		t.Fatalf("Workbooks.Open(...) = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`Range("A1").Font`); !ok || got != "Excel.Font" {
		t.Fatalf("Range(...).Font = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`Cells(1, "A").End(xlUp)`); !ok || got != "Excel.Range" {
		t.Fatalf("Cells(...).End(...) = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`Application.WorksheetFunction`); !ok || got != "Excel.WorksheetFunction" {
		t.Fatalf("Application.WorksheetFunction = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`Worksheets("入力").ListObjects("売上一覧").ListColumns("金額").DataBodyRange`); !ok || got != "Excel.Range" {
		t.Fatalf("ListObjects(...).ListColumns(...).DataBodyRange = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`Worksheets("集計").PivotTables("Pivot1").PivotFields("Name").DataRange`); !ok || got != "Excel.Range" {
		t.Fatalf("PivotTables(...).PivotFields(...).DataRange = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`Worksheets("入力").Shapes("Button1").TextFrame.Characters.Text`); !ok || got != "String" {
		t.Fatalf("Shapes(...).TextFrame.Characters.Text = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`Sheets("入力").Range("A1")`); !ok || got != "Excel.Range" {
		t.Fatalf("Sheets(...).Range(...) = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`ThisWorkbook.Sheets("入力").ListObjects("売上一覧").DataBodyRange`); !ok || got != "Excel.Range" {
		t.Fatalf("ThisWorkbook.Sheets(...).ListObjects(...).DataBodyRange = %q, %v", got, ok)
	}
	if got, ok := analyzer.ResolveExpressionType(`Sheets("入力").Shapes("Button1").TextFrame.Characters.Text`); !ok || got != "String" {
		t.Fatalf("Sheets(...).Shapes(...).TextFrame.Characters.Text = %q, %v", got, ok)
	}

	doc := Document{
		Source: `Option Explicit
Sub Test()
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.Add "a", 1
End Sub
`,
	}
	if got, ok := analyzer.inferWordType(doc, "dict"); !ok || got != "Scripting.Dictionary" {
		t.Fatalf("dict type = %q, %v", got, ok)
	}
}

func TestListObjectChainCompletionAndHover(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Dim ws As Worksheet
    ws.ListObjects("売上一覧").ListColumns("金額").DataBodyRange
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	line := `    ws.ListObjects("売上一覧").ListColumns("金額").DataBodyRange`
	completionPrefix := line[:strings.Index(line, "DataBody")+len("DataBody")]
	items, err := analyzer.Completions(doc, Position{Line: 3, Character: utf16Len(completionPrefix)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "DataBodyRange") {
		t.Fatalf("ListColumn.DataBodyRange completion missing: %+v", items)
	}

	hover, err := analyzer.Hover(doc, Position{Line: 3, Character: utf16Len(line[:strings.Index(line, "DataBodyRange")+len("Data")])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Excel.ListColumn.DataBodyRange As Excel.Range") {
		t.Fatalf("unexpected ListColumn.DataBodyRange hover: %+v", hover)
	}
}

func TestSheetsDefaultMemberAssumesWorksheetForWorksheetMembers(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Sheets("入力").Ra
    ThisWorkbook.Sheets("入力").ListObjects("売上一覧").DataBodyRange
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	rangeLine := `    Sheets("入力").Ra`
	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(rangeLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Range") {
		t.Fatalf("Sheets default member should complete Worksheet.Range: %+v", items)
	}

	dataLine := `    ThisWorkbook.Sheets("入力").ListObjects("売上一覧").DataBodyRange`
	hover, err := analyzer.Hover(doc, Position{Line: 3, Character: utf16Len(dataLine[:strings.Index(dataLine, "ListObjects")+len("List")])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Excel.Worksheet.ListObjects As Excel.ListObjects") {
		t.Fatalf("unexpected Sheets worksheet-assumption hover: %+v", hover)
	}
}

func TestPivotAndShapeChainCompletionAndHover(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Dim ws As Worksheet
    ws.PivotTables("Pivot1").PivotFields("Name").Data
    ws.Shapes("Button1").TextFrame.Characters.Te
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	pivotLine := `    ws.PivotTables("Pivot1").PivotFields("Name").Data`
	items, err := analyzer.Completions(doc, Position{Line: 3, Character: utf16Len(pivotLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "DataRange") {
		t.Fatalf("PivotField.DataRange completion missing: %+v", items)
	}

	shapeLine := `    ws.Shapes("Button1").TextFrame.Characters.Te`
	items, err = analyzer.Completions(doc, Position{Line: 4, Character: utf16Len(shapeLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Text") {
		t.Fatalf("Characters.Text completion missing: %+v", items)
	}

	hover, err := analyzer.Hover(doc, Position{Line: 4, Character: utf16Len(shapeLine[:strings.Index(shapeLine, "TextFrame")+len("Text")])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Excel.Shape.TextFrame As Excel.TextFrame") {
		t.Fatalf("unexpected Shape.TextFrame hover: %+v", hover)
	}
}

func TestSetAssignmentInferencePropagatesRightHandExpressionTypes(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Dim ws As Worksheet
    Dim target As Object
    Set target = ws.Range("A1")
    target.Va

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim ts As Object
    Set ts = fso.OpenTextFile(path)
    ts.Read
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	if got, ok := analyzer.inferWordType(doc, "target"); !ok || got != "Excel.Range" {
		t.Fatalf("target type = %q, %v, want Excel.Range", got, ok)
	}
	targetLine := `    target.Va`
	items, err := analyzer.Completions(doc, Position{Line: 5, Character: utf16Len(targetLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Value") {
		t.Fatalf("target should complete Range.Value after Set assignment: %+v", items)
	}
	hoverLine := `    Set target = ws.Range("A1")`
	hover, err := analyzer.Hover(doc, Position{Line: 4, Character: utf16Len(hoverLine[:strings.Index(hoverLine, "target")+3])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "target As Excel.Range") || !strings.Contains(hover.Contents, "Source: inferred from Set assignment") {
		t.Fatalf("unexpected target hover: %+v", hover)
	}

	if got, ok := analyzer.inferWordType(doc, "ts"); !ok || got != "Scripting.TextStream" {
		t.Fatalf("ts type = %q, %v, want Scripting.TextStream", got, ok)
	}
	textLine := `    ts.Read`
	items, err = analyzer.Completions(doc, Position{Line: 11, Character: utf16Len(textLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "ReadLine") {
		t.Fatalf("ts should complete TextStream.ReadLine after method-return inference: %+v", items)
	}
}

func TestSetAssignmentInferenceTerminatesOnSelfReference(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	for _, declaredType := range []string{"Object", "Variant"} {
		t.Run(declaredType, func(t *testing.T) {
			source := fmt.Sprintf(`Option Explicit
Sub Test()
    Dim t As %s
    Set t = t.Item(1)
    t.Item 2
End Sub
`, declaredType)
			doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
			offset := byteOffsetForPosition(source, Position{Line: 4, Character: utf16Len("    t")})

			if got, ok := analyzer.inferWordTypeAt(doc, "t", offset); !ok || got != declaredType {
				t.Fatalf("self-referential t type = %q, %v, want declared %s fallback", got, ok, declaredType)
			}
			_ = analyzer.CompileEquivalentDiagnosticsContext(context.Background(), doc)
		})
	}
}

func TestSetAssignmentSelfReferenceUsesPreviousAssignment(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Dim t As Object
    Set t = New Collection
    Set t = t.Item(1)
    t.Item 2
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
	offset := byteOffsetForPosition(source, Position{Line: 5, Character: utf16Len("    t")})

	if got, ok := analyzer.inferWordTypeAt(doc, "t", offset); !ok || got != "Variant" {
		t.Fatalf("self-referential t type = %q, %v, want Variant via previous Collection assignment", got, ok)
	}
}

func TestIndexedInferenceRespectsProcedureScopeAssignmentsAndFunctionReturns(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub First()
    Dim item As Object
    Set item = New Collection
End Sub

Sub Second()
    Dim item As Object
    item.Co
End Sub

Function Build() As Object
    Set Build = New Collection
    Build.Co
End Function

Sub LatestAssignment()
    Dim item As Object
    Set item = New Collection
    Set item = CreateObject("Scripting.Dictionary")
    item.Ex
End Sub
`
	doc := NewAnalysisSnapshot(Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source, Version: 1}).Document()

	secondOffset := byteOffsetForPosition(source, Position{Line: 8, Character: utf16Len("    item")})
	if got, ok := analyzer.inferWordTypeAt(doc, "item", secondOffset); !ok || got != "Object" {
		t.Fatalf("Second.item type = %q, %v, want Object without First assignment", got, ok)
	}
	returnOffset := byteOffsetForPosition(source, Position{Line: 13, Character: utf16Len("    Build")})
	if got, ok := analyzer.inferWordTypeAt(doc, "Build", returnOffset); !ok || got != "Collection" {
		t.Fatalf("function return type = %q, %v, want Collection", got, ok)
	}
	latestOffset := byteOffsetForPosition(source, Position{Line: 20, Character: utf16Len("    item")})
	if got, ok := analyzer.inferWordTypeAt(doc, "item", latestOffset); !ok || got != "Scripting.Dictionary" {
		t.Fatalf("latest item assignment type = %q, %v, want Scripting.Dictionary", got, ok)
	}
}

func TestIndexedInferenceGracefullyHandlesUnavailableIndex(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	snapshot := NewAnalysisSnapshot(Document{
		Path: "Main.bas", Version: 1,
		Source: "Sub Test()\n    Dim item As Object\n    With item\n        .Value\n    End With\nEnd Sub\n",
	})
	want := errors.New("indexed symbols unavailable")
	snapshot.indexOnce.Do(func() { snapshot.indexErr = want })
	doc := snapshot.Document()
	if got, ok := analyzer.inferWordTypeAt(doc, "item", len(doc.Source)); ok || got != "" {
		t.Fatalf("inference with unavailable index = %q, %v, want no inference", got, ok)
	}
	if got, ok := analyzer.withBlockTypeAt(doc, Position{Line: 3}, len(doc.Source)); ok || got != "" {
		t.Fatalf("With lookup with unavailable index = %q, %v, want no type", got, ok)
	}
}

func TestVisibleSymbolTypeContextFallbackFiltersRequestedName(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{Path: "Main.bas", Source: "Sub Test()\nEnd Sub\n"}
	ctx := newDocumentTypeContext(doc, documentLines(doc), []Symbol{{
		Name: "other", Kind: "local_variable", Parent: "Test", ReturnType: "Excel.Range", File: "Main.bas",
	}}, nil)
	if got, ok := analyzer.visibleSymbolTypeInfoAtContext(doc, "target", 0, ctx); ok || got.Type != "" {
		t.Fatalf("unrelated context symbol inferred %q, %v", got.Type, ok)
	}
}

func TestPracticalWorkbookFileSystemAndWorksheetChains(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Sub hoge()
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    Dim ts As Object
    Set ts = fso.OpenTextFile("hoge.txt")

    ts.ReadLine
End Sub

Public Sub fuga()
    Dim wb As Workbook
    Set wb = Application.Workbooks.Open("Sample.xlsx")

    Dim ws As Worksheet
    Set ws = wb.Worksheets("Input")

    wb.Worksheets(1).Range("A1")
    wb.Sheets("Sheet1")
    ws.ListObjects("Table1").DataBodyRange
    ws.PivotTables("Pivot1").PivotFields("Name")
    ws.Shapes("Button1").TextFrame
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	assertType := func(expr, want string) {
		t.Helper()
		if got, ok := analyzer.resolveDocumentExpressionTypeAt(doc, expr, len(source)); !ok || got != want {
			t.Fatalf("%s = %q, %v, want %s", expr, got, ok, want)
		}
	}

	assertType(`fso.OpenTextFile("hoge.txt")`, "Scripting.TextStream")
	assertType(`ts.ReadLine`, "String")
	assertType(`Application.Workbooks.Open("Sample.xlsx")`, "Excel.Workbook")
	assertType(`wb.Worksheets(1).Range("A1")`, "Excel.Range")
	assertType(`wb.Sheets("Sheet1")`, "Excel.Worksheet")
	assertType(`ws.ListObjects("Table1").DataBodyRange`, "Excel.Range")
	assertType(`ws.PivotTables("Pivot1").PivotFields("Name")`, "Excel.PivotField")
	assertType(`ws.Shapes("Button1").TextFrame`, "Excel.TextFrame")

	line := `    ts.Read`
	items, err := analyzer.Completions(doc, Position{Line: 8, Character: utf16Len(line)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "ReadLine") {
		t.Fatalf("ts.Read should complete TextStream.ReadLine: %+v", items)
	}
}

func TestHoverUsesUTF16PositionsAfterJapaneseText(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := "Option Explicit\nSub Test()\n    Debug.Print \"日本語\" & Range(\"A1\").Value\nEnd Sub\n"
	line := `    Debug.Print "日本語" & Range("A1").Value`
	character := utf16Len(line[:strings.Index(line, "Range")+len("Ra")])
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	hover, err := analyzer.Hover(doc, Position{Line: 2, Character: character}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Excel.Range") {
		t.Fatalf("unexpected hover: %+v", hover)
	}
}

func TestHoverAndCompletionsResolveBuiltInCollection(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Private Sub Earlier(ByVal result As Boolean)
End Sub

Sub Test()
    Dim result As Collection
    Set result = New Collection
    result.Co
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	hoverLine := `    Set result = New Collection`
	hover, err := analyzer.Hover(doc, Position{Line: 6, Character: utf16Len(hoverLine[:strings.Index(hoverLine, "result")+3])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "VBA.Collection") {
		t.Fatalf("unexpected Collection hover: %+v", hover)
	}
	if strings.Contains(hover.Contents, "Boolean") {
		t.Fatalf("Collection hover should not use earlier Boolean declaration: %+v", hover)
	}

	completionLine := `    result.Co`
	items, err := analyzer.Completions(doc, Position{Line: 7, Character: utf16Len(completionLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Count") {
		t.Fatalf("Collection.Count completion missing: %+v", items)
	}
}

func TestHoverFormatsMemberSignaturesAndSources(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.Add "a", 1
    Dim ws As Worksheet
    ws.Range("A1").Value = 1
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	dictLine := `    Set dict = CreateObject("Scripting.Dictionary")`
	hover, err := analyzer.Hover(doc, Position{Line: 3, Character: utf16Len(dictLine[:strings.Index(dictLine, "dict")+2])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "dict As Scripting.Dictionary") || !strings.Contains(hover.Contents, "Source: inferred from CreateObject") {
		t.Fatalf("unexpected dict hover: %+v", hover)
	}

	addLine := `    dict.Add "a", 1`
	hover, err = analyzer.Hover(doc, Position{Line: 4, Character: utf16Len(addLine[:strings.Index(addLine, "Add")+2])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Scripting.Dictionary.Add(Key As Variant, Item As Variant) As void") || !strings.Contains(hover.Contents, "Source: built-in Scripting object model DB") {
		t.Fatalf("unexpected Dictionary.Add hover: %+v", hover)
	}

	rangeLine := `    ws.Range("A1").Value = 1`
	hover, err = analyzer.Hover(doc, Position{Line: 6, Character: utf16Len(rangeLine[:strings.Index(rangeLine, "Range")+3])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Excel.Worksheet.Range(Cell1 As Variant, Optional Cell2 As Variant) As Excel.Range") {
		t.Fatalf("unexpected Worksheet.Range hover: %+v", hover)
	}
}

func TestCompletionsReturnMemberAndGlobalCandidates(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := "Option Explicit\nSub Test()\n    Worksheets(\"Input\").Ra\nEnd Sub\n"
	memberLine := `    Worksheets("Input").Ra`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(memberLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Range") {
		t.Fatalf("Range completion missing: %+v", items)
	}
	rangeCompletion, _ := findCompletion(items, "Range")
	if rangeCompletion.Detail != "Excel.Worksheet.Range(Cell1 As Variant, Optional Cell2 As Variant) As Excel.Range" {
		t.Fatalf("Range completion detail = %q", rangeCompletion.Detail)
	}

	fontSource := "Option Explicit\nSub Test()\n    Range(\"A1\").Font.Co\nEnd Sub\n"
	fontLine := `    Range("A1").Font.Co`
	fontDoc := Document{Path: filepath.Join(t.TempDir(), "Formatting.bas"), Source: fontSource}
	items, err = analyzer.Completions(fontDoc, Position{Line: 2, Character: utf16Len(fontLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Color") {
		t.Fatalf("Font.Color completion missing: %+v", items)
	}

	globalDoc := Document{Path: filepath.Join(t.TempDir(), "Globals.bas"), Source: "Option Explicit\nSub Test()\n    xlU\nEnd Sub\n"}
	items, err = analyzer.Completions(globalDoc, Position{Line: 2, Character: utf16Len("    xlU")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "xlUp") {
		t.Fatalf("xlUp completion missing: %+v", items)
	}
	layoutDoc := Document{Path: filepath.Join(t.TempDir(), "Layout.bas"), Source: "Option Explicit\nSub Test()\n    xlLand\nEnd Sub\n"}
	items, err = analyzer.Completions(layoutDoc, Position{Line: 2, Character: utf16Len("    xlLand")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "xlLandscape") {
		t.Fatalf("xlLandscape completion missing: %+v", items)
	}
}

func TestWithBlockHoverAndCompletionsUseActiveReceiverType(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub Test()
    Dim ws As Worksheet
    With ws.Range("A1")
        .Va
        With .Font
            .Bo
        End With
    End With
End Sub
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}

	withStartLine := `    With ws.Ra`
	items, err := analyzer.Completions(doc, Position{Line: 3, Character: utf16Len(withStartLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Range") {
		t.Fatalf("With receiver expression should complete Worksheet.Range: %+v", items)
	}

	valueLine := `        .Va`
	items, err = analyzer.Completions(doc, Position{Line: 4, Character: utf16Len(valueLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Value") {
		t.Fatalf("With Range should complete Range.Value: %+v", items)
	}
	if hasCompletion(items, "Bold") {
		t.Fatalf("outer With Range should not complete Font.Bold directly: %+v", items)
	}

	hoverLine := `        With .Font`
	hover, err := analyzer.Hover(doc, Position{Line: 5, Character: utf16Len(hoverLine[:strings.Index(hoverLine, "Font")+2])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Excel.Range.Font As Excel.Font") {
		t.Fatalf("unexpected With .Font hover: %+v", hover)
	}

	boldLine := `            .Bo`
	items, err = analyzer.Completions(doc, Position{Line: 6, Character: utf16Len(boldLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Bold") {
		t.Fatalf("nested With Font should complete Font.Bold: %+v", items)
	}
}

func TestCompletionsReturnTypeCandidatesInDeclarationContexts(t *testing.T) {
	root := t.TempDir()
	classDir := filepath.Join(root, "src", "classes")
	if err := os.MkdirAll(classDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(classDir, "MyService.cls"), []byte(`VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "MyService"
Option Explicit
`), 0o644); err != nil {
		t.Fatal(err)
	}

	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	doc := Document{
		Path:   filepath.Join(root, "src", "modules", "Main.bas"),
		Source: "Option Explicit\nSub Test()\n    Dim ws As Wo\nEnd Sub\n",
	}
	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("    Dim ws As Wo")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Workbook") {
		t.Fatalf("Workbook type alias completion missing: %+v", items)
	}
	if hasCompletion(items, "xlWorksheet") || hasCompletion(items, "ThisWorkbook") {
		t.Fatalf("type context should not include constants or globals: %+v", items)
	}
	workbook, ok := findCompletion(items, "Workbook")
	if !ok || workbook.ReplaceRange == nil || workbook.ReplaceRange.Start.Character != utf16Len("    Dim ws As ") {
		t.Fatalf("Workbook should replace only typed type prefix: %+v", workbook)
	}

	doc.Source = "Option Explicit\nSub Test()\n    Dim value As Str\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("    Dim value As Str")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "String") {
		t.Fatalf("String built-in type completion missing: %+v", items)
	}

	doc.Source = "Option Explicit\nSub Test()\n    Set dict = New Di\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("    Set dict = New Di")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Dictionary") {
		t.Fatalf("Dictionary alias completion missing after New: %+v", items)
	}

	doc.Source = "Option Explicit\nSub Test()\n    Dim service As My\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("    Dim service As My")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "MyService") {
		t.Fatalf("class module type completion missing: %+v", items)
	}
}

func TestCompletionsReturnProgIDsInsideCreateObjectString(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas")}

	for _, tc := range []struct {
		name       string
		line       string
		wantInsert string
		wantStart  int
	}{
		{
			name:       "inside paren string",
			line:       `    Set dict = CreateObject("`,
			wantInsert: "Scripting.Dictionary",
			wantStart:  utf16Len(`    Set dict = CreateObject("`),
		},
		{
			name:       "inside paren named string",
			line:       `    Set dict = CreateObject(Class:="`,
			wantInsert: "Scripting.Dictionary",
			wantStart:  utf16Len(`    Set dict = CreateObject(Class:="`),
		},
		{
			name:       "inside parenless string",
			line:       `    Set dict = CreateObject "`,
			wantInsert: "Scripting.Dictionary",
			wantStart:  utf16Len(`    Set dict = CreateObject "`),
		},
		{
			name:       "at argument start",
			line:       `    Set dict = CreateObject(`,
			wantInsert: `"Scripting.Dictionary"`,
			wantStart:  utf16Len(`    Set dict = CreateObject(`),
		},
		{
			name:       "at named argument start",
			line:       `    Set dict = CreateObject(Class:=`,
			wantInsert: `"Scripting.Dictionary"`,
			wantStart:  utf16Len(`    Set dict = CreateObject(Class:=`),
		},
	} {
		t.Run(tc.name, func(t *testing.T) {
			doc.Source = "Option Explicit\nSub Test()\n" + tc.line + "\nEnd Sub\n"
			items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(tc.line)}, nil)
			if err != nil {
				t.Fatal(err)
			}
			item, ok := findCompletion(items, "Scripting.Dictionary")
			if !ok {
				t.Fatalf("Scripting.Dictionary ProgID completion missing: %+v", items)
			}
			if item.Detail != "Scripting.Dictionary - version-independent ProgID" {
				t.Fatalf("ProgID detail = %q, want resolved type", item.Detail)
			}
			if item.SortText != "1:scripting.dictionary" {
				t.Fatalf("ProgID sort text = %q, want version-independent priority", item.SortText)
			}
			if item.InsertText != tc.wantInsert {
				t.Fatalf("ProgID insert text = %q, want %q", item.InsertText, tc.wantInsert)
			}
			if item.ReplaceRange == nil || item.ReplaceRange.Start.Character != tc.wantStart || item.ReplaceRange.End.Character != utf16Len(tc.line) {
				t.Fatalf("ProgID replace range = %+v, want %d-%d", item.ReplaceRange, tc.wantStart, utf16Len(tc.line))
			}
		})
	}

	line := `    Set dict = CreateObject("`
	doc.Source = "Option Explicit\nSub Test()\n" + line + "\nEnd Sub\n"
	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(line)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	for _, want := range []string{"ADODB.Connection", "ADODB.Recordset", "Excel.Application"} {
		item, ok := findCompletion(items, want)
		if !ok {
			t.Fatalf("%s ProgID completion missing: %+v", want, items)
		}
		wantDetail := want + " - version-independent ProgID"
		if item.Detail != wantDetail {
			t.Fatalf("%s ProgID detail = %q, want resolved type", want, item.Detail)
		}
	}

	otherString := `    Debug.Print "xlU`
	doc.Source = "Option Explicit\nSub Test()\n" + otherString + "\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(otherString)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(items) != 0 {
		t.Fatalf("non-CreateObject strings should not return completions: %+v", items)
	}
}

func TestProgIDCompletionClassifiesVersionedNames(t *testing.T) {
	if got := progIDVersionKind("Excel.Application"); got != "version-independent" {
		t.Fatalf("Excel.Application kind = %q", got)
	}
	if got := progIDVersionKind("Excel.Application.16"); got != "versioned" {
		t.Fatalf("Excel.Application.16 kind = %q", got)
	}
	if got := progIDVersionKind("ADODB.Connection.6.0"); got != "versioned" {
		t.Fatalf("ADODB.Connection.6.0 kind = %q", got)
	}
	if got := progIDVersionKind("Forms.CommandButton.1"); got != "versioned" {
		t.Fatalf("Forms.CommandButton.1 kind = %q", got)
	}
	if got := progIDSortText("Excel.Application"); got != "1:excel.application" {
		t.Fatalf("Excel.Application sort text = %q", got)
	}
	if got := progIDSortText("Excel.Application.16"); got != "2:excel.application.16" {
		t.Fatalf("Excel.Application.16 sort text = %q", got)
	}
}

func TestCompletionsReturnSetObjectInitializersAndVBAIsFunctions(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim target As Object
    Set target = N
    Set target = No
    Set target = Get
    If IsObject(
    If Is
End Sub
`,
	}

	newLine := `    Set target = N`
	items, err := analyzer.Completions(doc, Position{Line: 3, Character: utf16Len(newLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	newItem, ok := findCompletion(items, "New")
	if !ok || !newItem.Snippet || !strings.Contains(newItem.InsertText, "New ${1:Collection}") {
		t.Fatalf("New snippet completion missing after Set RHS: %+v", items)
	}
	if !hasCompletion(items, "Nothing") {
		t.Fatalf("Nothing completion missing after Set RHS: %+v", items)
	}

	nothingLine := `    Set target = No`
	items, err = analyzer.Completions(doc, Position{Line: 4, Character: utf16Len(nothingLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Nothing") {
		t.Fatalf("Nothing completion missing after Set RHS prefix No: %+v", items)
	}

	getObjectLine := `    Set target = Get`
	items, err = analyzer.Completions(doc, Position{Line: 5, Character: utf16Len(getObjectLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "GetObject") {
		t.Fatalf("GetObject completion missing after Set RHS: %+v", items)
	}

	isLine := `    If Is`
	items, err = analyzer.Completions(doc, Position{Line: 7, Character: utf16Len(isLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	for _, want := range []string{"IsObject", "IsNull", "IsNumeric", "IsDate"} {
		if !hasCompletion(items, want) {
			t.Fatalf("%s completion missing in condition context: %+v", want, items)
		}
	}

	helpLine := `    If IsObject(`
	help, err := analyzer.SignatureHelp(doc, Position{Line: 6, Character: utf16Len(helpLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "VBA.Global.IsObject(Identifier As Variant) As Boolean") {
		t.Fatalf("IsObject signature help = %+v", help)
	}
}

func TestCompletionsReturnExpandedVBAStandardLibraryFunctionsAndConstants(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Debug.Print For
    Debug.Print Date
    Debug.Print vbCr
    Debug.Print vbObject
    Debug.Print DateDiff(
End Sub
`,
	}

	formatLine := `    Debug.Print For`
	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(formatLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	for _, want := range []string{"Format", "FormatCurrency", "FormatDateTime", "FormatNumber", "FormatPercent"} {
		if !hasCompletion(items, want) {
			t.Fatalf("%s completion missing for expanded VBA globals: %+v", want, items)
		}
	}

	dateLine := `    Debug.Print Date`
	items, err = analyzer.Completions(doc, Position{Line: 3, Character: utf16Len(dateLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	for _, want := range []string{"DateAdd", "DateDiff", "DatePart", "DateValue"} {
		if !hasCompletion(items, want) {
			t.Fatalf("%s completion missing for expanded VBA globals: %+v", want, items)
		}
	}

	crLine := `    Debug.Print vbCr`
	items, err = analyzer.Completions(doc, Position{Line: 4, Character: utf16Len(crLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "vbCrLf") {
		t.Fatalf("vbCrLf constant completion missing: %+v", items)
	}

	objectLine := `    Debug.Print vbObject`
	items, err = analyzer.Completions(doc, Position{Line: 5, Character: utf16Len(objectLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "vbObjectError") {
		t.Fatalf("vbObjectError constant completion missing: %+v", items)
	}

	helpLine := `    Debug.Print DateDiff(`
	help, err := analyzer.SignatureHelp(doc, Position{Line: 6, Character: utf16Len(helpLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "VBA.Global.DateDiff(Interval As String, Date1 As Variant, Date2 As Variant") {
		t.Fatalf("DateDiff signature help = %+v", help)
	}
}

func TestCompletionsReturnModuleProcedureCandidates(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	utilsPath := filepath.Join(moduleDir, "Utils.bas")
	if err := os.WriteFile(utilsPath, []byte(`Attribute VB_Name = "Utils"
Option Explicit
Public Function BuildName() As String
End Function
Private Function HiddenName() As String
End Function
Sub RunDefault()
End Sub
`), 0o644); err != nil {
		t.Fatal(err)
	}

	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	doc := Document{
		Path:   filepath.Join(moduleDir, "Main.bas"),
		Source: "Option Explicit\nSub Test()\n    Utils.Bu\nEnd Sub\n",
	}
	line := `    Utils.Bu`
	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(line)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "BuildName") {
		t.Fatalf("Utils.BuildName completion missing: %+v", items)
	}
	if hasCompletion(items, "HiddenName") {
		t.Fatalf("private module member should not be completed: %+v", items)
	}

	openUtils := Document{
		URI:    "file:///C:/work/src/modules/Utils.bas",
		Path:   utilsPath,
		Source: "Attribute VB_Name = \"Utils\"\nOption Explicit\nPublic Function UnsavedName() As String\nEnd Function\n",
	}
	doc.Source = "Option Explicit\nSub Test()\n    Utils.Un\nEnd Sub\n"
	line = `    Utils.Un`
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(line)}, []Document{openUtils})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "UnsavedName") {
		t.Fatalf("open document module member completion missing: %+v", items)
	}
	if hasCompletion(items, "BuildName") {
		t.Fatalf("stale filesystem module member should be hidden while open document exists: %+v", items)
	}
}

func TestCompletionsRespectCallAndSetRHSContexts(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	classDir := filepath.Join(root, "src", "classes")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(classDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(moduleDir, "Helpers.bas"), []byte(`Attribute VB_Name = "Helpers"
Option Explicit
Public Sub RunReport()
End Sub
Private Sub HiddenReport()
End Sub
Public Function BuildWorkbook() As Workbook
End Function
Public Function BuildName() As String
End Function
Public Const PUBLIC_VALUE As Long = 1
`), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(classDir, "ReportService.cls"), []byte(`VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "ReportService"
Option Explicit
`), 0o644); err != nil {
		t.Fatal(err)
	}

	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	doc := Document{
		Path:   filepath.Join(moduleDir, "Main.bas"),
		Source: "Option Explicit\nSub Test()\n    Call Ru\n    Set ws = Th\n    Set service = Re\nEnd Sub\n",
	}

	callLine := `    Call Ru`
	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len(callLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "RunReport") {
		t.Fatalf("Call context should include public Sub: %+v", items)
	}
	if hasCompletion(items, "HiddenReport") || hasCompletion(items, "PUBLIC_VALUE") || hasCompletion(items, "ThisWorkbook") {
		t.Fatalf("Call context should exclude private/non-callable/global candidates: %+v", items)
	}

	setWorkbookLine := `    Set ws = Th`
	items, err = analyzer.Completions(doc, Position{Line: 3, Character: utf16Len(setWorkbookLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "ThisWorkbook") {
		t.Fatalf("Set RHS context should include object globals: %+v", items)
	}
	if hasCompletion(items, "xlUp") || hasCompletion(items, "String") || hasCompletion(items, "PUBLIC_VALUE") || hasCompletion(items, "BuildName") {
		t.Fatalf("Set RHS context should exclude constants, primitive types, and scalar functions: %+v", items)
	}

	setServiceLine := `    Set service = Re`
	items, err = analyzer.Completions(doc, Position{Line: 4, Character: utf16Len(setServiceLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "ReportService") {
		t.Fatalf("Set RHS context should include class modules: %+v", items)
	}
}

func TestCompletionsRespectValueRHSContext(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(moduleDir, "Helpers.bas"), []byte(`Attribute VB_Name = "Helpers"
Option Explicit
Public Sub RunReport()
End Sub
Public Function BuildName() As String
End Function
Public Function BuildWorkbook() As Workbook
End Function
Public Const PUBLIC_VALUE As Long = 1
`), 0o644); err != nil {
		t.Fatal(err)
	}

	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	doc := Document{
		Path: filepath.Join(moduleDir, "Main.bas"),
		Source: `Option Explicit
Private Const MODULE_VALUE As Long = 2
Sub Test()
    Dim localValue As Long
    Dim value As Variant
    value = xl
    value = Bu
    value = PU
    value = local
    Range("A1").Value = xl
End Sub
`,
	}

	constLine := `    value = xl`
	items, err := analyzer.Completions(doc, Position{Line: 5, Character: utf16Len(constLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "xlUp") {
		t.Fatalf("value RHS context should include constants: %+v", items)
	}
	if hasCompletion(items, "Dim") || hasCompletion(items, "Workbook") {
		t.Fatalf("value RHS context should exclude snippets and type-only candidates: %+v", items)
	}

	funcLine := `    value = Bu`
	items, err = analyzer.Completions(doc, Position{Line: 6, Character: utf16Len(funcLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "BuildName") || !hasCompletion(items, "BuildWorkbook") {
		t.Fatalf("value RHS context should include value-returning functions: %+v", items)
	}
	if hasCompletion(items, "RunReport") {
		t.Fatalf("value RHS context should exclude Sub procedures: %+v", items)
	}

	publicConstLine := `    value = PU`
	items, err = analyzer.Completions(doc, Position{Line: 7, Character: utf16Len(publicConstLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "PUBLIC_VALUE") {
		t.Fatalf("value RHS context should include visible constants: %+v", items)
	}

	localLine := `    value = local`
	items, err = analyzer.Completions(doc, Position{Line: 8, Character: utf16Len(localLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "localValue") {
		t.Fatalf("value RHS context should include current procedure locals: %+v", items)
	}

	propertyLine := `    Range("A1").Value = xl`
	items, err = analyzer.Completions(doc, Position{Line: 9, Character: utf16Len(propertyLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "xlUp") {
		t.Fatalf("value RHS context should support property assignment targets: %+v", items)
	}
}

func TestCompletionsRespectConditionContexts(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(moduleDir, "Helpers.bas"), []byte(`Attribute VB_Name = "Helpers"
Option Explicit
Public Function BuildReady() As Boolean
End Function
Public Const PUBLIC_FLAG As Boolean = True
`), 0o644); err != nil {
		t.Fatal(err)
	}

	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	doc := Document{
		Path: filepath.Join(moduleDir, "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim localFlag As Boolean
    If PU
    If local
    Do While Bu
    If localFlag = PU
End Sub
`,
	}

	publicFlagLine := `    If PU`
	items, err := analyzer.Completions(doc, Position{Line: 3, Character: utf16Len(publicFlagLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "PUBLIC_FLAG") {
		t.Fatalf("condition context should include constants: %+v", items)
	}
	if hasCompletion(items, "Dim") || hasCompletion(items, "String") {
		t.Fatalf("condition context should exclude snippets and type-only candidates: %+v", items)
	}

	localLine := `    If local`
	items, err = analyzer.Completions(doc, Position{Line: 4, Character: utf16Len(localLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "localFlag") {
		t.Fatalf("condition context should include current procedure locals: %+v", items)
	}

	functionLine := `    Do While Bu`
	items, err = analyzer.Completions(doc, Position{Line: 5, Character: utf16Len(functionLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "BuildReady") {
		t.Fatalf("condition context should include value-returning functions: %+v", items)
	}

	comparisonLine := `    If localFlag = PU`
	items, err = analyzer.Completions(doc, Position{Line: 6, Character: utf16Len(comparisonLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "PUBLIC_FLAG") {
		t.Fatalf("condition context should complete after comparison operators: %+v", items)
	}
}

func TestCompletionsReturnControlFlowSnippetsAndForEachValues(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(moduleDir, "Helpers.bas"), []byte(`Attribute VB_Name = "Helpers"
Option Explicit
Public Function BuildItems() As Collection
End Function
`), 0o644); err != nil {
		t.Fatal(err)
	}

	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	doc := Document{
		Path: filepath.Join(moduleDir, "Main.bas"),
		Source: `Option Explicit
Sub Test()
    Dim items As Collection
    I
    For Each item In Bu
    For Each item In items
End Sub
`,
	}

	snippetLine := `    I`
	items, err := analyzer.Completions(doc, Position{Line: 3, Character: utf16Len(snippetLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "If Then") || !hasCompletion(items, "If Else") {
		t.Fatalf("procedure statement context should include If snippets: %+v", items)
	}

	functionLine := `    For Each item In Bu`
	items, err = analyzer.Completions(doc, Position{Line: 4, Character: utf16Len(functionLine)}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "BuildItems") {
		t.Fatalf("For Each In context should include value-returning functions: %+v", items)
	}
	if hasCompletion(items, "For Each") || hasCompletion(items, "Collection") {
		t.Fatalf("For Each In context should exclude snippets and type-only candidates: %+v", items)
	}

	localLine := `    For Each item In items`
	items, err = analyzer.Completions(doc, Position{Line: 5, Character: utf16Len(localLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "items") {
		t.Fatalf("For Each In context should include local collection variables: %+v", items)
	}
}

func TestCompletionsHidePrivateSymbolsFromOtherModules(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(moduleDir, "Utils.bas"), []byte(`Attribute VB_Name = "Utils"
Option Explicit
Private Const SECRET_VALUE As Long = 1
Public Const PUBLIC_VALUE As Long = 2
`), 0o644); err != nil {
		t.Fatal(err)
	}

	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	doc := Document{
		Path:   filepath.Join(moduleDir, "Main.bas"),
		Source: "Option Explicit\nSub Test()\n    SE\nEnd Sub\n",
	}
	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("    SE")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hasCompletion(items, "SECRET_VALUE") {
		t.Fatalf("private const from another module should not be completed: %+v", items)
	}

	doc.Source = "Option Explicit\nSub Test()\n    PU\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("    PU")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "PUBLIC_VALUE") {
		t.Fatalf("public const from another module should be completed: %+v", items)
	}

	doc.Source = "Option Explicit\nPrivate Const SECRET_VALUE As Long = 1\nSub Test()\n    SE\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 3, Character: utf16Len("    SE")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "SECRET_VALUE") {
		t.Fatalf("private const from the same document should remain available: %+v", items)
	}
}

func TestCompletionsHideLocalsFromOtherProcedures(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Private Const MODULE_SECRET As Long = 1

Sub First()
    Dim firstLocal As Long
    fi
End Sub

Sub Second()
    Dim secondLocal As Long
    se
End Sub
`,
	}

	items, err := analyzer.Completions(doc, Position{Line: 5, Character: utf16Len("    fi")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "firstLocal") {
		t.Fatalf("current procedure local should be completed: %+v", items)
	}
	if hasCompletion(items, "secondLocal") {
		t.Fatalf("other procedure local should not be completed: %+v", items)
	}

	items, err = analyzer.Completions(doc, Position{Line: 10, Character: utf16Len("    se")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "secondLocal") {
		t.Fatalf("current procedure local should be completed: %+v", items)
	}
	if hasCompletion(items, "firstLocal") {
		t.Fatalf("other procedure local should not be completed: %+v", items)
	}

	doc.Source = strings.Replace(doc.Source, "    fi", "    MO", 1)
	items, err = analyzer.Completions(doc, Position{Line: 5, Character: utf16Len("    MO")}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "MODULE_SECRET") {
		t.Fatalf("same module private const should remain available: %+v", items)
	}
}

func TestCompletionsReturnModuleDeclarationSnippets(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit

Pu
Public Sub Existing()
End Sub
`,
	}

	items, err := analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("Pu")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	publicSub, ok := findCompletion(items, "Public Sub")
	if !ok {
		t.Fatalf("Public Sub completion missing: %+v", items)
	}
	if !publicSub.Snippet || !strings.Contains(publicSub.InsertText, "End Sub") {
		t.Fatalf("Public Sub should be a procedure snippet: %+v", publicSub)
	}
	if !hasCompletion(items, "Public Function") {
		t.Fatalf("Public Function completion missing: %+v", items)
	}
	doc.Source = "Option Explicit\n\nPublic S\nPublic Sub Existing()\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("Public S")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	publicSub, ok = findCompletion(items, "Public Sub")
	if !ok {
		t.Fatalf("Public Sub completion missing for multi-word prefix: %+v", items)
	}
	if publicSub.ReplaceRange == nil || publicSub.ReplaceRange.Start.Character != 0 || publicSub.ReplaceRange.End.Character != utf16Len("Public S") {
		t.Fatalf("Public Sub should replace the typed declaration prefix: %+v", publicSub.ReplaceRange)
	}

	doc.Source = ""
	items, err = analyzer.Completions(doc, Position{Line: 0, Character: 0}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Option Explicit") {
		t.Fatalf("empty module should offer Option Explicit: %+v", items)
	}

	doc.Source = "Option Explicit"
	items, err = analyzer.Completions(doc, Position{Line: 0, Character: utf16Len("Option Explicit")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hasCompletion(items, "Option Explicit") {
		t.Fatalf("completed Option Explicit should not be offered again: %+v", items)
	}

	doc.Source = "Option Explicit\n"
	items, err = analyzer.Completions(doc, Position{Line: 1, Character: 0}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(items) != 0 {
		t.Fatalf("blank line after Option Explicit should not offer module snippets: %+v", items)
	}
	if hasCompletion(items, "Option Explicit") {
		t.Fatalf("line after Option Explicit should not offer Option Explicit again: %+v", items)
	}

	doc.Source = "Option Explicit\n\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: 0}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(items) != 0 {
		t.Fatalf("blank module line after existing content should not offer module snippets: %+v", items)
	}

	doc.Source = "Option Explicit\nSub Existing()\n    Pu\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("    Pu")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hasCompletion(items, "Public Sub") {
		t.Fatalf("module-level declaration snippets should not appear inside procedures: %+v", items)
	}

	doc.Source = "Option Explicit\nSub Existing()\n    Di\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("    Di")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Dim") {
		t.Fatalf("procedure Dim snippet should appear inside procedures: %+v", items)
	}
	dimSnippet, ok := findCompletion(items, "Dim")
	if !ok || !dimSnippet.Snippet || !strings.Contains(dimSnippet.InsertText, "As ${2:Variant}") {
		t.Fatalf("Dim should be a local declaration snippet: %+v", dimSnippet)
	}

	doc.Source = "Option Explicit\nSub Existing()\n    Se\nEnd Sub\n"
	items, err = analyzer.Completions(doc, Position{Line: 2, Character: utf16Len("    Se")}, nil)
	if err != nil {
		t.Fatal(err)
	}
	setSnippet, ok := findCompletion(items, "Set")
	if !ok || !setSnippet.Snippet || !strings.Contains(setSnippet.InsertText, "Set ${1:target} = ${2:expression}") {
		t.Fatalf("Set should be an object assignment snippet: %+v", setSnippet)
	}
}

func TestHoverUsesConstantMetadata(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	line := "    Debug.Print xlLandscape"
	doc := Document{Path: filepath.Join(t.TempDir(), "Constants.bas"), Source: "Option Explicit\nSub Test()\n" + line + "\nEnd Sub\n"}

	hover, err := analyzer.Hover(doc, Position{Line: 2, Character: utf16Len(line[:strings.Index(line, "xlLandscape")+3])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "XlPageOrientation") {
		t.Fatalf("unexpected constant hover: %+v", hover)
	}
}

func TestUserFormControlsResolveForHoverCompletionAndDefinition(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} CustomerForm
   Begin MSForms.TextBox txtName
   End
End
Attribute VB_Name = "CustomerForm"
Option Explicit
Private Sub UserForm_Initialize()
    Me.txtName.Text = "Alice"
    Me.Controls("txtName").Text = "Bob"
End Sub
`
	doc := Document{
		URI:        "file:///C:/work/src/forms/CustomerForm.frm",
		Path:       filepath.Join(t.TempDir(), "CustomerForm.frm"),
		ModuleKind: "form",
		Source:     source,
	}

	hoverLine := `    Me.txtName.Text = "Alice"`
	hover, err := analyzer.Hover(doc, Position{Line: 8, Character: utf16Len(hoverLine[:strings.Index(hoverLine, "txtName")+3])}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "MSForms.TextBox") || !strings.Contains(hover.Contents, "Source: UserForm control") {
		t.Fatalf("unexpected hover: %+v", hover)
	}

	controlLine := `    Me.Controls("txtName").Te`
	items, err := analyzer.Completions(doc, Position{Line: 9, Character: utf16Len(controlLine)}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasCompletion(items, "Text") {
		t.Fatalf("Text completion missing: %+v", items)
	}

	defs, err := analyzer.Definition(doc, Position{Line: 8, Character: utf16Len(`    Me.txtN`)}, []Document{doc}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(defs) == 0 || defs[0].Range.Start.Line != 2 {
		t.Fatalf("control definition = %+v, want declaration on .frm Begin line", defs)
	}
}

func TestUserFormControlsResolveFromSidecarCodeBehind(t *testing.T) {
	root := t.TempDir()
	formsDir := filepath.Join(root, "src", "forms")
	codeDir := filepath.Join(formsDir, "code")
	if err := os.MkdirAll(codeDir, 0o755); err != nil {
		t.Fatal(err)
	}
	frm := `VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} CustomerForm
   Begin MSForms.TextBox txtName
   End
End
Attribute VB_Name = "CustomerForm"
`
	if err := os.WriteFile(filepath.Join(formsDir, "CustomerForm.frm"), []byte(frm), 0o644); err != nil {
		t.Fatal(err)
	}
	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	doc := Document{
		Path:       filepath.Join(codeDir, "CustomerForm.bas"),
		ModuleKind: "form",
		Source:     "Option Explicit\nPrivate Sub UserForm_Initialize()\n    Me.txtName.Text = \"Alice\"\nEnd Sub\n",
	}
	line := `    Me.txtName.Text = "Alice"`
	hover, err := analyzer.Hover(doc, Position{Line: 2, Character: utf16Len(line[:strings.Index(line, "txtName")+3])}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "MSForms.TextBox") {
		t.Fatalf("unexpected sidecar hover: %+v", hover)
	}
}

func TestReferencesFindOpenDocumentOccurrencesAndCanSkipDeclaration(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Sub RunReport()
    RunReport
End Sub
`
	doc := Document{
		URI:        "file:///C:/work/src/modules/Main.bas",
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     source,
	}
	pos := Position{Line: 1, Character: utf16Len("Public Sub Run")}

	withDecl, err := analyzer.References(doc, pos, []Document{doc}, true, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(withDecl) != 2 {
		t.Fatalf("references with declaration = %d, want 2: %+v", len(withDecl), withDecl)
	}
	withoutDecl, err := analyzer.References(doc, pos, []Document{doc}, false, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(withoutDecl) != 1 || withoutDecl[0].Range.Start.Line != 2 {
		t.Fatalf("references without declaration = %+v, want only call line", withoutDecl)
	}
}

func TestDefinitionAndReferencesPreferCurrentProcedureLocal(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub First()
    Dim value As Long
    value = 1
End Sub

Sub Second()
    Dim value As Long
    value = 2
End Sub
`
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     source,
	}
	pos := Position{Line: 3, Character: utf16Len("    val")}

	defs, err := analyzer.Definition(doc, pos, []Document{doc}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(defs) != 1 || defs[0].Range.Start.Line != 2 {
		t.Fatalf("definition = %+v, want First.value declaration only", defs)
	}

	withDecl, err := analyzer.References(doc, pos, []Document{doc}, true, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(withDecl) != 2 || withDecl[0].Range.Start.Line != 2 || withDecl[1].Range.Start.Line != 3 {
		t.Fatalf("local references with declaration = %+v, want First declaration and assignment only", withDecl)
	}

	withoutDecl, err := analyzer.References(doc, pos, []Document{doc}, false, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(withoutDecl) != 1 || withoutDecl[0].Range.Start.Line != 3 {
		t.Fatalf("local references without declaration = %+v, want First assignment only", withoutDecl)
	}
}

func TestDefinitionAndReferencesResolveCurrentProcedureParameter(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub First(ByVal value As Long)
    value = value + 1
End Sub

Sub Second(ByVal value As Long)
    value = value + 2
End Sub
`
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     source,
	}
	pos := Position{Line: 2, Character: utf16Len("    val")}

	defs, err := analyzer.Definition(doc, pos, []Document{doc}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(defs) != 1 || defs[0].Range.Start.Line != 1 {
		t.Fatalf("parameter definition = %+v, want First.value parameter only", defs)
	}

	withDecl, err := analyzer.References(doc, pos, []Document{doc}, true, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(withDecl) != 3 || withDecl[0].Range.Start.Line != 1 || withDecl[1].Range.Start.Line != 2 || withDecl[2].Range.Start.Line != 2 {
		t.Fatalf("parameter references with declaration = %+v, want First parameter and body references only", withDecl)
	}

	withoutDecl, err := analyzer.References(doc, pos, []Document{doc}, false, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(withoutDecl) != 2 || withoutDecl[0].Range.Start.Line != 2 || withoutDecl[1].Range.Start.Line != 2 {
		t.Fatalf("parameter references without declaration = %+v, want First body references only", withoutDecl)
	}
}

func TestGenericWorksheetMemberDoesNotResolveDocumentProperty(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Property Get LastRow() As Long
    LastRow = Me.UsedRange(Me.UsedRange.CountLarge).Row
End Property

Public Sub Hoge(ByRef TargetSheet As Worksheet)
    Debug.Print TargetSheet.LastRow
    With TargetSheet
        Debug.Print .LastRow
    End With
End Sub

Public Sub ValidDocumentAccess()
    Debug.Print Me.LastRow
End Sub
`
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Sheet1.bas"),
		ModuleKind: "document",
		Source:     source,
	}
	invalidLine := `    Debug.Print TargetSheet.LastRow`
	invalidPos := Position{Line: lineIndex(source, invalidLine), Character: utf16Len(invalidLine[:strings.Index(invalidLine, "LastRow")+3])}

	defs, err := analyzer.Definition(doc, invalidPos, []Document{doc}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(defs) != 0 {
		t.Fatalf("generic Worksheet member definition = %+v, want none", defs)
	}
	hover, err := analyzer.Hover(doc, invalidPos, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover != nil {
		t.Fatalf("generic Worksheet member hover = %+v, want none", hover)
	}
	refs, err := analyzer.References(doc, invalidPos, []Document{doc}, true, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(refs) != 0 {
		t.Fatalf("generic Worksheet member references = %+v, want none", refs)
	}
	if _, err := analyzer.PrepareRename(doc, invalidPos, []Document{doc}); err == nil {
		t.Fatal("PrepareRename unexpectedly accepted generic Worksheet member")
	}
	withInvalidLine := `        Debug.Print .LastRow`
	withInvalidPos := Position{Line: lineIndex(source, withInvalidLine), Character: utf16Len(withInvalidLine[:strings.Index(withInvalidLine, "LastRow")+3])}
	if typ, ok := analyzer.withBlockTypeAt(doc, withInvalidPos, byteOffsetForPosition(doc.Source, withInvalidPos)); !ok || typ != "Worksheet" {
		t.Fatalf("With TargetSheet type = %q, %v; want Worksheet", typ, ok)
	}
	if !analyzer.unresolvedExternalMemberReference(doc, withInvalidPos, "LastRow") {
		t.Fatal("With TargetSheet.LastRow should be recognized as an unresolved external member")
	}
	defs, err = analyzer.Definition(doc, withInvalidPos, []Document{doc}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(defs) != 0 {
		t.Fatalf("With generic Worksheet member definition = %+v, want none", defs)
	}
	hover, err = analyzer.Hover(doc, withInvalidPos, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover != nil {
		t.Fatalf("With generic Worksheet member hover = %+v, want none", hover)
	}

	validLine := `    Debug.Print Me.LastRow`
	validPos := Position{Line: lineIndex(source, validLine), Character: utf16Len(validLine[:strings.Index(validLine, "LastRow")+3])}
	defs, err = analyzer.Definition(doc, validPos, []Document{doc}, nil)
	if err != nil {
		t.Fatal(err)
	}
	if len(defs) != 1 || defs[0].Range.Start.Line != 1 {
		t.Fatalf("Me.LastRow definition = %+v, want document property", defs)
	}
}

func TestHoverUsesCurrentProcedureParameterSymbol(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Sub First(value)
    Debug.Print value
End Sub

Sub Second(value As String)
    Debug.Print value
End Sub
`
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     source,
	}
	line := `    Debug.Print value`
	hover, err := analyzer.Hover(doc, Position{Line: 2, Character: utf16Len(line[:strings.Index(line, "value")+3])}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "value") {
		t.Fatalf("parameter hover missing: %+v", hover)
	}
	if strings.Contains(hover.Contents, "String") {
		t.Fatalf("parameter hover should not use another procedure parameter: %+v", hover)
	}
}

func TestSemanticTokensCoverDeclarationsBuiltinsMembersAndUTF16(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
' 日本語コメント
Public Type Customer
    Name As String
End Type
Public Enum Status
    StatusReady = 1
End Enum
Public Sub Run(ByVal value As String)
    Dim ws As Worksheet
    Set ws = Worksheets("Input")
    Debug.Print value, xlLandscape
    ws.Range("A1").Value = 1
End Sub
`
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     source,
	}
	tokens, err := analyzer.SemanticTokens(doc, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}

	if !hasSemanticToken(tokens, SemanticTokenFunction, "Run", source) {
		t.Fatalf("function token for Run missing: %+v", tokens)
	}
	if !hasSemanticToken(tokens, SemanticTokenParameter, "value", source) {
		t.Fatalf("parameter token for value missing: %+v", tokens)
	}
	if !hasSemanticToken(tokens, SemanticTokenClass, "Worksheet", source) {
		t.Fatalf("default-library class token for Worksheet missing: %+v", tokens)
	}
	if !hasSemanticToken(tokens, SemanticTokenFunction, "Debug", source) && !hasSemanticToken(tokens, SemanticTokenMethod, "Print", source) {
		t.Fatalf("VBA global function/member token missing: %+v", tokens)
	}
	if !hasSemanticToken(tokens, SemanticTokenEnumMember, "xlLandscape", source) {
		t.Fatalf("enum member token for xlLandscape missing: %+v", tokens)
	}
	if !hasSemanticToken(tokens, SemanticTokenProperty, "Value", source) {
		t.Fatalf("member property token for Value missing: %+v", tokens)
	}
	commentLine := lineIndex(source, "' 日本語コメント")
	if !hasSemanticTokenAtLine(tokens, SemanticTokenComment, commentLine) {
		t.Fatalf("comment token after Japanese text missing: %+v", tokens)
	}
}

func TestSemanticTokensContextReturnsCanceledBeforeAnalysis(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.DocumentSymbolsFunc = func(Document, DocumentSymbolLoader) ([]Symbol, error) {
		t.Fatal("document symbols should not be requested for a canceled semantic-token generation")
		return nil, nil
	}
	ctx, cancel := context.WithCancel(context.Background())
	cancel()
	_, err := analyzer.SemanticTokensContext(ctx, Document{
		Path:   filepath.Join(t.TempDir(), "Main.bas"),
		Source: "Option Explicit\nSub Run()\nEnd Sub\n",
	}, nil)
	if !errors.Is(err, context.Canceled) {
		t.Fatalf("SemanticTokensContext error = %v, want context.Canceled", err)
	}
}

func TestWorkspaceSymbolsQueryKeepsLegacyProviderForNonContextCalls(t *testing.T) {
	legacyCalled := false
	contextCalled := false
	analyzer := Analyzer{
		WorkspaceSymbolQueryFunc: func(_ []Document, _ WorkspaceSymbolQuery) ([]Symbol, error) {
			legacyCalled = true
			return []Symbol{{Name: "legacy"}}, nil
		},
		WorkspaceSymbolQueryContextFunc: func(context.Context, []Document, WorkspaceSymbolQuery) ([]Symbol, error) {
			contextCalled = true
			return []Symbol{{Name: "context"}}, nil
		},
	}
	symbols, err := analyzer.WorkspaceSymbolsQuery(nil, WorkspaceSymbolQuery{Text: "target"})
	if err != nil {
		t.Fatal(err)
	}
	if !legacyCalled || contextCalled || len(symbols) != 1 || symbols[0].Name != "legacy" {
		t.Fatalf("provider dispatch = (legacy=%t, context=%t, symbols=%+v)", legacyCalled, contextCalled, symbols)
	}
}

func TestWorkspaceSymbolsContextReturnsCanceledAfterContextProvider(t *testing.T) {
	ctx, cancel := context.WithCancel(context.Background())
	analyzer := Analyzer{
		WorkspaceSymbolQueryContextFunc: func(context.Context, []Document, WorkspaceSymbolQuery) ([]Symbol, error) {
			cancel()
			return []Symbol{{Name: "late"}}, nil
		},
	}
	symbols, err := analyzer.WorkspaceSymbolsContext(ctx, nil, "target")
	if !errors.Is(err, context.Canceled) {
		t.Fatalf("WorkspaceSymbolsContext error = %v, want context.Canceled", err)
	}
	if len(symbols) != 1 || symbols[0].Name != "late" {
		t.Fatalf("WorkspaceSymbolsContext symbols = %+v, want the provider result", symbols)
	}
}

func TestSemanticTokensContextCancelsWorkspaceSymbolProvider(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	providerStarted := make(chan struct{})
	analyzer.WorkspaceSymbolQueryContextFunc = func(ctx context.Context, _ []Document, _ WorkspaceSymbolQuery) ([]Symbol, error) {
		close(providerStarted)
		<-ctx.Done()
		return nil, ctx.Err()
	}
	doc := Document{
		Path:   filepath.Join(t.TempDir(), "Main.bas"),
		Source: "Option Explicit\nSub Run()\nEnd Sub\n",
	}
	ctx, cancel := context.WithCancel(context.Background())
	done := make(chan error, 1)
	go func() {
		_, err := analyzer.SemanticTokensContext(ctx, doc, []Document{doc})
		done <- err
	}()
	<-providerStarted
	cancel()
	select {
	case err := <-done:
		if !errors.Is(err, context.Canceled) {
			t.Fatalf("SemanticTokensContext error = %v, want context.Canceled", err)
		}
	case <-time.After(5 * time.Second):
		t.Fatal("semantic token workspace provider did not observe cancellation")
	}
}

func TestSemanticTokensCoverParameterUsesAndProjectTypeReferences(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Type Customer
    Name As String
End Type

Public Sub PrintCustomer(ByVal record As Customer)
    Debug.Print record.Name
    Call Format(customer:=record)
    LogCustomer record
    Debug.Print CalculateScore(record)
End Sub

Public Sub Other()
    Dim customer As String
    Dim LogCustomer As String
    Dim service As New CustomerService
    Debug.Print customer
    LogCustomer = "local"
End Sub

Public Sub LogCustomer(ByVal record As Customer)
End Sub

Private Function CalculateScore(ByVal record As Customer) As Long
    CalculateScore = Len(record.Name)
End Function
`
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     source,
	}
	classDoc := Document{
		Path:       filepath.Join(filepath.Dir(doc.Path), "CustomerService.cls"),
		ModuleKind: "class",
		Source:     "VERSION 1.0 CLASS\nAttribute VB_Name = \"CustomerService\"\n",
	}
	tokens, err := analyzer.SemanticTokens(doc, []Document{doc, classDoc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasSemanticTokenAt(tokens, SemanticTokenParameter, "record", source, lineIndex(source, "Debug.Print record.Name")) {
		t.Fatalf("parameter use should receive a parameter token: %+v", tokens)
	}
	if !hasSemanticTokenAt(tokens, SemanticTokenType, "Customer", source, lineIndex(source, "PrintCustomer(ByVal")) {
		t.Fatalf("project type reference should receive a type token: %+v", tokens)
	}
	if !hasSemanticTokenAt(tokens, SemanticTokenClass, "CustomerService", source, lineIndex(source, "Dim service As New CustomerService")) {
		t.Fatalf("As New class reference should receive a class token: %+v", tokens)
	}
	if hasSemanticTokenAt(tokens, SemanticTokenParameter, "customer", source, lineIndex(source, "Call Format(customer:=record)")) {
		t.Fatalf("named argument must not receive a parameter token: %+v", tokens)
	}
	if hasSemanticTokenAt(tokens, SemanticTokenParameter, "customer", source, lineIndex(source, "Public Sub Other()")+2) {
		t.Fatalf("local variable in another procedure must not receive a parameter token: %+v", tokens)
	}
	if !hasSemanticTokenAt(tokens, SemanticTokenFunction, "LogCustomer", source, lineIndex(source, "    LogCustomer record")) {
		t.Fatalf("bare Sub call should receive a function token: %+v", tokens)
	}
	if !hasSemanticTokenAt(tokens, SemanticTokenFunction, "CalculateScore", source, lineIndex(source, "Debug.Print CalculateScore")) {
		t.Fatalf("Function call in an expression should receive a function token: %+v", tokens)
	}
	if hasSemanticTokenAt(tokens, SemanticTokenFunction, "LogCustomer", source, lineIndex(source, "    LogCustomer = \"local\"")) {
		t.Fatalf("local variable must not receive a function token: %+v", tokens)
	}
	if hasSemanticTokenAt(tokens, SemanticTokenFunction, "CalculateScore", source, lineIndex(source, "CalculateScore = Len(record.Name)")) {
		t.Fatalf("Function result assignment must not receive a function token: %+v", tokens)
	}
}

func TestSemanticTokensKeepPropertyParametersScopedToAccessor(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Private value As String

Public Property Get Foo() As String
    Debug.Print value
    Foo = value
End Property

Public Property Let Foo(ByVal value As String)
    Debug.Print value
End Property
`
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     source,
	}

	tokens, err := analyzer.SemanticTokens(doc, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	getterLine := lineIndex(source, "Public Property Get Foo") + 1
	setterLine := lineIndex(source, "Public Property Let Foo") + 1
	if hasSemanticTokenAt(tokens, SemanticTokenParameter, "value", source, getterLine) {
		t.Fatalf("Property Let parameter leaked into Property Get tokens: %+v", tokens)
	}
	if !hasSemanticTokenAt(tokens, SemanticTokenParameter, "value", source, setterLine) {
		t.Fatalf("Property Let parameter use should receive a parameter token: %+v", tokens)
	}
}

func TestSemanticTokensCoverUserFormControlsAndMalformedSource(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `VERSION 5.00
Begin VB.Form UserForm1
   Caption = "UserForm1"
   Begin MSForms.TextBox txtName
      Left = 12
   End
End
Attribute VB_Name = "UserForm1"
Private Sub UserForm_Initialize()
    Me.txtName.Text = "ready"
End Sub
`
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "UserForm1.frm"),
		ModuleKind: "form",
		Source:     source,
	}
	tokens, err := analyzer.SemanticTokens(doc, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if !hasSemanticToken(tokens, SemanticTokenVariable, "txtName", source) {
		t.Fatalf("UserForm control token missing: %+v", tokens)
	}
	if !hasSemanticToken(tokens, SemanticTokenEvent, "Initialize", source) && !hasSemanticToken(tokens, SemanticTokenFunction, "UserForm_Initialize", source) {
		t.Fatalf("UserForm event/function token missing: %+v", tokens)
	}

	malformed := doc
	malformed.Source = "Public Sub Broken(\n    Debug.Print \"unterminated\n"
	if _, err := analyzer.SemanticTokens(malformed, []Document{malformed}); err != nil {
		t.Fatalf("semantic tokens should be best-effort on malformed source: %v", err)
	}
}

func TestSemanticTokensTolerateNilDatabaseForMemberTokens(t *testing.T) {
	analyzer := Analyzer{}
	source := `Option Explicit
Public Sub Run()
    Range("A1").Font.Color = 1
End Sub
`
	doc := Document{
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     source,
	}

	if _, err := analyzer.SemanticTokens(doc, []Document{doc}); err != nil {
		t.Fatalf("semantic tokens should tolerate nil database: %v", err)
	}
}

func TestSemanticTokensRetrieveSymbolsOncePerRequest(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Sub Run(ByVal value As String)
    Dim ws As Worksheet
    Set ws = Worksheets("Input")
    Debug.Print value
    ws.Range("A1").Value = 1
End Sub
`
	doc := Document{
		URI:        "file:///project/Main.bas",
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     source,
		Version:    1,
	}
	var documentCalls, workspaceCalls int
	analyzer.DocumentSymbolsFunc = func(_ Document, load DocumentSymbolLoader) ([]Symbol, error) {
		documentCalls++
		return load()
	}
	analyzer.WorkspaceSymbolsFunc = func(_ []Document, _ string) ([]Symbol, error) {
		workspaceCalls++
		return nil, nil
	}

	tokens, err := analyzer.SemanticTokens(doc, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if documentCalls != 1 || workspaceCalls != 1 {
		t.Fatalf("symbol retrievals = document:%d workspace:%d, want 1 each", documentCalls, workspaceCalls)
	}
	if !hasSemanticTokenAt(tokens, SemanticTokenParameter, "value", source, lineIndex(source, "Debug.Print value")) {
		t.Fatalf("parameter token missing after symbol reuse: %+v", tokens)
	}
	if !hasSemanticTokenAt(tokens, SemanticTokenProperty, "Value", source, lineIndex(source, "ws.Range")) {
		t.Fatalf("member token missing after symbol reuse: %+v", tokens)
	}
}

func TestSemanticTokensDoNotMutateWorkspaceSymbolProviderSlice(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		URI:        "file:///project/Main.bas",
		Path:       filepath.Join(t.TempDir(), "Main.bas"),
		ModuleKind: "standard",
		Source:     "Option Explicit\nPublic Sub Run()\nEnd Sub\n",
	}
	workspaceSymbols := []Symbol{
		{Name: "Current", Kind: "sub", File: doc.URI},
		{Name: "External", Kind: "sub", File: "file:///project/Other.bas"},
	}
	want := append([]Symbol(nil), workspaceSymbols...)
	analyzer.WorkspaceSymbolsFunc = func(_ []Document, _ string) ([]Symbol, error) {
		return workspaceSymbols, nil
	}

	if _, err := analyzer.SemanticTokens(doc, []Document{doc}); err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(workspaceSymbols, want) {
		t.Fatalf("workspace symbol provider slice mutated:\ngot  %+v\nwant %+v", workspaceSymbols, want)
	}
}

func TestSameSemanticDocumentComparesURIExactly(t *testing.T) {
	analyzer := Analyzer{}
	upper := Document{URI: "file:///project/Foo.bas"}
	lower := Document{URI: "file:///project/foo.bas"}

	if analyzer.sameSemanticDocument(upper, lower) {
		t.Fatal("case-distinct URIs should identify different semantic documents")
	}
	if !analyzer.sameSemanticDocument(upper, upper) {
		t.Fatal("identical URIs should identify the same semantic document")
	}
}

func TestSemanticTokensPreferUnsavedDocumentOverRelativeWorkspaceSymbol(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(moduleDir, "Main.bas")
	saved := `Option Explicit
Public Sub OldCall()
End Sub

Public Sub Run()
    OldCall
End Sub
`
	if err := os.WriteFile(path, []byte(saved), 0o644); err != nil {
		t.Fatal(err)
	}
	live := `Option Explicit
Public Sub Run()
    OldCall
End Sub
`
	analyzer := newTestAnalyzer(t)
	analyzer.RootDir = root
	doc := Document{
		URI:        "file:///live/Main.bas",
		Path:       path,
		ModuleKind: "standard",
		Source:     live,
		Version:    2,
	}

	tokens, err := analyzer.SemanticTokens(doc, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hasSemanticTokenAt(tokens, SemanticTokenFunction, "OldCall", live, lineIndex(live, "    OldCall")) {
		t.Fatalf("stale saved procedure colored an unresolved live-buffer call: %+v", tokens)
	}
}

func TestNormalizeSemanticTokensPreservesPriorityAndRemovesOverlap(t *testing.T) {
	rangeAt := func(start, end int) Range {
		return Range{Start: Position{Line: 1, Character: start}, End: Position{Line: 1, Character: end}}
	}
	tokens := []SemanticToken{
		{Range: rangeAt(0, 3), Type: SemanticTokenKeyword},
		{Range: rangeAt(0, 3), Type: SemanticTokenFunction},
		{Range: rangeAt(2, 5), Type: SemanticTokenVariable},
		{Range: rangeAt(6, 8), Type: SemanticTokenNumber},
	}

	got := normalizeSemanticTokens(tokens)
	if len(got) != 2 {
		t.Fatalf("normalized tokens = %+v, want 2 non-overlapping tokens", got)
	}
	if got[0].Type != SemanticTokenFunction || got[0].Range != rangeAt(0, 3) {
		t.Fatalf("first normalized token = %+v, want symbol priority winner", got[0])
	}
	if got[1].Type != SemanticTokenNumber || got[1].Range != rangeAt(6, 8) {
		t.Fatalf("second normalized token = %+v, want trailing token", got[1])
	}
}

func newTestAnalyzer(t *testing.T) Analyzer {
	t.Helper()
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	return Analyzer{RootDir: t.TempDir(), Config: config.Default(), DB: db}
}

func TestStatefulExcelCallArgumentDiagnostics(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim rng As Range
    Dim lateBound As Object
    rng.Find What:="safe", LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByRows, MatchByte:=False
    rng.Find "missing"
    rng.Find "placeholder", , xlValues, , xlByRows, , , False
    rng.Replace What:="safe", Replacement:="done", LookAt:=xlPart, SearchOrder:=xlByRows, MatchCase:=False, MatchByte:=False
    rng.Replace "old", "new", , xlByRows
    With rng
        .Find _
            What:="multi", _
            LookIn:=xlValues, _
            LookAt:=xlWhole, _
            SearchOrder:=xlByRows, _
            MatchByte:=False
    End With
    lateBound.Find "ignored"
End Sub
`,
	}
	diagnostics := analyzer.StatefulExcelCallArgumentDiagnostics(doc)
	if len(diagnostics) != 3 {
		t.Fatalf("VBA215 diagnostics = %+v, want three", diagnostics)
	}
	want := map[int]string{
		5: "Range.Find omits stateful argument(s): LookIn, LookAt, SearchOrder, MatchByte.",
		6: "Range.Find omits stateful argument(s): LookAt.",
		8: "Range.Replace omits stateful argument(s): LookAt, MatchCase, MatchByte.",
	}
	for _, diagnostic := range diagnostics {
		if diagnostic.Code != "VBA215" || diagnostic.Severity != "warning" || diagnostic.Message != want[diagnostic.Range.Start.Line] {
			t.Fatalf("unexpected VBA215 diagnostic: %+v; want lines/messages %#v", diagnostic, want)
		}
	}
}

func TestStatefulExcelCallArgumentDiagnosticsFindsNestedCallsWithoutProjectLookup(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	workspaceQueries := 0
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, _ WorkspaceSymbolQuery) ([]Symbol, error) {
		workspaceQueries++
		return nil, nil
	}
	diagnostics := analyzer.StatefulExcelCallArgumentDiagnostics(Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim rng As Range
    Consume(rng.Find("nested"))
End Sub
`,
	})
	if len(diagnostics) != 1 || diagnostics[0].Message != "Range.Find omits stateful argument(s): LookIn, LookAt, SearchOrder, MatchByte." {
		t.Fatalf("VBA215 nested diagnostics = %+v", diagnostics)
	}
	if workspaceQueries != 0 {
		t.Fatalf("workspace queries = %d, want none for non-candidate calls", workspaceQueries)
	}
}

func TestImplicitApproximateLookupDiagnostics(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Private Function Match(ByVal key As Variant, ByVal values As Variant, Optional ByVal mode As Variant) As Variant
End Function

Public Sub Run()
    Dim rng As Range
    Dim result As Variant
    Dim lateBound As Object
    result = WorksheetFunction.Match("key", rng)
    result = WorksheetFunction.VLookup("key", rng, 2)
    result = WorksheetFunction.HLookup("key", rng, 2)
    result = Application.Match("key", rng)
    result = Application.VLookup("key", rng, 2)
    result = Application.HLookup("key", rng, 2)
    result = Application.WorksheetFunction.Match("key", rng)
    result = WorksheetFunction.Match(Arg1:="key", Arg2:=rng)
    result = WorksheetFunction.VLookup("key", rng, 2, Arg4:=False)
    result = WorksheetFunction.HLookup("key", rng, 2, True)
    result = WorksheetFunction.Match("key", rng, 0)
    result = WorksheetFunction.VLookup("key", rng, 2, False)
    result = WorksheetFunction.HLookup("key", rng, 2, True)
    result = Lookup("key", rng)
    result = WorksheetFunction.XLookup("key", rng, rng)
    result = Match("key", rng)
    result = lateBound.Match("key", rng)
    Consume(WorksheetFunction.Match("nested", rng))
End Sub
`,
	}
	diagnostics := analyzer.ImplicitApproximateLookupDiagnostics(doc)
	if len(diagnostics) != 9 {
		t.Fatalf("VBA251 diagnostics = %+v, want nine", diagnostics)
	}
	for _, diagnostic := range diagnostics {
		if diagnostic.Range.Start.Line == 23 {
			t.Fatalf("project-local Match shadowing produced VBA251 diagnostic: %+v", diagnostic)
		}
	}
	for _, diagnostic := range diagnostics {
		if diagnostic.Code != "VBA251" || diagnostic.Severity != "warning" || diagnostic.Rule != "VBA251" || !strings.Contains(diagnostic.Message, "approximate matching") || !strings.Contains(diagnostic.Message, "explicit") {
			t.Fatalf("unexpected VBA251 diagnostic: %+v", diagnostic)
		}
	}
	if diagnostics[len(diagnostics)-1].Range.Start.Line != 25 {
		t.Fatalf("nested VBA251 range = %+v, want source line 26", diagnostics[len(diagnostics)-1].Range)
	}
}

func TestImplicitApproximateLookupDiagnosticsResolvesUnqualifiedExcelLookups(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, _ WorkspaceSymbolQuery) ([]Symbol, error) {
		return nil, nil
	}
	diagnostics := analyzer.ImplicitApproximateLookupDiagnostics(Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim rng As Range
    Dim result As Variant
    result = Match("key", rng)
    result = VLookup("key", rng, 2)
    result = HLookup("key", rng, 2)
End Sub
`,
	})
	if len(diagnostics) != 3 {
		t.Fatalf("unqualified VBA251 diagnostics = %+v, want three", diagnostics)
	}
	wantLines := map[int]bool{4: true, 5: true, 6: true}
	for _, diagnostic := range diagnostics {
		if !strings.Contains(diagnostic.Message, "Application.") {
			t.Fatalf("unqualified VBA251 diagnostic = %+v, want Application API", diagnostic)
		}
		if !wantLines[diagnostic.Range.Start.Line] {
			t.Fatalf("unqualified VBA251 diagnostic on unexpected line = %+v", diagnostic)
		}
		wantLines[diagnostic.Range.Start.Line] = false
	}
	for line, missing := range wantLines {
		if missing {
			t.Fatalf("unqualified VBA251 missed line %d: %+v", line, diagnostics)
		}
	}
}

func TestImplicitApproximateLookupDiagnosticsSkipsUnrelatedCalls(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	workspaceQueries := 0
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, _ WorkspaceSymbolQuery) ([]Symbol, error) {
		workspaceQueries++
		return nil, nil
	}
	diagnostics := analyzer.ImplicitApproximateLookupDiagnostics(Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Other("key", Range("A1:A2"))
End Sub
`,
	})
	if len(diagnostics) != 0 {
		t.Fatalf("unrelated calls produced VBA251 diagnostics: %+v", diagnostics)
	}
	if workspaceQueries != 0 {
		t.Fatalf("workspace queries = %d, want none for non-candidate calls", workspaceQueries)
	}
}

func TestImplicitApproximateLookupDiagnosticsSupportsMultilineAndMixedArguments(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	doc := Document{
		Path: filepath.Join(t.TempDir(), "Main.bas"),
		Source: `Option Explicit
Public Sub Run()
    Dim rng As Range
    Dim result As Variant
    result = WorksheetFunction.VLookup( _
        "key", _
        rng, _
        2)
    result = WorksheetFunction.Match("key", Arg2:=rng)
End Sub
`,
	}
	diagnostics := analyzer.ImplicitApproximateLookupDiagnostics(doc)
	if len(diagnostics) != 2 {
		t.Fatalf("multiline/mixed VBA251 diagnostics = %+v, want two", diagnostics)
	}
	if diagnostics[0].Range.Start.Line != 4 || diagnostics[0].Range.End.Line != 7 {
		t.Fatalf("multiline VBA251 range = %+v, want source lines 5-8", diagnostics[0].Range)
	}
}

func withRealtimeFindings(analyzer Analyzer, findings []RealtimeFinding) Analyzer {
	analyzer.RealtimeFindingsFunc = func(_ context.Context, _ string, _ config.Config, _ *vbaast.ParsedDocument, _ procedureir.DocumentIR, _ vbacfg.Document) ([]RealtimeFinding, error) {
		return append([]RealtimeFinding(nil), findings...), nil
	}
	return analyzer
}

func hasCompletion(items []Completion, label string) bool {
	_, ok := findCompletion(items, label)
	return ok
}

func findCompletion(items []Completion, label string) (Completion, bool) {
	for _, item := range items {
		if item.Label == label {
			return item, true
		}
	}
	return Completion{}, false
}

func hasSymbol(symbols []Symbol, name string) bool {
	for _, symbol := range symbols {
		if symbol.Name == name {
			return true
		}
	}
	return false
}

func runnableProcedureNames(procedures []RunnableProcedure) []string {
	out := make([]string, 0, len(procedures))
	for _, procedure := range procedures {
		out = append(out, procedure.Name+":"+procedure.Kind)
	}
	return out
}

func hasDiagnostic(diagnostics []Diagnostic, code string) bool {
	for _, diagnostic := range diagnostics {
		if diagnostic.Code == code {
			return true
		}
	}
	return false
}

func hasDiagnosticAtLine(diagnostics []Diagnostic, line int) bool {
	for _, diagnostic := range diagnostics {
		if diagnostic.Range.Start.Line == line {
			return true
		}
	}
	return false
}

func diagnosticsByCode(diagnostics []Diagnostic, code string) []Diagnostic {
	var out []Diagnostic
	for _, diagnostic := range diagnostics {
		if diagnostic.Code == code {
			out = append(out, diagnostic)
		}
	}
	return out
}

func hasDiagnosticMessage(diagnostics []Diagnostic, text string) bool {
	for _, diagnostic := range diagnostics {
		if strings.Contains(diagnostic.Message, text) {
			return true
		}
	}
	return false
}

func hasSemanticToken(tokens []SemanticToken, tokenType, text, source string) bool {
	for _, token := range tokens {
		if token.Type == tokenType && rangeText(source, token.Range) == text {
			return true
		}
	}
	return false
}

func hasSemanticTokenAtLine(tokens []SemanticToken, tokenType string, line int) bool {
	for _, token := range tokens {
		if token.Type == tokenType && token.Range.Start.Line == line {
			return true
		}
	}
	return false
}

func hasSemanticTokenAt(tokens []SemanticToken, tokenType, text, source string, line int) bool {
	for _, token := range tokens {
		if token.Type == tokenType && token.Range.Start.Line == line && rangeText(source, token.Range) == text {
			return true
		}
	}
	return false
}

func rangeText(source string, r Range) string {
	line := lineAt(source, r.Start.Line)
	start := byteIndexForUTF16(line, r.Start.Character)
	end := byteIndexForUTF16(line, r.End.Character)
	if start < 0 || end < start || end > len(line) {
		return ""
	}
	return line[start:end]
}

func lineIndex(source, contains string) int {
	for i, line := range normalizedLines(source) {
		if strings.Contains(line, contains) {
			return i
		}
	}
	return -1
}

func TestLocalTypeNameDiagnosticsResolveBuiltinsAndReportOnlyLocalUnknowns(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	source := `Option Explicit
Public Function Probe(ByVal input As Long) As Long
    Dim known As Long
    Dim value As DefinitelyNotARealType
    Dim first, second As AnotherMissingType
    Static staticKnown As Long
    Static staticValue As StaticMissingType
    Probe = input
End Function
`
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), ModuleKind: "standard", Source: source}
	diagnostics := analyzer.LocalTypeNameDiagnosticsContext(context.Background(), doc)
	if len(diagnostics) != 3 {
		t.Fatalf("local type diagnostics = %+v, want three unresolved names", diagnostics)
	}
	wantNames := []string{"DefinitelyNotARealType", "AnotherMissingType", "StaticMissingType"}
	for i, diagnostic := range diagnostics {
		if diagnostic.Code != "VBA229" || diagnostic.Severity != "error" {
			t.Fatalf("diagnostic %d = %+v, want VBA229 error", i, diagnostic)
		}
		if got := rangeText(source, diagnostic.Range); got != wantNames[i] {
			t.Fatalf("diagnostic %d range text = %q, want %q", i, got, wantNames[i])
		}
	}
	full := diagnosticsByCode(analyzer.Diagnostics(doc), "VBA229")
	if len(full) != 3 {
		t.Fatalf("full diagnostics = %+v, want three VBA229 findings", full)
	}
	compileEquivalent := diagnosticsByCode(analyzer.CompileEquivalentDiagnosticsContext(context.Background(), doc), "VBA229")
	if len(compileEquivalent) != 3 {
		t.Fatalf("compile-equivalent diagnostics = %+v, want three VBA229 findings", compileEquivalent)
	}
}

func TestLocalTypeNameDiagnosticsAcceptProjectClassSymbols(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode == WorkspaceSymbolQueryExact {
			switch strings.ToLower(query.Text) {
			case "worker":
				return []Symbol{{Name: "Worker", Kind: "module", Module: "Worker", ModuleKind: "class"}}, nil
			case "payload":
				return []Symbol{{Name: "Payload", Kind: "type", Module: "Types"}}, nil
			case "status":
				return []Symbol{{Name: "Status", Kind: "enum", Module: "Types"}}, nil
			}
		}
		if query.Mode == WorkspaceSymbolQueryQualified && strings.EqualFold(query.Text, "Types.Payload") {
			return []Symbol{{Name: "Payload", Kind: "type", Module: "Types"}}, nil
		}
		return nil, nil
	}
	if err := analyzer.DB.MergeJSON([]byte(`{"types":[{"name":"Vendor.Widget","library":"Vendor","kind":"class","source":"typelib","confidence":"generated"}]}`)); err != nil {
		t.Fatal(err)
	}
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nPublic Sub Probe()\n    Dim worker As Worker\n    Dim payload As Payload\n    Dim state As Status\n    Dim qualified As Types.Payload\n    Dim widget As Vendor.Widget\nEnd Sub\n"}
	if diagnostics := analyzer.LocalTypeNameDiagnosticsContext(context.Background(), doc); len(diagnostics) != 0 {
		t.Fatalf("project/TypeLib types should resolve: %+v", diagnostics)
	}
}

func TestLocalTypeNameDiagnosticsAcceptProjectObjectModules(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		if query.Mode != WorkspaceSymbolQueryExact {
			return nil, nil
		}
		switch strings.ToLower(query.Text) {
		case "calendarpicker":
			return []Symbol{{Name: "CalendarPicker", Kind: "module", Module: "CalendarPicker", ModuleKind: "form"}}, nil
		case "sheet1":
			return []Symbol{{Name: "Sheet1", Kind: "module", Module: "Sheet1", ModuleKind: "document"}}, nil
		default:
			return nil, nil
		}
	}
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nPublic Sub Probe()\n    Dim picker As CalendarPicker\n    Dim sheet As Sheet1\nEnd Sub\n"}
	if diagnostics := analyzer.LocalTypeNameDiagnosticsContext(context.Background(), doc); len(diagnostics) != 0 {
		t.Fatalf("project object-module types should resolve: %+v", diagnostics)
	}
}

func TestLocalTypeNameDiagnosticsRejectsQualifiedShortAlias(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	if err := analyzer.DB.MergeJSON([]byte(`{"types":[{"name":"Widget","kind":"class"}]}`)); err != nil {
		t.Fatal(err)
	}
	source := "Option Explicit\nPublic Sub Probe()\n    Dim value As MissingLibrary.Widget\nEnd Sub\n"
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), ModuleKind: "standard", Source: source}
	diagnostics := analyzer.LocalTypeNameDiagnosticsContext(context.Background(), doc)
	if len(diagnostics) != 1 || diagnostics[0].Code != "VBA229" || rangeText(source, diagnostics[0].Range) != "MissingLibrary.Widget" {
		t.Fatalf("qualified type diagnostics = %+v, want one exact qualified-name finding", diagnostics)
	}
}
