package intel

import (
	"context"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
	vbacfg "github.com/harumiWeb/xlflow/internal/vba/cfg"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

func TestIssue1022EditorReferenceCoverage(t *testing.T) {
	for _, covered := range []bool{false, true} {
		dir := t.TempDir()
		cfg := refmetadata.Write(t, dir, covered)
		loaded, err := semanticrefs.Load(dir, cfg)
		if err != nil {
			t.Fatal(err)
		}
		a := newTestAnalyzer(t)
		a.SourceOnly = true
		a.DB = loaded.DB
		a.ValueSymbols = loaded.Symbols
		doc := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: `Option Explicit
Public Sub Example()
    Dim x As Variant
    x = fmShowDropButtonAlways
    x = UndefinedConstXYZ
    Debug.Print AlsoUndefined
    y = 1
End Sub
`}
		got := diagnosticsByCode(a.Diagnostics(doc), "VB029")
		want := 1
		if covered {
			want = 4
		}
		if len(got) != want {
			t.Fatalf("covered=%t got=%+v want=%d", covered, got, want)
		}
		for _, d := range got {
			if d.Severity != "error" {
				t.Fatalf("severity=%+v", d)
			}
		}
	}
}

func TestIssue1022AnalyzerByteRangeProjectsToUTF16(t *testing.T) {
	a := newTestAnalyzer(t)
	a.SourceOnly = true
	line := "    Debug.Print \"日本語\", 未宣言"
	start := strings.Index(line, "未宣言")
	a.RealtimeFindingsFunc = func(context.Context, string, config.Config, *ast.ParsedDocument, procedureir.DocumentIR, vbacfg.Document) ([]RealtimeFinding, error) {
		return []RealtimeFinding{{Code: "VB029", Severity: "error", Line: 3, Column: start + 1, EndLine: 3, EndColumn: start + len("未宣言") + 1, Message: "range control"}}, nil
	}
	doc := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nPublic Sub Example()\n" + line + "\nEnd Sub\n"}
	got := diagnosticsByCode(a.Diagnostics(doc), "VB029")
	want := Range{Start: Position{Line: 2, Character: utf16Len(line[:start])}, End: Position{Line: 2, Character: utf16Len(line[:start+len("未宣言")])}}
	if len(got) != 1 || got[0].Range != want {
		t.Fatalf("range=%+v want=%+v", got, want)
	}
}

func TestIssue1022OpenProjectRecoveryAndSnapshotCompleteness(t *testing.T) {
	dir := t.TempDir()
	loaded, err := semanticrefs.Load(dir, refmetadata.Write(t, dir, true))
	if err != nil {
		t.Fatal(err)
	}
	a := newTestAnalyzer(t)
	a.SourceOnly, a.DB, a.ValueSymbols = true, loaded.DB, loaded.Symbols
	doc := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nPublic Sub Example()\nDebug.Print MissingRead\nEnd Sub\n"}
	bad := Document{Path: filepath.Join(a.RootDir, "Broken.bas"), ModuleKind: "standard", Source: "Option Explicit\nPublic Sub Broken(\n"}
	ref := procedureir.SymbolReference{Name: "MissingRead", Module: "Main", Caller: procedureir.ProcedureRef{QualifiedName: "Main.Example"}}
	for _, tc := range []struct {
		name string
		open []Document
		want procedureir.ResolutionStatus
	}{
		{"healthy", []Document{doc}, procedureir.ResolutionUndeclared},
		{"recovered sibling", []Document{doc, bad}, procedureir.ResolutionIncomplete},
	} {
		t.Run(tc.name, func(t *testing.T) {
			scoped := a.withRequestWorkspaceResolution(context.Background(), tc.open)
			if got := scoped.valueReferenceResolver().ResolveSymbol(ref).Status; got != tc.want {
				t.Fatalf("resolution=%s want=%s", got, tc.want)
			}
		})
	}
	a.WorkspaceSymbolsSnapshotFunc = func(open []Document) ([]Symbol, error) {
		return a.DocumentSymbolsContext(context.Background(), open[0])
	}
	scoped := a.withRequestWorkspaceResolution(context.Background(), []Document{doc})
	if got := scoped.valueReferenceResolver().ResolveSymbol(ref).Status; got != procedureir.ResolutionIncomplete {
		t.Fatalf("symbol-only callback cannot attest project completeness: %s", got)
	}
}

func TestIssue1022SemanticContextsAndExactRanges(t *testing.T) {
	dir := t.TempDir()
	semantic := refmetadata.Write(t, dir, true)
	loaded, err := semanticrefs.Load(dir, semantic)
	if err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name, source string
		want         []string
	}{
		{"project module qualifier", "Public Const Known As Long = 1\nPublic Sub Example()\n Debug.Print Main.Known\nEnd Sub", nil},
		{"computed goto labels", "Public Sub Example()\nDim selector As Long\nOn selector GoTo FirstLabel, SecondLabel\nFirstLabel:\nSecondLabel:\nEnd Sub", nil},
		{"computed gosub selector", "Public Sub Example()\nOn MissingSelector GoSub FirstLabel, SecondLabel\nFirstLabel:\nSecondLabel:\nEnd Sub", []string{"MissingSelector"}},
		{"function property constants", "Private Enum Choice\n FirstChoice = 1\nEnd Enum\nPrivate Function Value() As Long\n Value = FirstChoice\nEnd Function\nPrivate Property Get Item() As Long\n Item = Value\nEnd Property\nPublic Sub Example()\n Dim KnownExternal As Long\n KnownExternal = Item\n Debug.Print KnownExternal, vbCrLf, xlUp, fmShowDropButtonWhenAlways\nEnd Sub", nil},
		{"labels and named arguments", "Public Sub Consume(ByVal named As Long)\nEnd Sub\nPublic Sub Example()\nOn Error GoTo Failed\nCall Consume(named:=KnownExternal)\nFailed:\nResume Finished\nFinished:\nEnd Sub", nil},
		{"late bound suffix", "Public Sub Example()\nDim obj As Object\nDebug.Print obj.ArbitraryLateBoundMember\nEnd Sub", nil},
		{"calls versus reads", "Public Sub Example()\nDim values(2) As Long\nCall MissingProcedure()\nDebug.Print values(MissingIndex), MissingRead\nEnd Sub", []string{"MissingIndex", "MissingRead"}},
		{"conditions loops returns", "Public Function Example() As Long\nDim i As Long\nIf MissingCondition Then Debug.Print MissingArgument\nFor i = MissingStart To MissingEnd Step MissingStep\nNext i\nDo While MissingLoop\nLoop\nExample = MissingReturn\nEnd Function", []string{"MissingCondition", "MissingArgument", "MissingStart", "MissingEnd", "MissingStep", "MissingLoop", "MissingReturn"}},
		{"multiline unicode", "Public Sub Example()\nDim 日本語 As String\n日本語 = _\n  \"文字\" & 未宣言\nEnd Sub", []string{"未宣言"}},
	} {
		t.Run(tc.name, func(t *testing.T) {
			a := newTestAnalyzer(t)
			a.DB = loaded.DB
			a.ValueSymbols = loaded.Symbols
			a.SourceOnly = true
			doc := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\n" + tc.source + "\n"}
			got := diagnosticsByCode(a.Diagnostics(doc), "VB029")
			if len(got) != len(tc.want) {
				t.Fatalf("diagnostics=%+v want=%v", got, tc.want)
			}
			for i, d := range got {
				line := strings.Split(doc.Source, "\n")[d.Range.Start.Line]
				start := strings.Index(line, tc.want[i])
				if start < 0 {
					t.Fatalf("wrong line %q %+v", line, d)
				}
				if d.Range.Start.Character != utf16Len(line[:start]) || d.Range.End.Character != utf16Len(line[:start+len(tc.want[i])]) {
					t.Fatalf("range=%+v token=%s line=%s", d.Range, tc.want[i], line)
				}
			}
			ctx, cancel := context.WithCancel(context.Background())
			cancel()
			if got := a.DiagnosticsContext(ctx, doc); len(got) != 0 {
				t.Fatalf("canceled diagnostics=%+v", got)
			}
		})
	}
}

func TestIssue1022OptionExplicitWhitespace(t *testing.T) {
	dir := t.TempDir()
	loaded, err := semanticrefs.Load(dir, refmetadata.Write(t, dir, true))
	if err != nil {
		t.Fatal(err)
	}
	for _, option := range []string{"Option Explicit", "Option\tExplicit", "Option    Explicit"} {
		t.Run(option, func(t *testing.T) {
			a := newTestAnalyzer(t)
			a.SourceOnly, a.DB, a.ValueSymbols = true, loaded.DB, loaded.Symbols
			doc := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: option + "\nPublic Sub Example()\nDebug.Print MissingRead\nMissingWrite = 1\nFor MissingLoop = 1 To 2\nNext MissingLoop\nEnd Sub\n"}
			if got := diagnosticsByCode(a.Diagnostics(doc), "VB029"); len(got) != 3 {
				t.Fatalf("diagnostics=%+v", got)
			}
		})
	}
}

func TestIssue1022WorkspaceProcedureLocalsStayIsolated(t *testing.T) {
	dir := t.TempDir()
	loaded, err := semanticrefs.Load(dir, refmetadata.Write(t, dir, true))
	if err != nil {
		t.Fatal(err)
	}
	a := newTestAnalyzer(t)
	a.SourceOnly, a.DB, a.ValueSymbols = true, loaded.DB, loaded.Symbols
	main := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nPublic Sub Example()\nDebug.Print MissingRead, SharedValue\nEnd Sub\n"}
	helper := Document{Path: filepath.Join(a.RootDir, "Helper.bas"), ModuleKind: "standard", Source: "Option Explicit\nPublic Const SharedValue As Long = 1\nPublic Sub Example(ByVal MissingRead As Long)\nDim LocalOnly As Long\nDebug.Print MissingRead, LocalOnly\nEnd Sub\n"}
	scoped := a.withRequestWorkspaceResolution(context.Background(), []Document{main, helper})
	scoped.ValueResolver = scoped.valueReferenceResolver()
	for _, tc := range []struct {
		name string
		want procedureir.ResolutionStatus
	}{{"MissingRead", procedureir.ResolutionUndeclared}, {"LocalOnly", procedureir.ResolutionUndeclared}, {"SharedValue", procedureir.ResolutionMatched}} {
		ref := procedureir.SymbolReference{Name: tc.name, Module: "Main", Caller: procedureir.ProcedureRef{QualifiedName: "Main.Example"}}
		if got := scoped.valueReferenceResolver().ResolveSymbol(ref).Status; got != tc.want {
			t.Errorf("%s=%s want %s", tc.name, got, tc.want)
		}
	}
	if got := diagnosticsByCode(scoped.Diagnostics(main), "VB029"); len(got) != 1 || !strings.Contains(got[0].Message, "MissingRead") {
		t.Fatalf("main=%+v", got)
	}
	if got := diagnosticsByCode(scoped.Diagnostics(helper), "VB029"); len(got) != 0 {
		t.Fatalf("own locals=%+v", got)
	}
}

func TestIssue1022ReferenceCoverageInvalidatesFastDiagnosticCache(t *testing.T) {
	dir := t.TempDir()
	semantic := refmetadata.Write(t, dir, true)
	complete, err := semanticrefs.Load(dir, semantic)
	if err != nil {
		t.Fatal(err)
	}
	a := newTestAnalyzer(t)
	a.SourceOnly = true
	a.DB = complete.DB
	a.ValueSymbols = complete.Symbols
	doc := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nPublic Sub Example()\nDebug.Print MissingRead\nEnd Sub\n"}
	first := a.DiagnosticsRequestContext(context.Background(), DiagnosticRequest{Document: doc, Mode: DiagnosticModeFull})
	if got := diagnosticsByCode(first.Diagnostics, "VB029"); len(got) != 1 {
		t.Fatalf("complete=%+v", got)
	}
	semantic = refmetadata.Write(t, dir, false)
	partial, err := semanticrefs.Load(dir, semantic)
	if err != nil {
		t.Fatal(err)
	}
	a.ValueSymbols = partial.Symbols
	second := a.DiagnosticsRequestContext(context.Background(), DiagnosticRequest{Document: doc, Mode: DiagnosticModeFast, PreviousCache: first.Cache})
	if got := diagnosticsByCode(second.Diagnostics, "VB029"); len(got) != 0 {
		t.Fatalf("stale namespace result reused=%+v", got)
	}
}

func TestIssue1022FastDoesNotReplayProjectDependentVB029(t *testing.T) {
	dir := t.TempDir()
	loaded, err := semanticrefs.Load(dir, refmetadata.Write(t, dir, true))
	if err != nil {
		t.Fatal(err)
	}
	a := newTestAnalyzer(t)
	a.SourceOnly, a.DB, a.ValueSymbols = true, loaded.DB, loaded.Symbols
	doc := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nPublic Sub Example()\nDebug.Print MissingRead\nEnd Sub\n"}
	main, err := procedureir.BuildSource(procedureir.BuildOptions{Path: doc.Path}, []byte(doc.Source))
	if err != nil {
		t.Fatal(err)
	}
	a.ValueResolver = semanticrefs.Resolver(procedureir.BuildProjectResolver([]procedureir.DocumentIR{main}, nil, true), loaded.Symbols)
	first := a.DiagnosticsRequestContext(context.Background(), DiagnosticRequest{Document: doc, Mode: DiagnosticModeFull})
	if got := diagnosticsByCode(first.Diagnostics, "VB029"); len(got) != 1 {
		t.Fatalf("before=%+v", got)
	}
	helper, err := procedureir.BuildSource(procedureir.BuildOptions{Path: filepath.Join(a.RootDir, "Helper.bas")}, []byte("Option Explicit\nPublic Const MissingRead As Long = 1\n"))
	if err != nil {
		t.Fatal(err)
	}
	a.ValueResolver = semanticrefs.Resolver(procedureir.BuildProjectResolver([]procedureir.DocumentIR{main, helper}, nil, true), loaded.Symbols)
	fast := a.DiagnosticsRequestContext(context.Background(), DiagnosticRequest{Document: doc, Mode: DiagnosticModeFast, PreviousCache: first.Cache})
	if got := diagnosticsByCode(fast.Diagnostics, "VB029"); len(got) != 0 {
		t.Fatalf("stale project-dependent cache replay=%+v", got)
	}
	full := a.DiagnosticsRequestContext(context.Background(), DiagnosticRequest{Document: doc, Mode: DiagnosticModeFull})
	if got := diagnosticsByCode(full.Diagnostics, "VB029"); len(got) != 0 {
		t.Fatalf("new project full=%+v", got)
	}
	var cached []Diagnostic
	for _, proc := range first.Cache.Procedures {
		cached = append(cached, proc.Diagnostics...)
	}
	if got := diagnosticsByCode(cached, "VB029"); len(got) != 1 {
		t.Fatalf("immutable old cache lost its diagnostic: %+v", got)
	}
}

func TestIssue1022ConditionalReadsAndOptionExplicit(t *testing.T) {
	dir := t.TempDir()
	cfg := refmetadata.Write(t, dir, true)
	loaded, err := semanticrefs.Load(dir, cfg)
	if err != nil {
		t.Fatal(err)
	}
	a := newTestAnalyzer(t)
	a.SourceOnly = true
	a.ConditionalProjection = true
	a.DB = loaded.DB
	a.ValueSymbols = loaded.Symbols
	source := "Option Explicit\n#Const Feature = False\nPublic Sub Example()\n#If Feature Then\nDebug.Print HiddenMissing\n#Else\nDebug.Print ActiveMissing\n#End If\nEnd Sub\n"
	doc := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: source}
	if got := diagnosticsByCode(a.Diagnostics(doc), "VB029"); len(got) != 1 || !strings.Contains(got[0].Message, "ActiveMissing") {
		t.Fatalf("active branch=%+v", got)
	}
	doc.Source = strings.TrimPrefix(source, "Option Explicit\n")
	if got := diagnosticsByCode(a.Diagnostics(doc), "VB029"); len(got) != 0 {
		t.Fatalf("Option Explicit absent=%+v", got)
	}
}
