package intel

import (
	"context"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"runtime"
	"sort"
	"strings"
	"unicode"
	"unicode/utf16"
	"unicode/utf8"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/lint"
	staticrules "github.com/harumiWeb/xlflow/internal/staticanalysis/rules"
	"github.com/harumiWeb/xlflow/internal/suppression"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/analysisstats"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
	vbacfg "github.com/harumiWeb/xlflow/internal/vba/cfg"
	"github.com/harumiWeb/xlflow/internal/vba/constexpr"
	"github.com/harumiWeb/xlflow/internal/vba/doccomments"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/symbols"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

type DocumentSymbolLoader func() ([]Symbol, error)

type DocumentSymbolsFunc func(doc Document, load DocumentSymbolLoader) ([]Symbol, error)

type WorkspaceSymbolQueryMode string

const (
	WorkspaceSymbolQueryContains  WorkspaceSymbolQueryMode = "contains"
	WorkspaceSymbolQueryExact     WorkspaceSymbolQueryMode = "exact"
	WorkspaceSymbolQueryPrefix    WorkspaceSymbolQueryMode = "prefix"
	WorkspaceSymbolQueryQualified WorkspaceSymbolQueryMode = "qualified"
	WorkspaceSymbolQueryModule    WorkspaceSymbolQueryMode = "module"
	WorkspaceSymbolQueryKind      WorkspaceSymbolQueryMode = "kind"
)

var errWorkspaceSymbolsIncomplete = errors.New("workspace symbol scan incomplete")

// WorkspaceSymbolQuery lets workspace consumers state their lookup intent
// without changing the LSP workspace/symbol contains-search contract.
type WorkspaceSymbolQuery struct {
	Text string
	Mode WorkspaceSymbolQueryMode
	// Interactive marks queries issued by hover, definition, completion, or
	// signature help. The scope fields let the open-document overlay add only
	// locals from the document/procedure at the request position while the
	// workspace index supplies module-level declarations.
	Interactive  bool
	DocumentPath string
	Procedure    string
	// TypeNamespace preserves declarations independently of local value shadowing.
	TypeNamespace bool
	// RequestPosition identifies the editor position that selected Procedure.
	// Interactive providers use it to disambiguate procedures that share a
	// name, such as Property Get/Let/Set accessors.
	RequestPosition *Position
}

type WorkspaceSymbolQueryFunc func(open []Document, query WorkspaceSymbolQuery) ([]Symbol, error)
type WorkspaceSymbolQueryContextFunc func(context.Context, []Document, WorkspaceSymbolQuery) ([]Symbol, error)

// WorkspaceSymbolsSnapshotFunc returns one coherent symbol snapshot for a
// request. Diagnostics use it to avoid rebuilding and cloning the effective
// workspace symbol set for every call site.
type WorkspaceSymbolsSnapshotFunc func(open []Document) ([]Symbol, error)

type Analyzer struct {
	RootDir              string
	Config               config.Config
	DB                   *vbadb.DB
	ValueSymbols         *typedb.SymbolResolver
	ValueResolver        procedureir.Resolver
	valueProjectResolver procedureir.Resolver
	// ConditionalProjection opts production editor analysis into whole-source
	// conditional-compilation projection. Snapshotless structural callers keep
	// their raw-source behavior unless they opt in explicitly.
	ConditionalProjection bool
	// SourceOnly restricts this analyzer to caller-supplied documents. In
	// particular, form metadata and workspace symbols are resolved from the
	// provided source documents only; no configured source directories or form
	// sidecar files are read from the host filesystem.
	SourceOnly bool
	// ReadFormSource supplies a coherent request-owned Designer/FormSpec overlay.
	// It is used only by positive form queries, never diagnostic type inference.
	ReadFormSource     func(string) ([]byte, error)
	positiveFormLookup map[string]userforms.Control
	positiveLegacyForm *userforms.Form
	// VisibleConstants carries project-level Const/Enum names for callers that
	// already own a coherent workspace snapshot. File-local callers may leave
	// it nil; the shared checker then remains conservative.
	VisibleConstants map[string]bool
	// ConstantValues carries the immutable value-bearing project constants for
	// compile-equivalent declaration and array checks.
	ConstantValues    map[string]constexpr.Value
	formControlLookup map[string]userforms.Control
	formControlsKnown bool
	// Prepared with the existing revision-owned control lookup, never on a
	// diagnostic query holding that revision's tree lease.
	explicitFormPositiveName string
	// TypeDBResolutionIncomplete is true when the production type database
	// loaded with warnings. Type-dependent unresolved-name diagnostics must
	// fail closed until the generated TypeLib view is complete.
	TypeDBResolutionIncomplete      bool
	DocumentSymbolsFunc             DocumentSymbolsFunc
	WorkspaceSymbolsFunc            func(open []Document, query string) ([]Symbol, error)
	WorkspaceSymbolQueryFunc        WorkspaceSymbolQueryFunc
	WorkspaceSymbolQueryContextFunc WorkspaceSymbolQueryContextFunc
	WorkspaceSymbolsSnapshotFunc    WorkspaceSymbolsSnapshotFunc
	// WorkspaceUserDefinedTypes is an optional immutable project-wide index
	// used by ByRef compatibility checks. The caller must set
	// WorkspaceUserDefinedTypesComplete when the index covers the whole
	// request snapshot; incomplete indexes cannot prove a type mismatch.
	WorkspaceUserDefinedTypes         *WorkspaceUserDefinedTypeIndex
	WorkspaceUserDefinedTypesComplete bool
	// ProjectDefaultMembers contains source-authored VB_UserMemId=0 members
	// keyed by the folded project type name. ProjectDefaultTypes distinguishes
	// a known project class without a usable value-producing default member
	// from an unresolved external type.
	ProjectDefaultMembers map[string]vbadb.MemberInfo
	ProjectDefaultTypes   map[string]bool
	RealtimeFindingsFunc  RealtimeFindingsFunc
	// RealtimeFindingsDocumentFunc is the source-aware form of
	// RealtimeFindingsFunc. It receives the original document alongside the
	// projected parse view so source-level rules can inspect authored text.
	RealtimeFindingsDocumentFunc RealtimeFindingsDocumentFunc
	// QuickFixDiagnosticsFunc returns server-owned diagnostics from an accepted
	// Full generation for this exact open document revision. It must not start
	// analysis or use diagnostics supplied by a language client. Missing or stale
	// evidence withholds corrections that require analyzer-family proof.
	QuickFixDiagnosticsFunc func(Document) []Diagnostic
	visibleDeclarations     map[string]bool
	typeDeclarations        map[string]int
	objectTypeDeclarations  map[string]int
}

// RealtimeFinding is a protocol-neutral analyzer result that can be adapted by
// callers without making the VBA intelligence package depend on analyze.
type RealtimeFinding struct {
	Code          string
	Severity      string
	Line          int
	Column        int
	EndLine       int
	EndColumn     int
	Message       string
	DefaultMember *DefaultMemberDiagnosticContext
}

// RealtimeFindingsFunc supplies analyzer-family findings for an already parsed
// document. The LSP injects the source analyzer here; keeping it as a callback
// lets batch analysis reuse typed VBA call resolution without an import cycle.
type RealtimeFindingsFunc func(ctx context.Context, rootDir string, cfg config.Config, doc *ast.ParsedDocument, ir procedureir.DocumentIR, controlFlow vbacfg.Document) ([]RealtimeFinding, error)

// RealtimeFindingsDocumentFunc supplies analyzer-family findings with both
// the parsed analysis view and the original document source.
type RealtimeFindingsDocumentFunc func(ctx context.Context, rootDir string, cfg config.Config, doc *ast.ParsedDocument, ir procedureir.DocumentIR, controlFlow vbacfg.Document, sourceDocument Document) ([]RealtimeFinding, error)

type Document struct {
	URI                  string
	Path                 string
	Source               string
	ModuleKind           string
	Version              int32
	Snapshot             *AnalysisSnapshot
	ProjectConditionals  bool
	ConditionalConstants map[string]string
	conditionalSource    *conditionalSourceCache
}

type Position struct {
	Line      int
	Character int
}

type Range struct {
	Start Position
	End   Position
}

type Diagnostic struct {
	Code       string
	Severity   string
	Source     string
	Message    string
	Range      Range
	Rule       string
	Confidence string
	// DefaultMember classifies VBA253-VBA255 and default-member-owned VBA249
	// findings without exposing parser implementation details to adapters.
	DefaultMember *DefaultMemberDiagnosticContext
}

type Symbol struct {
	Name                string
	Kind                string
	Detail              string
	ReturnType          string
	IsArray             bool
	Parameters          []Parameter
	Documentation       doccomments.SymbolDocumentation
	DocStartLine        int
	File                string
	Module              string
	ModuleKind          string
	PredeclaredID       bool // The class module declares a default instance.
	Parent              string
	Visibility          string
	ConditionalBranches []procedureir.ConditionalBranch
	Range               Range
	Selection           Range
}

type Parameter struct {
	Name          string
	Type          string
	IsArray       bool
	Passing       string
	Optional      bool
	ParamArray    bool
	Documentation string
}

type Location struct {
	URI   string
	Path  string
	Range Range
}

type Hover struct {
	Contents string
	Range    Range
}

type Completion struct {
	Label         string
	Kind          string
	Detail        string
	Documentation string
	InsertText    string
	SortText      string
	Snippet       bool
	ReplaceRange  *Range
}

type CodeLensConfig struct {
	Enabled        bool
	RunProcedure   bool
	RunTests       bool
	UserFormEvents bool
}

type RunnableProcedure struct {
	URI           string
	Name          string
	ModuleName    string
	QualifiedName string
	Kind          string
	ModuleKind    string
	Line          int
	Character     int
}

type SignatureHelp struct {
	Signatures      []Signature
	ActiveSignature int
	ActiveParameter int
}

type Signature struct {
	Label              string
	Parameters         []Parameter
	Documentation      string
	DocumentationModel doccomments.SymbolDocumentation
	projectLocal       bool
	declare            bool
	declaringModule    string
	receiverType       string
	memberName         string
}

func (a Analyzer) Check() error {
	if a.DB == nil {
		return fmt.Errorf("VBA type database is not loaded")
	}
	// Project-scoped catalogs intentionally omit unreferenced libraries. Only
	// the unscoped runtime database uses this embedded-catalog health sentinel.
	if a.ValueSymbols == nil {
		if _, ok := a.DB.ResolveType("Excel.Application"); !ok {
			return fmt.Errorf("built-in type database is missing Excel.Application")
		}
	}
	parser, err := ast.NewParser()
	if err != nil {
		return err
	}
	parser.Close()
	return nil
}

func (a Analyzer) Diagnostics(doc Document) []Diagnostic {
	return a.DiagnosticsContext(context.Background(), doc)
}

func (a Analyzer) DiagnosticsContext(ctx context.Context, doc Document) []Diagnostic {
	return a.DiagnosticsRequestContext(ctx, DiagnosticRequest{Document: doc, Mode: DiagnosticModeFull}).Diagnostics
}

// CompileEquivalentDiagnosticsContext returns only diagnostics backed by a
// deterministic VBE compile rejection. It is used by batch preflight to
// project the same semantic findings that the LSP exposes, without importing
// the full editor diagnostic pipeline a second time.
func (a Analyzer) CompileEquivalentDiagnosticsContext(ctx context.Context, doc Document) []Diagnostic {
	return a.compileEquivalentDiagnosticsContext(ctx, doc, nil, false)
}

// CompileEquivalentDiagnosticsContextWithByRefDiagnostics projects compile-
// equivalent diagnostics using a ByRef result that was already computed for
// the same document revision. Batch analysis uses this entry point so the
// expensive project-local call resolution is shared with the normal ByRef
// diagnostic projection.
func (a Analyzer) CompileEquivalentDiagnosticsContextWithByRefDiagnostics(ctx context.Context, doc Document, byRefDiagnostics []Diagnostic) []Diagnostic {
	return a.compileEquivalentDiagnosticsContext(ctx, doc, byRefDiagnostics, true)
}

func (a Analyzer) compileEquivalentDiagnosticsContext(ctx context.Context, doc Document, byRefDiagnostics []Diagnostic, byRefDiagnosticsReady bool) []Diagnostic {
	if ctx.Err() != nil {
		return nil
	}
	doc = a.projectConditionalDocument(doc)
	var out []Diagnostic
	appendCompileEquivalent := func(diagnostics []Diagnostic) {
		for _, diagnostic := range diagnostics {
			if isCompileEquivalentDiagnostic(diagnostic.Code) {
				out = append(out, diagnostic)
			}
		}
	}
	var ir procedureir.DocumentIR
	parsed, closeParsed, irErr := parsedDocumentForDocumentContext(ctx, doc)
	if irErr == nil {
		defer closeParsed()
		ir, irErr = procedureIRForDocumentContext(ctx, doc, a.RootDir, parsed)
	}
	appendCompileEquivalent(a.argumentDiagnosticsContext(ctx, doc, ir))
	if byRefDiagnosticsReady {
		appendCompileEquivalent(byRefDiagnostics)
	} else {
		appendCompileEquivalent(a.ByRefArgumentDiagnosticsContext(ctx, doc))
	}
	appendCompileEquivalent(a.assignmentDiagnosticsContext(ctx, doc))
	appendCompileEquivalent(a.LocalTypeNameDiagnosticsContext(ctx, doc))
	// Control-flow legality is projected from the same procedure IR/CFG used
	// by lint. Batch analyze/preflight does not run the full lint adapter, so
	// build the shared artifacts here and retain the exact byte ranges.
	if controlFlowDiagnostics, ok := a.controlFlowDiagnosticsContext(ctx, doc); ok {
		out = append(out, controlFlowDiagnostics...)
	}
	// Const assignments and impossible fixed-array declaration bounds are
	// produced by the shared lint shape checker. Reuse that checker here so
	// callers asking specifically for compile-equivalent LSP diagnostics see
	// the same VB060/VB061 contracts as full diagnostics and batch analyze.
	if ctx.Err() != nil {
		return out
	}
	if irErr == nil {
		issues, issuesErr := (lint.Linter{RootDir: a.RootDir, Config: a.Config, ModuleKind: doc.ModuleKind, VisibleDeclarations: a.visibleDeclarations, ValueResolver: a.valueReferenceResolver()}).UndeclaredVariablesFromIRContext(ctx, doc.Path, doc.AnalysisSource(), ir)
		if issuesErr != nil {
			return nil
		}
		for _, issue := range issues {
			rangeAt := issueRange(doc.Source, issue.Line, issue.Column)
			if issue.EndLine > 0 && issue.EndColumn > 0 {
				rangeAt = issueRangeWithEnd(doc.Source, issue.Line, issue.Column, issue.EndLine, issue.EndColumn)
			}
			out = append(out, Diagnostic{Code: issue.Code, Severity: issue.Severity, Source: "xlflow", Message: issue.Message, Range: rangeAt})
		}
		for _, issue := range lint.CompileEquivalentArrayShapeIssuesWithValues(doc.Path, doc.AnalysisSource(), &ir, a.VisibleConstants, a.ConstantValues) {
			if !isCompileEquivalentDiagnostic(issue.Code) {
				continue
			}
			rangeAt := issueRange(doc.Source, issue.Line, issue.Column)
			if issue.EndLine > 0 && issue.EndColumn > 0 {
				rangeAt = issueRangeWithEnd(doc.Source, issue.Line, issue.Column, issue.EndLine, issue.EndColumn)
			}
			out = append(out, Diagnostic{Code: issue.Code, Severity: issue.Severity, Source: "xlflow", Message: issue.Message, Range: rangeAt})
		}
	}
	return out
}

func (a Analyzer) controlFlowDiagnosticsContext(ctx context.Context, doc Document) ([]Diagnostic, bool) {
	parsed, closeParsed, err := parsedDocumentForDocument(doc)
	if err != nil {
		return nil, false
	}
	defer closeParsed()
	ir, err := procedureIRForDocumentContext(ctx, doc, a.RootDir, parsed)
	if err != nil {
		return nil, false
	}
	controlFlow, err := controlFlowForDocumentContext(ctx, doc, ir)
	if err != nil {
		return nil, false
	}
	diagnostics := vbacfg.ValidationDiagnostics(controlFlow)
	out := make([]Diagnostic, 0, len(diagnostics))
	for _, diagnostic := range diagnostics {
		out = append(out, Diagnostic{
			Code: diagnostic.Code, Severity: diagnostic.Severity, Source: "xlflow",
			Message: diagnostic.Message,
			Range: Range{
				Start: positionForDocumentByteOffset(doc, diagnostic.Range.StartByte),
				End:   positionForDocumentByteOffset(doc, diagnostic.Range.EndByte),
			},
		})
	}
	return out, true
}

func isCompileEquivalentDiagnostic(code string) bool {
	rule, ok := staticrules.Lookup(code)
	return ok && rule.CompileEquivalent
}

func (a Analyzer) diagnosticsFullContext(ctx context.Context, doc Document) []Diagnostic {
	if ctx.Err() != nil {
		return nil
	}
	parsed, closeParsed, err := parsedDocumentForDocument(doc)
	if err != nil {
		return []Diagnostic{lineDiagnostic("VBA000", "error", 0, err.Error())}
	}
	defer closeParsed()
	finishStage := analysisstats.Measure(ctx, "lint")
	issues, err := lint.Linter{
		RootDir:                a.RootDir,
		Config:                 a.Config,
		ModuleKind:             doc.ModuleKind,
		VisibleDeclarations:    a.visibleDeclarations,
		VisibleConstants:       a.VisibleConstants,
		ConstantValues:         a.ConstantValues,
		TypeDeclarations:       a.typeDeclarations,
		ObjectTypeDeclarations: a.objectTypeDeclarations,
		ValueResolver:          a.valueReferenceResolver(),
	}.LintParsedContext(ctx, parsed)
	finishStage(len(issues), err)
	if ctx.Err() != nil {
		return nil
	}
	if err != nil {
		return []Diagnostic{lineDiagnostic("VBA000", "error", 0, err.Error())}
	}
	out := make([]Diagnostic, 0, len(issues))
	for _, issue := range issues {
		rangeAt := issueRange(doc.Source, issue.Line, issue.Column)
		if issue.EndLine > 0 && issue.EndColumn > 0 {
			rangeAt = issueRangeWithEnd(doc.Source, issue.Line, issue.Column, issue.EndLine, issue.EndColumn)
		}
		out = append(out, Diagnostic{
			Code:     issue.Code,
			Severity: issue.Severity,
			Source:   "xlflow",
			Message:  lintDiagnosticMessage(issue),
			Range:    rangeAt,
		})
	}
	if ctx.Err() != nil {
		return nil
	}
	finishStage = analysisstats.Measure(ctx, "procedure_ir")
	procedureIR, err := procedureIRForDocumentContext(ctx, doc, a.RootDir, parsed)
	finishStage(len(procedureIR.Procedures), err)
	if ctx.Err() != nil {
		return nil
	}
	if err != nil {
		return append(out, lineDiagnostic("VBA000", "error", 0, err.Error()))
	}
	finishStage = analysisstats.Measure(ctx, "local_type_diagnostics")
	localTypeDiagnostics := a.localTypeNameDiagnostics(ctx, doc, procedureIR)
	finishStage(len(localTypeDiagnostics), nil)
	out = append(out, localTypeDiagnostics...)
	if ctx.Err() != nil {
		return nil
	}
	finishStage = analysisstats.Measure(ctx, "cfg")
	controlFlow, err := controlFlowForDocumentContext(ctx, doc, procedureIR)
	finishStage(len(controlFlow.Graphs), err)
	if ctx.Err() != nil {
		return nil
	}
	if err != nil {
		return append(out, lineDiagnostic("VBA000", "error", 0, err.Error()))
	}
	if a.RealtimeFindingsFunc != nil || a.RealtimeFindingsDocumentFunc != nil {
		finishStage = analysisstats.Measure(ctx, "analyze")
		var findings []RealtimeFinding
		var err error
		if a.RealtimeFindingsFunc != nil {
			// Keep the existing callback first so project-aware callers that
			// override it retain their established resolution behavior.
			findings, err = a.RealtimeFindingsFunc(ctx, a.RootDir, a.Config, parsed, procedureIR, controlFlow)
		} else {
			findings, err = a.RealtimeFindingsDocumentFunc(ctx, a.RootDir, a.Config, parsed, procedureIR, controlFlow, doc)
		}
		finishStage(len(findings), err)
		if ctx.Err() != nil {
			return nil
		}
		if err == nil {
			for _, finding := range findings {
				diagnosticRange := issueRange(doc.Source, finding.Line, finding.Column)
				if finding.EndLine > 0 {
					if finding.Code == "VBA283" || finding.Code == "VB029" {
						// These ranges use AST byte columns; map them to LSP's
						// UTF-16 positions using the document source.
						diagnosticRange = issueRangeWithEnd(doc.Source, finding.Line, finding.Column, finding.EndLine, finding.EndColumn)
					} else {
						// Other analyzer findings with an end range (currently VBA215)
						// already carry LSP UTF-16 columns.
						diagnosticRange = Range{Start: Position{
							Line:      max(0, finding.Line-1),
							Character: max(0, finding.Column-1),
						}, End: Position{
							Line:      max(0, finding.EndLine-1),
							Character: max(0, finding.EndColumn-1),
						}}
					}
				}
				out = append(out, Diagnostic{
					Code:          finding.Code,
					Severity:      finding.Severity,
					Source:        "xlflow",
					Message:       finding.Message,
					Range:         diagnosticRange,
					DefaultMember: finding.DefaultMember,
				})
			}
		}
	}
	if ctx.Err() != nil {
		return nil
	}
	finishStage = analysisstats.Measure(ctx, "argument_diagnostics")
	stageDiagnostics := a.argumentDiagnosticsContext(ctx, doc, procedureIR)
	finishStage(len(stageDiagnostics), nil)
	out = append(out, stageDiagnostics...)
	if ctx.Err() != nil {
		return nil
	}
	finishStage = analysisstats.Measure(ctx, "byref_diagnostics")
	stageDiagnostics = a.ByRefArgumentDiagnosticsContext(ctx, doc)
	finishStage(len(stageDiagnostics), nil)
	out = append(out, stageDiagnostics...)
	if ctx.Err() != nil {
		return nil
	}
	finishStage = analysisstats.Measure(ctx, "member_diagnostics")
	stageDiagnostics = a.unknownMemberDiagnosticsContext(ctx, doc)
	finishStage(len(stageDiagnostics), nil)
	out = append(out, stageDiagnostics...)
	if ctx.Err() != nil {
		return nil
	}
	finishStage = analysisstats.Measure(ctx, "property_diagnostics")
	stageDiagnostics = a.propertyAccessDiagnosticsContext(ctx, doc)
	finishStage(len(stageDiagnostics), nil)
	out = append(out, stageDiagnostics...)
	if ctx.Err() != nil {
		return nil
	}
	finishStage = analysisstats.Measure(ctx, "assignment_diagnostics")
	stageDiagnostics = a.assignmentDiagnosticsContext(ctx, doc)
	finishStage(len(stageDiagnostics), nil)
	out = append(out, stageDiagnostics...)
	if ctx.Err() != nil {
		return nil
	}
	finishStage = analysisstats.Measure(ctx, "documentation_diagnostics")
	stageDiagnostics = a.documentationDiagnosticsParsed(doc, parsed)
	finishStage(len(stageDiagnostics), nil)
	out = append(out, stageDiagnostics...)
	if ctx.Err() != nil {
		return nil
	}
	finishStage = analysisstats.Measure(ctx, "suppression")
	out = preferUnavailableWorksheetFunctionDiagnostics(out)
	out = applyDocumentInlineSuppressions(a.RootDir, doc, out)
	finishStage(len(out), nil)
	return out
}

// preferUnavailableWorksheetFunctionDiagnostics keeps the source-level
// WorksheetFunction availability rule as the owner of a missing member when
// the generic unknown-member checker observes the same call.  The generic
// checker remains useful for every other receiver and for a different source
// range; only an exact-range VB033 duplicate is removed.
func preferUnavailableWorksheetFunctionDiagnostics(diagnostics []Diagnostic) []Diagnostic {
	if len(diagnostics) == 0 {
		return diagnostics
	}
	ownedRanges := make(map[Range]struct{})
	for _, diagnostic := range diagnostics {
		if diagnostic.Code == "VBA252" {
			ownedRanges[diagnostic.Range] = struct{}{}
		}
	}
	if len(ownedRanges) == 0 {
		return diagnostics
	}
	out := make([]Diagnostic, 0, len(diagnostics))
	for _, diagnostic := range diagnostics {
		if diagnostic.Code == "VB033" {
			if _, owned := ownedRanges[diagnostic.Range]; owned {
				continue
			}
		}
		out = append(out, diagnostic)
	}
	return out
}

func applyDocumentInlineSuppressions(root string, doc Document, diagnostics []Diagnostic) []Diagnostic {
	directives, _ := suppression.DirectivesForSource(root, doc.Path, doc.AnalysisSource())
	if len(directives) == 0 || len(diagnostics) == 0 {
		return diagnostics
	}
	file := doc.Path
	if rel, err := filepath.Rel(root, doc.Path); err == nil {
		file = rel
	}
	if !filepath.IsAbs(doc.Path) {
		file = doc.Path
	}
	file = filepath.ToSlash(file)
	records := make([]suppression.Diagnostic, len(diagnostics))
	for i, diagnostic := range diagnostics {
		records[i] = suppression.Diagnostic{Code: diagnostic.Code, File: file, Line: diagnostic.Range.Start.Line + 1}
	}
	lintSuppressed, _ := suppression.Apply(records, directives, suppression.FamilyLint)
	analyzeSuppressed, _ := suppression.Apply(records, directives, suppression.FamilyAnalyze)
	out := make([]Diagnostic, 0, len(diagnostics))
	for i, diagnostic := range diagnostics {
		if !lintSuppressed[i] && !analyzeSuppressed[i] {
			out = append(out, diagnostic)
		}
	}
	return out
}

func lintDiagnosticMessage(issue lint.Issue) string {
	if issue.Code != "VB014" {
		return issue.Message
	}
	node := strings.TrimSpace(issue.ParserNode)
	token := strings.TrimSpace(issue.ParserToken)
	context := strings.TrimSpace(issue.Context)
	if node == "" && token == "" && context == "" {
		return issue.Message
	}
	parts := make([]string, 0, 2)
	if node != "" || token != "" {
		detail := "Parser recovery"
		if node != "" {
			detail += ": " + node
		}
		if token != "" {
			detail += " near " + fmt.Sprintf("%q", token)
		}
		parts = append(parts, detail)
	}
	if context != "" {
		parts = append(parts, "context "+fmt.Sprintf("%q", context))
	}
	return issue.Message + " " + strings.Join(parts, "; ") + "."
}

func (a Analyzer) DocumentSymbols(doc Document) ([]Symbol, error) {
	doc = a.configureConditionalDocument(doc)
	parsed, closeParsed, err := parsedDocumentForDocument(doc)
	if err != nil {
		return nil, err
	}
	defer closeParsed()
	return a.documentSymbolsParsed(doc, parsed)
}

// DocumentSymbolsContext extracts source symbols with cooperative CST-walk
// cancellation while preserving the snapshot's retryable lazy cache.
func (a Analyzer) DocumentSymbolsContext(ctx context.Context, doc Document) ([]Symbol, error) {
	doc = a.configureConditionalDocument(doc)
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	parsed, closeParsed, err := parsedDocumentForDocumentContext(ctx, doc)
	if err != nil {
		return nil, err
	}
	defer closeParsed()
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return a.documentSymbolsParsedContext(ctx, doc, parsed)
}

// DeclarationSymbolsContext extracts only source declarations needed by the
// interactive workspace index. It deliberately bypasses the full
// DocumentSymbols callback and never walks procedure bodies. A valid document
// snapshot owns and reuses the resulting immutable index.
func (a Analyzer) DeclarationSymbolsContext(ctx context.Context, doc Document) ([]Symbol, error) {
	doc = a.configureConditionalDocument(doc)
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	snapshot := analysisSnapshotForDocument(doc)
	if snapshot == nil {
		snapshot = NewAnalysisSnapshot(doc)
		defer snapshot.Retire()
	}
	idx, _, err := snapshot.buildInteractiveIndexContext(ctx)
	if err != nil || idx == nil {
		return nil, err
	}
	out := cloneAnalysisSymbols(idx.symbols)
	out = append(out, a.formControlSymbols(doc)...)
	return out, nil
}

func (a Analyzer) documentSymbolsParsed(doc Document, parsed *ast.ParsedDocument) ([]Symbol, error) {
	load := func() ([]Symbol, error) {
		return a.inspectDocumentSourceSymbols(doc, parsed)
	}
	var sourceSymbols []Symbol
	var err error
	if a.DocumentSymbolsFunc != nil {
		sourceSymbols, err = a.DocumentSymbolsFunc(doc, load)
	} else if snapshot := analysisSnapshotForDocument(doc); snapshot != nil {
		sourceSymbols, _, err = snapshot.SourceSymbols(load)
	} else {
		sourceSymbols, err = load()
	}
	if err != nil {
		return nil, err
	}
	controls := a.formControlSymbols(doc)
	out := make([]Symbol, 0, len(sourceSymbols)+len(controls))
	out = append(out, sourceSymbols...)
	out = append(out, controls...)
	return out, nil
}

func (a Analyzer) documentSymbolsParsedContext(ctx context.Context, doc Document, parsed *ast.ParsedDocument) ([]Symbol, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	load := func() ([]Symbol, error) {
		return a.inspectDocumentSourceSymbols(doc, parsed)
	}
	var sourceSymbols []Symbol
	var err error
	if snapshot := analysisSnapshotForDocument(doc); snapshot != nil {
		sourceSymbols, _, err = snapshot.SourceSymbolsContext(ctx, func(loadCtx context.Context) ([]Symbol, error) {
			return a.inspectDocumentSourceSymbolsContext(loadCtx, doc, parsed)
		})
	} else if a.DocumentSymbolsFunc != nil {
		sourceSymbols, err = a.DocumentSymbolsFunc(doc, load)
	} else {
		sourceSymbols, err = a.inspectDocumentSourceSymbolsContext(ctx, doc, parsed)
	}
	if err != nil {
		return nil, err
	}
	controls := a.formControlSymbols(doc)
	out := make([]Symbol, 0, len(sourceSymbols)+len(controls))
	out = append(out, sourceSymbols...)
	out = append(out, controls...)
	return out, nil
}

func (a Analyzer) inspectDocumentSourceSymbols(doc Document, parsed *ast.ParsedDocument) ([]Symbol, error) {
	return a.inspectDocumentSourceSymbolsContext(context.Background(), doc, parsed)
}

func (a Analyzer) inspectDocumentSourceSymbolsContext(ctx context.Context, doc Document, parsed *ast.ParsedDocument) ([]Symbol, error) {
	file, err := symbols.InspectParsedContext(ctx, symbols.SourceOptions{
		RootDir:        a.RootDir,
		Path:           doc.Path,
		ModuleKind:     doc.ModuleKind,
		IncludePrivate: true,
		IncludeLabels:  true,
	}, parsed)
	if err != nil {
		return nil, err
	}
	return symbolsFromFile(file, doc.URI), nil
}

func DefaultCodeLensConfig() CodeLensConfig {
	return CodeLensConfig{
		Enabled:        true,
		RunProcedure:   true,
		RunTests:       true,
		UserFormEvents: false,
	}
}

func (a Analyzer) RunnableProcedures(doc Document, cfg CodeLensConfig) ([]RunnableProcedure, error) {
	doc = a.configureConditionalDocument(doc)
	if !cfg.Enabled {
		return nil, nil
	}
	syms, err := a.DocumentSymbols(doc)
	if err != nil {
		return nil, err
	}
	out := make([]RunnableProcedure, 0)
	for _, sym := range syms {
		if strings.TrimSpace(sym.Name) == "" || !strings.EqualFold(sym.Kind, "sub") || len(sym.Parameters) != 0 {
			continue
		}
		isTest := isTestProcedureName(sym.Name)
		if isTest && !cfg.RunTests {
			continue
		}
		if !isTest && !cfg.RunProcedure {
			continue
		}
		if isUserFormEventProcedure(sym) && !cfg.UserFormEvents {
			continue
		}
		if isWorkbookEventProcedure(sym) {
			continue
		}
		moduleName := firstNonEmpty(sym.Module, moduleNameForDocument(doc))
		kind := "sub"
		if isTest {
			kind = "test"
		}
		out = append(out, RunnableProcedure{
			URI:           firstNonEmpty(doc.URI, sym.File),
			Name:          sym.Name,
			ModuleName:    moduleName,
			QualifiedName: qualifiedName(moduleName, sym.Name),
			Kind:          kind,
			ModuleKind:    firstNonEmpty(sym.ModuleKind, doc.ModuleKind),
			Line:          sym.Selection.Start.Line,
			Character:     sym.Selection.Start.Character,
		})
	}
	return out, nil
}

func (a Analyzer) WorkspaceSymbols(open []Document, query string) ([]Symbol, error) {
	return a.WorkspaceSymbolsContext(context.Background(), open, query)
}

// WorkspaceSymbolsContext is the cancellable variant of WorkspaceSymbols.
// Cancellation is propagated through workspace discovery and symbol extraction.
func (a Analyzer) WorkspaceSymbolsContext(ctx context.Context, open []Document, query string) ([]Symbol, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if a.WorkspaceSymbolQueryContextFunc != nil {
		out, err := a.WorkspaceSymbolQueryContextFunc(ctx, open, WorkspaceSymbolQuery{Text: query, Mode: WorkspaceSymbolQueryContains})
		if err != nil {
			return nil, err
		}
		return out, ctx.Err()
	}
	if a.WorkspaceSymbolQueryFunc != nil {
		out, err := a.WorkspaceSymbolQueryFunc(open, WorkspaceSymbolQuery{Text: query, Mode: WorkspaceSymbolQueryContains})
		if err != nil {
			return nil, err
		}
		return out, ctx.Err()
	}
	if a.WorkspaceSymbolsFunc != nil {
		out, err := a.WorkspaceSymbolsFunc(open, query)
		if err != nil {
			return nil, err
		}
		return out, ctx.Err()
	}
	return a.workspaceSymbolsContext(ctx, open, query)
}

func (a Analyzer) WorkspaceSymbolsQuery(open []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
	if a.WorkspaceSymbolQueryFunc != nil {
		return a.WorkspaceSymbolQueryFunc(open, query)
	}
	if a.WorkspaceSymbolQueryContextFunc != nil {
		return a.WorkspaceSymbolQueryContextFunc(context.Background(), open, query)
	}
	if a.WorkspaceSymbolsFunc != nil {
		return a.WorkspaceSymbolsFunc(open, query.Text)
	}
	return a.workspaceSymbols(open, query.Text)
}

// WorkspaceSymbolsQueryContext is the cancellable variant of
// WorkspaceSymbolsQuery. It preserves the provider boundary while allowing
// the built-in workspace scan to observe the caller's context.
func (a Analyzer) WorkspaceSymbolsQueryContext(ctx context.Context, open []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if a.WorkspaceSymbolQueryContextFunc != nil {
		out, err := a.WorkspaceSymbolQueryContextFunc(ctx, open, query)
		if err != nil {
			return nil, err
		}
		return out, ctx.Err()
	}
	if a.WorkspaceSymbolQueryFunc != nil {
		out, err := a.WorkspaceSymbolQueryFunc(open, query)
		if err != nil {
			return nil, err
		}
		return out, ctx.Err()
	}
	if a.WorkspaceSymbolsFunc != nil {
		out, err := a.WorkspaceSymbolsFunc(open, query.Text)
		if err != nil {
			return nil, err
		}
		return out, ctx.Err()
	}
	out, complete, err := a.workspaceSymbolsContextWithCompleteness(ctx, open, query.Text)
	if err != nil {
		return nil, err
	}
	if !complete {
		return nil, errWorkspaceSymbolsIncomplete
	}
	return out, nil
}

// interactiveWorkspaceSymbolsQuery annotates a lookup with the current
// document scope. Workspace providers use the annotation to query immutable
// module postings and load locals only from the active procedure.
func (a Analyzer) interactiveWorkspaceSymbolsQuery(doc Document, pos Position, open []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
	query.Interactive = true
	query.DocumentPath = doc.Path
	query.Procedure = currentProcedureNameForDocument(doc, pos)
	requestPosition := pos
	query.RequestPosition = &requestPosition
	return a.WorkspaceSymbolsQuery(open, query)
}

func (a Analyzer) workspaceSymbols(open []Document, query string) ([]Symbol, error) {
	return a.workspaceSymbolsContext(context.Background(), open, query)
}

func (a Analyzer) workspaceSymbolsContext(ctx context.Context, open []Document, query string) ([]Symbol, error) {
	out, _, err := a.workspaceSymbolsContextWithCompleteness(ctx, open, query)
	return out, err
}

func (a Analyzer) workspaceSymbolsContextWithCompleteness(ctx context.Context, open []Document, query string) ([]Symbol, bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, false, err
	}
	var files []symbols.FileResult
	if !a.SourceOnly {
		result, err := symbols.InspectContext(ctx, symbols.Options{
			RootDir:        a.RootDir,
			Config:         a.Config,
			IncludePrivate: true,
			IncludeLabels:  false,
		})
		if err != nil {
			return nil, false, err
		}
		files = result.Files
	}
	openKeys := make(map[string]bool, len(open))
	for _, doc := range open {
		if err := ctx.Err(); err != nil {
			return nil, false, err
		}
		for _, key := range a.workspacePathKeys(doc.Path) {
			openKeys[key] = true
		}
	}
	var out []Symbol
	complete := true
	for _, file := range files {
		if err := ctx.Err(); err != nil {
			return nil, false, err
		}
		if file.Parse.HasError || file.Parse.HasMissing {
			complete = false
		}
		if hasAnyPathKey(openKeys, a.workspacePathKeys(file.Path)) {
			continue
		}
		out = append(out, symbolsFromFile(file, "")...)
	}
	for _, doc := range open {
		if err := ctx.Err(); err != nil {
			return nil, false, err
		}
		var docSyms []Symbol
		var err error
		if a.ValueSymbols != nil {
			var docComplete bool
			docSyms, docComplete, err = a.valueDocumentSymbolsContext(ctx, doc)
			complete = complete && docComplete
		} else {
			docSyms, err = a.DocumentSymbolsContext(ctx, doc)
		}
		if err != nil {
			complete = false
			continue
		}
		out = append(out, docSyms...)
	}
	query = strings.ToLower(strings.TrimSpace(query))
	if query != "" {
		filtered := out[:0]
		for _, sym := range out {
			if strings.Contains(strings.ToLower(sym.Name), query) || strings.Contains(strings.ToLower(sym.Module+"."+sym.Name), query) {
				filtered = append(filtered, sym)
			}
		}
		out = filtered
	}
	sort.SliceStable(out, func(i, j int) bool {
		if out[i].File != out[j].File {
			return out[i].File < out[j].File
		}
		if out[i].Range.Start.Line != out[j].Range.Start.Line {
			return out[i].Range.Start.Line < out[j].Range.Start.Line
		}
		return out[i].Name < out[j].Name
	})
	return out, complete, ctx.Err()
}

func (a Analyzer) workspacePathKeys(path string) []string {
	keys := []string{}
	if key := pathKey(path); key != "" {
		keys = append(keys, key)
	}
	if strings.TrimSpace(path) == "" || strings.TrimSpace(a.RootDir) == "" {
		return keys
	}
	if filepath.IsAbs(path) {
		if rel, err := filepath.Rel(a.RootDir, path); err == nil {
			if key := pathKey(rel); key != "" {
				keys = append(keys, key)
			}
		}
		return keys
	}
	if key := pathKey(filepath.Join(a.RootDir, filepath.FromSlash(path))); key != "" {
		keys = append(keys, key)
	}
	return keys
}

func hasAnyPathKey(set map[string]bool, keys []string) bool {
	for _, key := range keys {
		if set[key] {
			return true
		}
	}
	return false
}

func (a Analyzer) Definition(doc Document, pos Position, open []Document, uriForPath func(string) string) ([]Location, error) {
	doc = a.configureConditionalDocument(doc)
	word, _ := WordAt(doc.AnalysisSource(), pos)
	if word == "" {
		return nil, nil
	}
	syms, err := a.definitionSymbols(doc, pos, open, word)
	if err != nil {
		return nil, err
	}
	var out []Location
	for _, sym := range syms {
		uri := sym.File
		if uriForPath != nil {
			uri = uriForPath(sym.File)
		}
		out = append(out, Location{URI: uri, Path: sym.File, Range: sym.Selection})
	}
	return out, nil
}

func (a Analyzer) References(doc Document, pos Position, open []Document, includeDeclaration bool, uriForPath func(string) string) ([]Location, error) {
	doc = a.configureConditionalDocument(doc)
	word, _ := WordAt(doc.AnalysisSource(), pos)
	if word == "" {
		return nil, nil
	}
	docs, err := a.workspaceDocuments(open)
	if err != nil {
		return nil, err
	}
	defSyms, err := a.definitionSymbols(doc, pos, open, word)
	if err != nil {
		return nil, err
	}
	if len(defSyms) == 0 {
		return nil, nil
	}
	var localScope *Range
	if hasLocalDefinitionSymbol(defSyms) {
		if scope, ok := currentProcedureRangeForDocument(doc, pos); ok {
			localScope = &scope
			docs = []Document{doc}
		}
	}
	declarations := map[string]bool{}
	var declarationRanges []Location
	if !includeDeclaration {
		for _, sym := range defSyms {
			declarations[locationKey(sym.File, sym.Selection)] = true
			declarationRanges = append(declarationRanges, Location{Path: sym.File, Range: sym.Range})
		}
		for _, candidate := range docs {
			syms, err := a.DocumentSymbols(candidate)
			if err != nil {
				continue
			}
			for _, sym := range syms {
				if !strings.EqualFold(sym.Name, word) {
					continue
				}
				declarations[locationKey(candidate.Path, sym.Selection)] = true
				declarations[locationKey(candidate.URI, sym.Selection)] = true
				declarationRanges = append(declarationRanges, Location{URI: candidate.URI, Path: candidate.Path, Range: sym.Range})
			}
		}
	}
	var out []Location
	for _, candidate := range docs {
		for _, r := range identifierRanges(candidate.Source, word) {
			if localScope != nil && !rangeContains(*localScope, r) {
				continue
			}
			if !includeDeclaration && (declarations[locationKey(candidate.Path, r)] || declarations[locationKey(candidate.URI, r)]) {
				continue
			}
			if !includeDeclaration && containedInDeclaration(candidate, r, declarationRanges) {
				continue
			}
			uri := candidate.URI
			if uri == "" && uriForPath != nil {
				uri = uriForPath(candidate.Path)
			}
			out = append(out, Location{URI: uri, Path: candidate.Path, Range: r})
		}
	}
	sort.SliceStable(out, func(i, j int) bool {
		if out[i].Path != out[j].Path {
			return out[i].Path < out[j].Path
		}
		if out[i].Range.Start.Line != out[j].Range.Start.Line {
			return out[i].Range.Start.Line < out[j].Range.Start.Line
		}
		return out[i].Range.Start.Character < out[j].Range.Start.Character
	})
	return out, nil
}

func (a Analyzer) definitionSymbols(doc Document, pos Position, open []Document, word string) ([]Symbol, error) {
	if a.unresolvedExternalMemberReference(doc, pos, word) {
		return nil, nil
	}
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: word, Mode: WorkspaceSymbolQueryExact})
	if err != nil {
		return nil, err
	}
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	var out []Symbol
	for _, sym := range syms {
		if !strings.EqualFold(sym.Name, word) || !a.visibleDefinitionSymbol(doc, currentProcedure, sym) {
			continue
		}
		out = append(out, sym)
	}
	if local := localDefinitionSymbols(out); len(local) > 0 {
		return local, nil
	}
	return out, nil
}

// unresolvedExternalMemberReference reports member access on a known host type
// that is absent from the type database. Such an access must not fall back to a
// same-named project declaration: a variable declared As Worksheet is not an
// instance of the current worksheet's document module.
func (a Analyzer) unresolvedExternalMemberReference(doc Document, pos Position, word string) bool {
	if a.DB == nil {
		return false
	}
	_, wordRange := WordAt(doc.AnalysisSource(), pos)
	line := lineAt(doc.AnalysisSource(), wordRange.Start.Line)
	if line == "" {
		return false
	}
	startByte := byteIndexForUTF16(line, wordRange.Start.Character)
	if startByte > len(line) {
		startByte = len(line)
	}
	offset := byteOffsetForDocumentPosition(doc, pos)
	var receiverType string
	var ok bool
	beforeWord := strings.TrimRight(line[:startByte], " \t")
	beforeDot := strings.TrimSuffix(beforeWord, ".")
	relativeMember := strings.HasSuffix(beforeWord, ".") && (strings.TrimSpace(beforeDot) == "" || strings.TrimRight(beforeDot, " \t") != beforeDot)
	receiverExpr := ""
	if !relativeMember {
		for _, match := range memberExprRe.FindAllStringSubmatchIndex(line, -1) {
			if len(match) < 6 || match[4] > startByte || startByte >= match[5] {
				continue
			}
			receiverExpr = strings.TrimSpace(line[match[2]:match[3]])
			break
		}
	}
	if receiverExpr != "" {
		if strings.EqualFold(receiverExpr, "Me") {
			return false
		}
		receiverType, ok = a.resolveDocumentExpressionTypeAt(doc, receiverExpr, offset)
	} else {
		if !strings.HasSuffix(beforeWord, ".") {
			return false
		}
		if receiver, found := a.withBlockReceiverAt(doc, pos); found && strings.EqualFold(receiver, "Me") {
			return false
		}
		receiverType, ok = a.withBlockTypeAt(doc, pos, offset)
	}
	if !ok {
		return false
	}
	if _, ok := a.DB.ResolveType(receiverType); !ok {
		return false
	}
	_, found := a.DB.ResolveMember(receiverType, word)
	return !found
}

func (a Analyzer) withBlockReceiverAt(doc Document, pos Position) (string, bool) {
	index, ok := a.documentIndexFor(doc)
	if !ok || index == nil {
		return "", false
	}
	block, ok := index.withBlockAt(pos)
	if !ok {
		return "", false
	}
	return strings.TrimSpace(index.withBlocks[block].receiver), true
}

func (a Analyzer) visibleDefinitionSymbol(doc Document, currentProcedure string, sym Symbol) bool {
	if sym.Parent != "" {
		return currentProcedure != "" && strings.EqualFold(sym.Parent, currentProcedure) && a.sameDocumentSymbol(doc, sym)
	}
	if a.sameDocumentSymbol(doc, sym) {
		return true
	}
	return !strings.EqualFold(sym.Visibility, "Private")
}

func localDefinitionSymbols(syms []Symbol) []Symbol {
	var out []Symbol
	for _, sym := range syms {
		if isLocalSymbol(sym) {
			out = append(out, sym)
		}
	}
	return out
}

func hasLocalDefinitionSymbol(syms []Symbol) bool {
	return len(localDefinitionSymbols(syms)) > 0
}

func isLocalSymbol(sym Symbol) bool {
	return strings.EqualFold(sym.Kind, "local_variable") || strings.EqualFold(sym.Kind, "parameter") || (sym.Parent != "" && strings.EqualFold(sym.Kind, "const"))
}

func containedInDeclaration(doc Document, r Range, declarations []Location) bool {
	for _, declaration := range declarations {
		sameDocument := pathKey(declaration.Path) == pathKey(doc.Path)
		if !sameDocument && declaration.URI != "" && doc.URI != "" {
			sameDocument = declaration.URI == doc.URI
		}
		if sameDocument && declaration.Range.Start.Line == r.Start.Line && rangeContains(declaration.Range, r) {
			return true
		}
	}
	return false
}

func rangeContains(outer, inner Range) bool {
	if comparePosition(outer.Start, inner.Start) > 0 {
		return false
	}
	return comparePosition(outer.End, inner.End) >= 0
}

func comparePosition(a, b Position) int {
	if a.Line != b.Line {
		return a.Line - b.Line
	}
	return a.Character - b.Character
}

func (a Analyzer) Hover(doc Document, pos Position, open []Document) (*Hover, error) {
	a = a.withNormalFormPositives(doc)
	doc = a.configureConditionalDocument(doc)
	word, r := WordAt(doc.AnalysisSource(), pos)
	if word == "" {
		return nil, nil
	}
	if hover, ok := a.memberHover(doc, word, r, byteOffsetForDocumentPosition(doc, pos)); ok {
		return hover, nil
	}
	if a.unresolvedExternalMemberReference(doc, pos, word) {
		return nil, nil
	}
	if control, ok := a.resolvePositiveFormControl(doc, word); ok {
		return &Hover{Contents: variableHover(word, control.Type, "UserForm control"), Range: r}, nil
	}
	if typ, ok := a.DB.ResolveType(word); ok {
		return &Hover{Contents: typeHover(typ, "built-in type database"), Range: r}, nil
	}
	if constant, ok := a.DB.ResolveConstant(word); ok {
		return &Hover{Contents: constantHover(constant), Range: r}, nil
	}
	syms, err := a.definitionSymbols(doc, pos, open, word)
	if err != nil {
		return nil, err
	}
	syms = a.positiveLegacySourceSymbols(doc, syms)
	if hover, ok := documentedSymbolHover(syms, r); ok {
		return hover, nil
	}
	if len(syms) > 0 && procedureHoverSymbol(syms[0]) {
		sym := syms[0]
		detail := firstNonEmpty(sym.Detail, sym.Kind+" "+sym.Name)
		return &Hover{Contents: symbolHoverWithDocumentation(detail, symbolSource(sym), sym.Documentation), Range: r}, nil
	}
	if inferred, ok := typedHoverSymbol(syms); ok {
		typ := inferred.Type
		if dbType, found := a.DB.ResolveType(typ); found {
			return &Hover{Contents: variableHover(word, dbType.Name, inferred.Source), Range: r}, nil
		}
		return &Hover{Contents: variableHover(word, typ, inferred.Source), Range: r}, nil
	}
	if inferred, ok := a.inferPositiveHoverWordTypeInfoAt(doc, word, byteOffsetForDocumentPosition(doc, pos)); ok {
		typ := inferred.Type
		if dbType, found := a.DB.ResolveType(typ); found {
			return &Hover{Contents: variableHover(word, dbType.Name, inferred.Source), Range: r}, nil
		}
		return &Hover{Contents: variableHover(word, typ, inferred.Source), Range: r}, nil
	}
	if len(syms) > 0 {
		sym := syms[0]
		detail := sym.Detail
		if detail == "" {
			detail = sym.Kind + " " + sym.Name
		}
		return &Hover{Contents: symbolHoverWithDocumentation(detail, symbolSource(sym), sym.Documentation), Range: r}, nil
	}
	if typ, ok := a.inferExpressionType(doc.AnalysisSource(), pos); ok {
		if dbType, found := a.DB.ResolveType(typ); found {
			return &Hover{Contents: typeHover(dbType, "inferred expression"), Range: r}, nil
		}
	}
	return nil, nil
}

func documentedSymbolHover(syms []Symbol, r Range) (*Hover, bool) {
	for _, sym := range syms {
		if !doccomments.HasDocumentation(sym.Documentation) {
			continue
		}
		detail := firstNonEmpty(sym.Detail, sym.Kind+" "+sym.Name)
		return &Hover{Contents: symbolHoverWithDocumentation(detail, symbolSource(sym), sym.Documentation), Range: r}, true
	}
	return nil, false
}

func procedureHoverSymbol(symbol Symbol) bool {
	switch strings.ToLower(symbol.Kind) {
	case "sub", "function", "property", "property_get", "property_let", "property_set":
		return true
	default:
		return false
	}
}

// typedHoverSymbol projects a declaration result that already came from the
// interactive index into the same inferred-type shape used by the legacy
// hover path. Keeping this fast path ahead of inferWordTypeInfoAt avoids
// constructing the full document index for ordinary typed locals, parameters,
// and module variables. Object/Variant declarations remain on the inference
// path so assignment-based type refinement keeps its existing behavior.
func typedHoverSymbol(syms []Symbol) (inferredType, bool) {
	for _, sym := range syms {
		if strings.TrimSpace(sym.ReturnType) == "" || isObjectFallbackType(sym.ReturnType) {
			continue
		}
		return inferredType{Type: sym.ReturnType, IsArray: sym.IsArray, Source: "declaration"}, true
	}
	return inferredType{}, false
}

func (a Analyzer) Completions(doc Document, pos Position, open []Document) ([]Completion, error) {
	if items, handled := a.formCursorCompletions(doc, pos); handled {
		return items, nil
	}
	a = a.withNormalFormPositives(doc)
	doc = a.configureConditionalDocument(doc)
	line := lineAt(doc.AnalysisSource(), pos.Line)
	prefix := utf16Prefix(line, pos.Character)
	if annotationPrefix, replaceRange, ok := rubberduckAnnotationCompletionContext(line, prefix, pos); ok {
		return rubberduckAnnotationCompletions(annotationPrefix, replaceRange), nil
	}
	if items, ok, err := a.documentationSnippetCompletions(doc, pos); ok || err != nil {
		return items, err
	}
	if commentStartIndex(prefix) >= 0 {
		return nil, nil
	}
	if strings.TrimSpace(prefix) == "" && isModuleLevelPosition(doc.AnalysisSource(), pos) && moduleHasContent(doc.AnalysisSource()) {
		return nil, nil
	}
	if progIDPrefix, replaceRange, quoteInsert, ok := createObjectProgIDCompletionContext(prefix, pos); ok {
		return a.progIDCompletions(progIDPrefix, replaceRange, quoteInsert), nil
	}
	if insideOpenString(prefix) {
		return nil, nil
	}
	if memberPrefix, receiverType, ok := a.withBlockMemberCompletionContext(doc, pos, prefix); ok {
		if receiverType == "" {
			return nil, nil
		}
		return a.memberCompletions(receiverType, memberPrefix), nil
	}
	memberPrefix, receiverExpr, memberMode := memberCompletionContext(prefix)
	if memberMode {
		context := sourceMemberContext(prefix, receiverExpr, memberPrefix, pos)
		if items, handled, err := a.sourceQualifierCompletions(doc, pos, open, receiverExpr, memberPrefix, context); handled || err != nil {
			return items, err
		}
		if context != sourceMemberType && context != sourceMemberNew {
			typ, ok := a.resolveMemberCompletionReceiverType(doc, pos, receiverExpr)
			if ok {
				if strings.EqualFold(typ, "Object") && sheetsDefaultExpression(receiverExpr) {
					typ = "Excel.Worksheet"
				}
				items := a.memberCompletions(typ, memberPrefix)
				parts := splitMemberExpression(receiverExpr)
				if a.positiveFormLookup != nil && len(parts) > 0 && strings.EqualFold(parts[0], "Me") {
					_, replace := WordAt(doc.Source, pos)
					for i := range items {
						rangeAt := replace
						items[i].ReplaceRange = &rangeAt
					}
				}
				return items, nil
			}
		}
		return a.namespaceCompletions(receiverExpr, memberPrefix), nil
	}
	if argPrefix, replaceRange, call, ok := a.namedArgumentCompletionContext(doc, pos); ok {
		if items, err := a.namedArgumentCompletions(doc, pos, open, call, argPrefix, replaceRange); err != nil || len(items) > 0 {
			return items, err
		}
	}
	if typePrefix, replaceRange, ok := typeCompletionContext(prefix, pos); ok {
		return a.typeCompletions(typePrefix, replaceRange, doc, open)
	}
	if paramPrefix, replaceRange, ok := procedureParameterCompletionContext(prefix, pos); ok {
		return parameterModifierCompletions(paramPrefix, replaceRange), nil
	}
	if callPrefix, replaceRange, ok := callCompletionContext(prefix, pos); ok {
		return a.callCompletions(callPrefix, replaceRange, doc, pos, open)
	}
	if setPrefix, replaceRange, ok := setRHSCompletionContext(prefix, pos); ok {
		return a.setRHSCompletions(setPrefix, replaceRange, doc, pos, open)
	}
	if valuePrefix, replaceRange, ok := valueRHSCompletionContext(prefix, pos); ok {
		return a.valueRHSCompletions(valuePrefix, replaceRange, doc, pos, open)
	}
	if conditionPrefix, replaceRange, ok := conditionCompletionContext(prefix, pos); ok {
		return a.valueRHSCompletions(conditionPrefix, replaceRange, doc, pos, open)
	}
	if eachPrefix, replaceRange, ok := forEachInCompletionContext(prefix, pos); ok {
		return a.valueRHSCompletions(eachPrefix, replaceRange, doc, pos, open)
	}
	word := currentIdentifierPrefix(prefix)
	items := a.syntaxCompletions(doc, pos, prefix)
	items = append(items, a.globalCompletions(word)...)
	for _, control := range a.positiveFormControls(doc) {
		if completionMatches(control.Name, word) {
			items = append(items, Completion{
				Label:  control.Name,
				Kind:   "variable",
				Detail: control.Type,
			})
		}
	}
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: word, Mode: WorkspaceSymbolQueryPrefix})
	if err != nil {
		return nil, err
	}
	syms = a.positiveLegacySourceSymbols(doc, syms)
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	for _, sym := range a.completionScopeSymbols(doc, currentProcedure, syms) {
		if !a.visibleCompletionSymbol(doc, currentProcedure, sym) {
			continue
		}
		items = append(items, Completion{
			Label:         sym.Name,
			Kind:          completionKindForSourceSymbol(sym),
			Detail:        sym.Detail,
			Documentation: doccomments.Markdown(sym.Documentation, ""),
			ReplaceRange:  &Range{Start: Position{Line: pos.Line, Character: pos.Character - utf16Len(word)}, End: pos},
		})
	}
	return uniqueCompletions(items), nil
}

func (a Analyzer) SignatureHelp(doc Document, pos Position, open []Document) (*SignatureHelp, error) {
	doc = a.configureConditionalDocument(doc)
	prefix := logicalCallPrefixAt(doc.AnalysisSource(), pos)
	call, ok := callContextFromPrefix(prefix)
	if !ok {
		return nil, nil
	}
	sig, ok, err := a.resolveCallSignature(doc, call.Target, pos, open)
	if err != nil || !ok {
		return nil, err
	}
	active := call.ActiveParameter(sig.Parameters)
	if active >= 0 && active < len(sig.Parameters) && sig.Parameters[active].Documentation != "" {
		sig.Documentation = sig.Parameters[active].Documentation
	}
	return &SignatureHelp{
		Signatures:      []Signature{sig},
		ActiveSignature: 0,
		ActiveParameter: active,
	}, nil
}

type CodeAction struct {
	Title       string
	Kind        string
	Edits       []CodeActionEdit
	Diagnostics []Diagnostic
}

// CodeActionEdit uses coordinates in the captured document revision. All edits
// in one action belong to that document and must not overlap.
type CodeActionEdit struct {
	Range   Range
	NewText string
}

func (a Analyzer) CodeActions(doc Document, selection Range) ([]CodeAction, error) {
	return a.CodeActionsContext(context.Background(), doc, selection, nil)
}

// CodeActionsContext returns the code actions that apply to selection. The
// only list follows the LSP hierarchical code-action-kind contract: a
// request for "refactor" also accepts "refactor.rewrite". Unsupported-only
// requests return immediately, before parsing the document or constructing
// any symbol indexes.
func (a Analyzer) CodeActionsContext(ctx context.Context, doc Document, selection Range, only []string) ([]CodeAction, error) {
	doc = a.configureConditionalDocument(doc)
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	allowDocumentation, allowQuickFix := codeActionFamilies(only)
	allowFixAll := requestedFixAll(only)
	if !allowDocumentation && !allowQuickFix && !allowFixAll {
		return []CodeAction{}, nil
	}

	var out []CodeAction
	var err error
	if allowDocumentation {
		out, err = a.documentationCodeActionsContext(ctx, doc, selection)
		if err != nil {
			return nil, err
		}
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if allowQuickFix {
		fixActions, fixErr := a.quickFixCodeActionsContext(ctx, doc, selection)
		if fixErr != nil {
			return nil, fixErr
		}
		out = append(out, fixActions...)
	}
	if allowFixAll {
		fixActions, fixErr := a.documentFixAllCodeActionsContext(ctx, doc, only)
		if fixErr != nil {
			return nil, fixErr
		}
		out = append(out, fixActions...)
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return out, nil
}

func codeActionFamilies(only []string) (documentation, quickFix bool) {
	if len(only) == 0 {
		return true, true
	}
	return codeActionKindAllowed("refactor.rewrite", only), codeActionKindAllowed("quickfix", only)
}

func codeActionKindAllowed(kind string, only []string) bool {
	if len(only) == 0 {
		return true
	}
	for _, rawKind := range only {
		// CodeActionKind is a protocol string. Preserve its case and spacing;
		// clients that send an unknown kind must not accidentally select an
		// action through normalization. CodeActionKindEmpty is the root kind
		// and therefore matches every action kind.
		if rawKind == "" || kind == rawKind || strings.HasPrefix(kind, rawKind+".") {
			return true
		}
	}
	return false
}

func (a Analyzer) documentationCodeActionsContext(ctx context.Context, doc Document, selection Range) ([]CodeAction, error) {
	syms, err := a.DocumentSymbolsContext(ctx, doc)
	if err != nil {
		return nil, err
	}
	var out []CodeAction
	for _, sym := range syms {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if !documentationSnippetSymbol(sym) || doccomments.HasDocumentation(sym.Documentation) {
			continue
		}
		if !rangeIntersects(selection, sym.Selection) && !rangeIntersects(selection, sym.Range) {
			continue
		}
		snippet := doccomments.GenerateComment(procedureFromSymbol(sym))
		if snippet.Text == "" {
			continue
		}
		insert := Range{Start: Position{Line: sym.Range.Start.Line, Character: 0}, End: Position{Line: sym.Range.Start.Line, Character: 0}}
		out = append(out, CodeAction{Title: snippet.Label, Kind: "refactor.rewrite", Edits: []CodeActionEdit{{Range: insert, NewText: snippet.Text + "\n"}}})
	}
	return out, nil
}

func (a Analyzer) quickFixCodeActionsContext(ctx context.Context, doc Document, selection Range) ([]CodeAction, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	// Do not parse merely because VS Code asks for automatic code actions.
	linter := lint.Linter{RootDir: a.RootDir, Config: a.Config}
	var byValDiagnostics []Diagnostic
	if a.Config.Analyze.DetectByRefParametersCanBeByVal && a.QuickFixDiagnosticsFunc != nil && strings.EqualFold(doc.ModuleKind, "standard") {
		byValDiagnostics = a.QuickFixDiagnosticsFunc(doc)
	}
	if !linter.QuickFixesEnabled() && (a.DB == nil || a.TypeDBResolutionIncomplete) && len(byValDiagnostics) == 0 {
		return nil, nil
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	parsed, closeParsed, err := parsedDocumentForDocument(doc)
	if err != nil {
		return nil, err
	}
	defer closeParsed()
	out, err := a.lintQuickFixCodeActionsContext(ctx, doc, parsed, selection, linter)
	if err != nil {
		return nil, err
	}
	semanticActions, err := a.setAssignmentQuickFixesContext(ctx, doc, parsed, selection)
	if err != nil {
		return nil, err
	}
	out = append(out, semanticActions...)
	byValActions, err := byValParameterQuickFixesContext(ctx, doc, parsed, selection, byValDiagnostics)
	if err != nil {
		return nil, err
	}
	return append(out, byValActions...), nil
}

func (a Analyzer) lintQuickFixCodeActionsContext(ctx context.Context, doc Document, parsed *ast.ParsedDocument, selection Range, linter lint.Linter) ([]CodeAction, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	fixes, err := linter.QuickFixesParsedContext(ctx, parsed)
	if err != nil {
		return nil, err
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	// Use the same suppression directives and family as the diagnostic path.
	directives, _ := suppression.DirectivesForSource(a.RootDir, doc.Path, doc.AnalysisSource())
	file := documentSuppressionFile(a.RootDir, doc.Path)
	records := make([]suppression.Diagnostic, len(fixes))
	for i, fix := range fixes {
		records[i] = suppression.Diagnostic{Code: fix.Diagnostic.Code, File: file, Line: fix.Diagnostic.Line}
	}
	suppressed, _ := suppression.Apply(records, directives, suppression.FamilyLint)
	out := make([]CodeAction, 0, len(fixes))
	for i, fix := range fixes {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if suppressed[i] {
			continue
		}
		issue := fix.Diagnostic
		diagnosticRange := issueRange(doc.Source, issue.Line, issue.Column)
		selected := rangeIntersects(selection, diagnosticRange)
		edits := make([]CodeActionEdit, len(fix.Edits))
		for j, edit := range fix.Edits {
			edits[j] = CodeActionEdit{
				Range:   Range{Start: positionForDocumentByteOffset(doc, edit.StartByte), End: positionForDocumentByteOffset(doc, edit.EndByte)},
				NewText: edit.NewText,
			}
			selected = selected || rangeIntersects(selection, edits[j].Range)
		}
		if !selected {
			continue
		}
		out = append(out, CodeAction{
			Title:       fix.Title,
			Kind:        "quickfix",
			Edits:       edits,
			Diagnostics: []Diagnostic{{Code: issue.Code, Severity: issue.Severity, Source: "xlflow", Message: lintDiagnosticMessage(issue), Range: diagnosticRange}},
		})
	}
	return out, nil
}

func documentSuppressionFile(root, path string) string {
	file := path
	if rel, err := filepath.Rel(root, path); err == nil {
		file = rel
	}
	if !filepath.IsAbs(path) {
		file = path
	}
	return filepath.ToSlash(file)
}

func (a Analyzer) documentationSnippetCompletions(doc Document, pos Position) ([]Completion, bool, error) {
	line := lineAt(doc.AnalysisSource(), pos.Line)
	prefix := utf16Prefix(line, pos.Character)
	if strings.TrimSpace(line) != "'''" || strings.TrimSpace(prefix) != "'''" || insideOpenString(prefix) {
		return nil, false, nil
	}
	if !isModuleLevelPosition(doc.AnalysisSource(), pos) {
		return nil, true, nil
	}
	sym, ok, err := a.nextDocumentationTarget(doc, pos.Line)
	if err != nil || !ok {
		return nil, true, err
	}
	if doccomments.HasDocumentation(sym.Documentation) {
		return nil, true, nil
	}
	snippet := doccomments.GenerateSnippet(procedureFromSymbol(sym))
	if snippet.Text == "" {
		return nil, true, nil
	}
	start := strings.Index(line, "'''")
	if start < 0 {
		start = 0
	}
	replace := Range{
		Start: Position{Line: pos.Line, Character: utf16Len(line[:start])},
		End:   Position{Line: pos.Line, Character: utf16Len(line[:start+3])},
	}
	return []Completion{{
		Label:        snippet.Label,
		Kind:         "snippet",
		Detail:       "documentation comment",
		InsertText:   snippet.Text,
		SortText:     "0000",
		Snippet:      true,
		ReplaceRange: &replace,
	}}, true, nil
}

func rubberduckAnnotationCompletionContext(line, prefix string, pos Position) (string, Range, bool) {
	commentStart := commentStartIndex(prefix)
	if commentStart < 0 {
		return "", Range{}, false
	}
	commentPrefix := prefix[commentStart+1:]
	trimmed := strings.TrimLeft(commentPrefix, " \t")
	leading := len(commentPrefix) - len(trimmed)
	if !strings.HasPrefix(trimmed, "@") {
		return "", Range{}, false
	}
	annotationPrefix := currentAnnotationPrefix(trimmed)
	if annotationPrefix == "" {
		return "", Range{}, false
	}
	if len(trimmed) != len(annotationPrefix) {
		return "", Range{}, false
	}
	startByte := commentStart + 1 + leading
	endByte := startByte + len(annotationPrefix)
	if endByte > len(prefix) {
		endByte = len(prefix)
	}
	return annotationPrefix, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(line[:startByte])},
		End:   Position{Line: pos.Line, Character: utf16Len(line[:endByte])},
	}, true
}

func currentAnnotationPrefix(text string) string {
	if !strings.HasPrefix(text, "@") {
		return ""
	}
	end := 1
	for end < len(text) {
		r, size := utf8.DecodeRuneInString(text[end:])
		if !isIdentRune(r) {
			break
		}
		end += size
	}
	return text[:end]
}

func commentStartIndex(prefix string) int {
	inString := false
	for i := 0; i < len(prefix); i++ {
		switch prefix[i] {
		case '"':
			if inString && i+1 < len(prefix) && prefix[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '\'':
			if !inString {
				return i
			}
		}
	}
	return -1
}

func rubberduckAnnotationCompletions(prefix string, replaceRange Range) []Completion {
	specs := []syntaxCompletionSpec{
		{
			label:         "@TestCase",
			detail:        "xlflow parameterized test case",
			insertText:    `@TestCase(${1:1, 2, 3})`,
			documentation: "Adds one parameterized xlflow VBA test case for the following test procedure.",
		},
		{
			label:         "@ExpectedError",
			detail:        "xlflow expected VBA error",
			insertText:    `@ExpectedError(${1:5})`,
			documentation: "Marks the following xlflow VBA test as passing only when the test body raises the expected VBA error number.",
		},
		{
			label:         "@Skip",
			detail:        "xlflow skipped test",
			insertText:    `@Skip("${1:Reason}")`,
			documentation: "Marks the following xlflow VBA test as intentionally not executed.",
		},
		{
			label:         "@Todo",
			detail:        "xlflow todo test",
			insertText:    `@Todo("${1:Reason}")`,
			documentation: "Marks the following xlflow VBA test as planned behavior that is not ready to execute.",
		},
		{
			label:         "@Description",
			detail:        "Rubberduck procedure description",
			insertText:    `@Description("${1:Description.}")`,
			documentation: "Adds a Rubberduck description annotation for the following procedure.",
		},
		{
			label:         "@ModuleDescription",
			detail:        "Rubberduck module description",
			insertText:    `@ModuleDescription("${1:Module description.}")`,
			documentation: "Adds a Rubberduck module description annotation.",
		},
		{
			label:         "@VariableDescription",
			detail:        "Rubberduck variable description",
			insertText:    `@VariableDescription("${1:Variable description.}")`,
			documentation: "Adds a Rubberduck variable description annotation for the following variable.",
		},
	}
	return completionsFromSpecs(specs, prefix, replaceRange)
}

func (a Analyzer) nextDocumentationTarget(doc Document, line int) (Symbol, bool, error) {
	syms, err := a.DocumentSymbols(doc)
	if err != nil {
		return Symbol{}, false, err
	}
	var best Symbol
	found := false
	for _, sym := range syms {
		if !documentationSnippetSymbol(sym) || sym.Range.Start.Line <= line {
			continue
		}
		if !found || comparePosition(sym.Range.Start, best.Range.Start) < 0 {
			best = sym
			found = true
		}
	}
	return best, found, nil
}

type callContext struct {
	Target     string
	Arguments  []argument
	ActiveName string
	ActivePos  int
}

type argument struct {
	Name string
	Text string
}

func logicalCallPrefixAt(source string, pos Position) string {
	lines := normalizedLines(source)
	if pos.Line < 0 || pos.Line >= len(lines) {
		return ""
	}
	prefix := utf16Prefix(lines[pos.Line], pos.Character)
	for lineNo := pos.Line - 1; lineNo >= 0; lineNo-- {
		line := stripLineComment(lines[lineNo])
		if !hasExplicitContinuation(line) {
			break
		}
		prefix = strings.TrimRight(trimExplicitContinuation(line), " \t") + " " + strings.TrimLeft(prefix, " \t")
	}
	return prefix
}

func trimExplicitContinuation(line string) string {
	trimmed := strings.TrimRight(line, " \t")
	if strings.HasSuffix(trimmed, "_") {
		return strings.TrimRight(strings.TrimSuffix(trimmed, "_"), " \t")
	}
	return line
}

func hasExplicitContinuation(line string) bool {
	trimmed := strings.TrimRight(stripLineComment(line), " \t")
	if !strings.HasSuffix(trimmed, "_") {
		return false
	}
	if len(trimmed) == 1 {
		return true
	}
	prev, _ := lastRune(trimmed[:len(trimmed)-1])
	return prev == ' ' || prev == '\t'
}

func callContextFromPrefix(prefix string) (callContext, bool) {
	open := lastUnclosedParen(prefix)
	if open < 0 {
		if call, ok := parenlessCallOnLine(prefix); ok {
			activePos := max(0, len(call.Arguments)-1)
			activeName := ""
			if len(call.Arguments) > 0 {
				activeName = call.Arguments[len(call.Arguments)-1].Name
			}
			return callContext{Target: call.Target, Arguments: call.Arguments, ActiveName: activeName, ActivePos: activePos}, true
		}
		return callContext{}, false
	}
	if isDeclarationCallPrefix(prefix[:open]) {
		return callContext{}, false
	}
	target := callTargetBeforeOpen(prefix[:open])
	if target == "" {
		return callContext{}, false
	}
	args := parseArguments(prefix[open+1:])
	activePos := max(0, len(args)-1)
	activeName := ""
	if len(args) > 0 {
		activeName = args[len(args)-1].Name
	}
	return callContext{Target: target, Arguments: args, ActiveName: activeName, ActivePos: activePos}, true
}

func (c callContext) ActiveParameter(params []Parameter) int {
	if len(params) == 0 {
		return 0
	}
	if c.ActiveName != "" {
		for i, param := range params {
			if strings.EqualFold(param.Name, c.ActiveName) {
				return i
			}
		}
	}
	if c.ActivePos >= len(params) {
		return len(params) - 1
	}
	return c.ActivePos
}

func (a Analyzer) resolveCallSignature(doc Document, target string, pos Position, open []Document) (Signature, bool, error) {
	return a.resolveCallSignatureAtContext(doc, target, pos, open, nil)
}

func (a Analyzer) resolveCallSignatureAtContext(doc Document, target string, pos Position, open []Document, typeContext *documentTypeContext) (Signature, bool, error) {
	return a.resolveCallSignatureAtContextWithLocalPriority(doc, target, pos, open, typeContext, false)
}

func (a Analyzer) resolveCallSignatureAtContextWithLocalPriority(doc Document, target string, pos Position, open []Document, typeContext *documentTypeContext, preferLocal bool) (Signature, bool, error) {
	target = strings.TrimSpace(target)
	if target == "" {
		return Signature{}, false, nil
	}
	if strings.HasPrefix(target, ".") {
		receiver, memberName, hasReceiver := splitCallTarget(target)
		if !hasReceiver {
			memberName = strings.TrimSpace(strings.TrimPrefix(target, "."))
		}
		if receiverType, ok := a.withBlockTypeAtContext(doc, pos, byteOffsetForDocumentPosition(doc, pos), typeContext); ok {
			if hasReceiver {
				if typ, ok := a.resolveRelativeMemberExpressionType(receiverType, receiver); ok {
					receiverType = typ
				}
			}
			if member, found := a.DB.ResolveMember(receiverType, memberName); found {
				if len(member.Parameters) == 0 {
					if sig, found := a.defaultMemberSignatureForCall(receiverType, memberName); found {
						return sig, true, nil
					}
				}
				return a.signatureFromMember(receiverType, member, a.memberKind(receiverType, memberName)), true, nil
			}
			if sig, found := a.defaultMemberSignatureForCall(receiverType, memberName); found {
				return sig, true, nil
			}
		}
	}
	if receiver, memberName, ok := splitCallTarget(target); ok {
		receiverType, ok := a.resolveDocumentExpressionTypeAtContext(doc, receiver, byteOffsetForDocumentPosition(doc, pos), typeContext)
		if preferLocal {
			if localType, found := a.localReceiverTypeAtContext(doc, receiver, pos, typeContext); found {
				// An As Object declaration can still carry a more precise
				// CreateObject/inferred receiver type. Preserve that precision;
				// concrete local declarations remain authoritative for project
				// class-member lookup.
				if !strings.EqualFold(strings.TrimSpace(localType), "Object") || !ok || strings.EqualFold(strings.TrimSpace(receiverType), "Object") {
					receiverType, ok = localType, true
				}
			}
		}
		if ok {
			if strings.EqualFold(receiverType, "Object") && sheetsDefaultExpression(receiver) {
				receiverType = "Excel.Worksheet"
			}
			if preferLocal {
				if sig, found, uncertain := a.resolveProjectMemberSignature(doc, receiverType, memberName, pos); found || uncertain {
					return sig, found, nil
				}
			}
			if member, found := a.DB.ResolveMember(receiverType, memberName); found {
				if len(member.Parameters) == 0 {
					if sig, found := a.defaultMemberSignatureForCall(receiverType, memberName); found {
						return sig, true, nil
					}
				}
				return a.signatureFromMember(receiverType, member, a.memberKind(receiverType, memberName)), true, nil
			}
			if sig, found := a.defaultMemberSignatureForCall(receiverType, memberName); found {
				return sig, true, nil
			}
		}
		return Signature{}, false, nil
	}
	if preferLocal {
		if sig, resolved, err := a.resolveVisibleProjectProcedureSignature(doc, target, pos, open); err != nil || resolved {
			return sig, resolved, err
		}
	}
	if member, found := a.DB.ResolveMember("Excel.Application", target); found {
		return a.signatureFromMember("Excel.Application", member, a.memberKind("Excel.Application", target)), true, nil
	}
	if member, found := a.DB.ResolveMember("VBA.Global", target); found {
		return a.signatureFromMember("VBA.Global", member, a.memberKind("VBA.Global", target)), true, nil
	}
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: target, Mode: WorkspaceSymbolQueryExact})
	if err != nil {
		return Signature{}, false, err
	}
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	for _, sym := range syms {
		if !strings.EqualFold(sym.Name, target) || !callableCompletionSymbol(sym) || !a.visibleCompletionSymbol(doc, currentProcedure, sym) {
			continue
		}
		return signatureFromSymbol(sym), true, nil
	}
	return Signature{}, false, nil
}

func (a Analyzer) resolveVisibleProjectProcedureSignature(doc Document, target string, pos Position, open []Document) (Signature, bool, error) {
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: target, Mode: WorkspaceSymbolQueryExact})
	if err != nil {
		return Signature{}, false, err
	}
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	for _, sym := range syms {
		if !strings.EqualFold(sym.Name, target) || !callableCompletionSymbol(sym) || !a.visibleCompletionSymbol(doc, currentProcedure, sym) {
			continue
		}
		return signatureFromSymbol(sym), true, nil
	}
	return Signature{}, false, nil
}

func (a Analyzer) resolveProjectMemberSignature(doc Document, receiverType, memberName string, pos Position) (Signature, bool, bool) {
	receiverType = strings.TrimSpace(receiverType)
	if receiverType == "" || memberName == "" {
		return Signature{}, false, false
	}
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, []Document{doc}, WorkspaceSymbolQuery{Text: memberName, Mode: WorkspaceSymbolQueryExact})
	if err != nil {
		return Signature{}, false, false
	}
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	var match *Symbol
	for i := range syms {
		sym := &syms[i]
		if !callableCompletionSymbol(*sym) || !a.visibleCompletionSymbol(doc, currentProcedure, *sym) || !strings.EqualFold(sym.Name, memberName) || !strings.EqualFold(sym.Module, receiverType) {
			continue
		}
		if !strings.EqualFold(sym.ModuleKind, "class") && !strings.EqualFold(sym.ModuleKind, "form") {
			continue
		}
		if len(sym.ConditionalBranches) > 0 {
			return Signature{}, false, true
		}
		if !a.projectMemberSignatureComplete(*sym) {
			return Signature{}, false, true
		}
		if match != nil {
			return Signature{}, false, true
		}
		match = sym
	}
	if match == nil {
		return Signature{}, false, false
	}
	return signatureFromSymbol(*match), true, false
}

func (a Analyzer) projectMemberSignatureComplete(sym Symbol) bool {
	declaration := strings.TrimSpace(sym.Detail)
	if declaration == "" {
		// Symbols produced from a parsed document carry the complete declaration
		// header in Detail. A missing header is not safe to validate from the
		// filesystem: it could be stale relative to an open document.
		return strings.TrimSpace(sym.File) == ""
	}
	if !declarationContainsCallableName(declaration, sym.Name) {
		return false
	}
	open := strings.Index(declaration, "(")
	if open < 0 {
		return len(sym.Parameters) == 0
	}
	closeIdx := matchingParen(declaration, open)
	if closeIdx < 0 {
		return false
	}
	parameters := strings.TrimSpace(declaration[open+1 : closeIdx])
	want := 0
	if parameters != "" {
		want = len(splitTopLevel(parameters, ','))
	}
	return want == len(sym.Parameters)
}

func declarationContainsCallableName(declaration, name string) bool {
	declaration = strings.ToLower(strings.Join(strings.Fields(declaration), " "))
	name = strings.ToLower(strings.TrimSpace(name))
	if name == "" {
		return false
	}
	for _, keyword := range []string{"sub", "function", "property get", "property let", "property set"} {
		for searchFrom := 0; searchFrom < len(declaration); {
			index := strings.Index(declaration[searchFrom:], keyword)
			if index < 0 {
				break
			}
			index += searchFrom
			if index > 0 {
				previous, _ := lastRune(declaration[:index])
				if isIdentRune(previous) {
					searchFrom = index + len(keyword)
					continue
				}
			}
			afterKeyword := declaration[index+len(keyword):]
			if afterKeyword == "" || afterKeyword[0] != ' ' {
				searchFrom = index + len(keyword)
				continue
			}
			afterKeyword = strings.TrimLeft(afterKeyword, " \t")
			if len(afterKeyword) >= len(name) && strings.EqualFold(afterKeyword[:len(name)], name) {
				afterName := afterKeyword[len(name):]
				if afterName == "" {
					return true
				}
				next, _ := firstRune(afterName)
				if !isIdentRune(next) {
					return true
				}
			}
			searchFrom = index + len(keyword)
		}
	}
	return false
}

func (a Analyzer) localReceiverTypeAtContext(doc Document, receiver string, pos Position, ctx *documentTypeContext) (string, bool) {
	receiver = strings.TrimSpace(receiver)
	if !isIdentifier(receiver) {
		return "", false
	}
	inferred, ok := a.visibleSymbolTypeInfoAtContext(doc, receiver, byteOffsetForDocumentPosition(doc, pos), ctx)
	if !ok || strings.TrimSpace(inferred.Type) == "" {
		return "", false
	}
	return inferred.Type, true
}

func (a Analyzer) defaultMemberSignatureForCall(receiverType, memberName string) (Signature, bool) {
	member, found := a.DB.ResolveMember(receiverType, memberName)
	if !found || len(member.Parameters) > 0 || member.ReturnType == "" {
		return Signature{}, false
	}
	returnType, ok := a.DB.ResolveType(member.ReturnType)
	if !ok || returnType.DefaultMember == "" {
		return Signature{}, false
	}
	defaultMember, ok := a.DB.ResolveMember(returnType.Name, returnType.DefaultMember)
	if !ok || len(defaultMember.Parameters) == 0 {
		return Signature{}, false
	}
	return a.signatureFromMember(returnType.Name, defaultMember, a.memberKind(returnType.Name, defaultMember.Name)), true
}

func splitCallTarget(target string) (receiver string, member string, ok bool) {
	parts := splitMemberExpression(target)
	if len(parts) < 2 {
		return "", "", false
	}
	member = strings.TrimSpace(parts[len(parts)-1])
	receiver = strings.TrimSpace(strings.TrimSuffix(target, "."+member))
	return receiver, member, receiver != "" && member != ""
}

func (a Analyzer) signatureFromMember(receiverType string, member vbadb.MemberInfo, kind string) Signature {
	if dbType, ok := a.DB.ResolveType(receiverType); ok {
		receiverType = dbType.Name
	}
	params := parametersFromDB(member.Parameters)
	label := memberSignature(receiverType, member, kind)
	return Signature{Label: label, Parameters: params, Documentation: member.Summary, receiverType: receiverType, memberName: member.Name}
}

func parametersFromDB(params []vbadb.ParamInfo) []Parameter {
	if len(params) == 0 {
		return nil
	}
	out := make([]Parameter, 0, len(params))
	for _, param := range params {
		out = append(out, Parameter{Name: param.Name, Type: firstNonEmpty(param.Type, "Variant"), Passing: "ByVal", Optional: param.Optional || param.ParamArray, ParamArray: param.ParamArray})
	}
	return out
}

func signatureFromSymbol(sym Symbol) Signature {
	params := sym.Parameters
	label := strings.TrimSpace(sym.Detail)
	if label == "" || !strings.Contains(label, "(") {
		label = symbolSignatureLabel(sym)
	}
	params = parametersWithDocumentation(params, sym.Documentation)
	return Signature{Label: label, Parameters: params, Documentation: doccomments.Markdown(sym.Documentation, ""), DocumentationModel: sym.Documentation, projectLocal: true, declare: strings.EqualFold(sym.Kind, "declare_sub") || strings.EqualFold(sym.Kind, "declare_function"), declaringModule: sym.Module}
}

type argumentSiteKey struct {
	line, start int // zero-based physical line and byte column
}

type requiredArgumentSite struct {
	target, receiverType, member string
	end                          argumentSiteKey
	bare                         bool
}

func localArgumentReceivers(proc *procedureir.ProcedureIR, conditional map[int]bool) map[string]string {
	receivers := make(map[string]string)
	for _, decl := range proc.Declarations {
		key := strings.ToLower(decl.Name)
		if _, dup := receivers[key]; dup || decl.Recovered || decl.IsArray || len(decl.ConditionalBranches) > 0 || conditional[decl.Range.StartLine-1] {
			receivers[key] = ""
			continue
		}
		receivers[key] = decl.Type
	}
	return receivers
}

// Only extend blocking checks for direct calls on explicitly typed locals.
// A property or a returned object's default member can have a different
// signature, and absent parameter metadata does not establish zero arity.
func (a Analyzer) requiredArgumentSites(ctx context.Context, ir procedureir.DocumentIR, source string, conditional map[int]bool) (map[argumentSiteKey]requiredArgumentSite, map[int][]ast.Range) {
	var statements map[int][]ast.Range
	var sites map[argumentSiteKey]requiredArgumentSite
	for i := range ir.Procedures {
		if ctx.Err() != nil {
			return nil, nil
		}
		proc := &ir.Procedures[i]
		var receivers map[string]string
		for _, c := range proc.Calls {
			line := c.Range.StartLine - 1
			if c.MemberOperator != procedureir.MemberOperatorDot || c.Callee.Receiver == nil || c.IsRaiseEvent ||
				c.StatementID <= 0 || c.StatementID > len(proc.Statements) || conditional[line] {
				continue
			}
			stmt := &proc.Statements[c.StatementID-1]
			if stmt.Recovered || c.Range.StartByte < 0 || c.Range.EndByte > len(source) || c.Range.EndByte <= c.Range.StartByte {
				continue
			}
			// Parenthesized IR lists can omit empty slots entirely. The source
			// parser retains them, so don't require IR count or zero-ID parity.
			statement := stmt.Kind == procedureir.StatementCall && stmt.Range == c.Range
			if !statement && len(c.Arguments.Named) == 0 && !strings.Contains(source[c.Range.StartByte:c.Range.EndByte], ",") {
				continue
			}
			if receivers == nil {
				receivers = localArgumentReceivers(proc, conditional)
			}
			name := receivers[strings.ToLower(*c.Callee.Receiver)]
			if name == "" || strings.EqualFold(name, "Object") || strings.EqualFold(name, "Variant") {
				continue
			}
			typ, ok := a.DB.ResolveType(name)
			if !ok || !hasRequiredMethodParameter(typ, c.Callee.Member) {
				continue
			}
			if sites == nil {
				sites = make(map[argumentSiteKey]requiredArgumentSite)
				statements = make(map[int][]ast.Range)
			}
			if statement {
				statements[line] = append(statements[line], c.Range)
			}
			sites[argumentSiteKey{line, c.Range.StartColumn - 1}] = requiredArgumentSite{
				target: c.Callee.Text, receiverType: typ.Name, member: c.Callee.Member,
				end: argumentSiteKey{c.Range.EndLine - 1, c.Range.EndColumn - 1}, bare: statement && c.Arguments.Count == 0,
			}
		}
	}
	return sites, statements
}

func hasRequiredMethodParameter(typ vbadb.TypeInfo, member string) bool {
	for _, p := range typ.Properties {
		if strings.EqualFold(p.Name, member) {
			return false
		}
	}
	found := false
	for _, m := range typ.Methods {
		if !strings.EqualFold(m.Name, member) {
			continue
		}
		if found {
			return false
		}
		found = true
		required := false
		for _, p := range m.Parameters {
			if strings.TrimSpace(p.Name) == "" {
				return false
			}
			required = required || (!p.Optional && !p.ParamArray)
		}
		if !required {
			return false
		}
	}
	return found
}

func (a Analyzer) argumentDiagnosticsContext(ctx context.Context, doc Document, ir procedureir.DocumentIR) []Diagnostic {
	localSymbols, err := a.DocumentSymbolsContext(ctx, doc)
	if err != nil || ctx.Err() != nil {
		return nil
	}
	localSymbolsByName := make(map[string][]Symbol, len(localSymbols))
	for _, symbol := range localSymbols {
		key := strings.ToLower(strings.TrimSpace(symbol.Name))
		localSymbolsByName[key] = append(localSymbolsByName[key], symbol)
	}
	conditionalLines := conditionalCompilationLines(doc.AnalysisSource())
	methods, statements := a.requiredArgumentSites(ctx, ir, doc.AnalysisSource(), conditionalLines)
	var spans []argumentSpan
	var out []Diagnostic
	inUserDefinedType := false
	for i, logicalLine := range logicalLinesForCallAnalysis(doc.AnalysisSource()) {
		if i&0x3f == 0 && ctx.Err() != nil {
			return nil
		}
		trimmed := strings.TrimSpace(stripLineComment(logicalLine.Text))
		lower := strings.ToLower(trimmed)
		if inUserDefinedType {
			if strings.HasPrefix(lower, "end type") {
				inUserDefinedType = false
			}
			continue
		}
		if isUserDefinedTypeDeclaration(lower) {
			inUserDefinedType = true
			continue
		}
		spans = logicalLine.argumentSpans(spans[:0], statements)
		for _, span := range spans {
			text := logicalLine.Text[span.start:span.end]
			trimmed := strings.TrimSpace(text)
			if isDeclarationLineForTypeDiagnostics(trimmed) {
				continue
			}
			calls := callsOnLine(text)
			// An explicit Call statement starts at the keyword in IR. Keep
			// diagnostics anchored to the callee, including after a continuation.
			head := span.start + strings.Index(text, trimmed)
			callee := head
			if len(trimmed) > 4 && strings.EqualFold(trimmed[:4], "Call") && (trimmed[4] == ' ' || trimmed[4] == '\t') {
				callee = head + len(trimmed) - len(strings.TrimLeft(trimmed[4:], " \t"))
			}
			end := head + len(trimmed)
			outer, found := methods[logicalLine.bytePosition(head)]
			outerMatches := found && outer.end == logicalLine.bytePosition(end)
			addedBare := outerMatches && outer.bare && logicalLine.Text[callee:end] == outer.target
			if addedBare {
				calls = []parsedCall{{Target: outer.target, Line: logicalLine.Text, Start: callee - span.start, End: end - span.start}}
			}
			for _, call := range calls {
				call.Start += span.start
				call.End += span.start
				call.Line = logicalLine.Text
				// A nested argument may repeat the outer target. Anchor only
				// this rule's statement call to the IR-confirmed source head.
				if !call.Parenthesized && outerMatches && call.Target == outer.target && strings.HasPrefix(logicalLine.Text[callee:end], call.Target) {
					call.Start = callee
				}
				callRange := logicalLine.callRange(call)
				call.DiagnosticRange = &callRange
				sig, ok, err := a.resolveArgumentCallSignature(doc, localSymbolsByName, call.Target, callRange.Start, conditionalLines)
				if err != nil || !ok || len(sig.Parameters) == 0 {
					continue
				}
				start := call.Start
				if start == callee {
					start = head
				}
				site, exists := methods[logicalLine.bytePosition(start)]
				callEnd := call.End
				if !call.Parenthesized {
					callEnd = end // exclude trailing whitespace before a comment
				}
				confirmed := exists && site.target == call.Target && site.end == logicalLine.bytePosition(callEnd) &&
					strings.EqualFold(site.receiverType, sig.receiverType) && strings.EqualFold(site.member, sig.memberName)
				if addedBare && !confirmed {
					continue
				}
				out = append(out, diagnosticsForCallArguments(callRange.Start.Line, call, sig, confirmed)...)
				out = append(out, a.arrayObjectArgumentDiagnostics(doc, callRange.Start, callRange.Start.Line, call, sig)...)
			}
		}
	}
	return out
}

func isUserDefinedTypeDeclaration(line string) bool {
	line = strings.TrimSpace(line)
	for _, prefix := range []string{"private ", "public ", "friend ", "global "} {
		line = strings.TrimPrefix(line, prefix)
	}
	return strings.HasPrefix(line, "type ") && !strings.HasPrefix(line, "typeof ")
}

// resolveArgumentCallSignature applies the VBA lexical binding rules needed
// by the blocking VB045 diagnostic. The general resolver is intentionally
// broader for completion and signature help, but a compile-equivalent error
// must not bind a local value or an unrelated class member to a built-in call.
func (a Analyzer) resolveArgumentCallSignature(doc Document, localSymbolsByName map[string][]Symbol, target string, pos Position, conditionalLines map[int]bool) (Signature, bool, error) {
	target = strings.TrimSpace(target)
	if target == "" {
		return Signature{}, false, nil
	}
	if receiver, _, qualified := splitCallTarget(target); qualified && receiver != "" {
		if sig, resolved, uncertain, err := a.resolveArgumentProjectLocalCallSignature(doc, localSymbolsByName, target, pos, conditionalLines); err != nil || resolved || uncertain {
			return sig, resolved, err
		}
		return a.resolveCallSignatureAtContextWithLocalPriority(doc, target, pos, []Document{doc}, nil, true)
	}

	localCandidates := localSymbolsByName[strings.ToLower(target)]
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	if nonCallableLocalShadowsProjectCall(a, doc, currentProcedure, localCandidates, target) {
		return Signature{}, false, nil
	}
	if sig, resolved, uncertain, err := a.resolveArgumentProjectLocalCallSignature(doc, localSymbolsByName, target, pos, conditionalLines); err != nil || resolved || uncertain {
		return sig, resolved, err
	}

	// A visible project symbol with this name, including an unrelated class
	// member, blocks fallback to a built-in. The call is either shadowed or
	// ambiguous, and VB045 must fail closed in both cases.
	syms, err := a.WorkspaceSymbolsQuery([]Document{doc}, WorkspaceSymbolQuery{Text: target, Mode: WorkspaceSymbolQueryExact})
	if err != nil {
		return Signature{}, false, err
	}
	for _, sym := range syms {
		if !strings.EqualFold(sym.Name, target) || !a.visibleCompletionSymbol(doc, currentProcedure, sym) {
			continue
		}
		if callableCompletionSymbol(sym) || symbolCanShadowProjectCall(sym) {
			return Signature{}, false, nil
		}
	}
	return a.resolveCallSignatureAtContext(doc, target, pos, []Document{doc}, nil)
}

func (a Analyzer) resolveArgumentProjectLocalCallSignature(doc Document, localSymbolsByName map[string][]Symbol, target string, pos Position, conditionalLines map[int]bool) (Signature, bool, bool, error) {
	target = strings.TrimSpace(target)
	if target == "" || strings.HasPrefix(target, ".") {
		return Signature{}, false, false, nil
	}
	receiver, member, qualified := splitCallTarget(target)
	query := target
	if qualified {
		query = member
	}
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	if qualified && nonCallableLocalShadowsProjectCall(a, doc, currentProcedure, localSymbolsByName[strings.ToLower(strings.TrimSpace(receiver))], receiver) {
		return Signature{}, false, false, nil
	}
	localCandidates := localSymbolsByName[strings.ToLower(strings.TrimSpace(query))]
	localMatches := argumentProjectCallSymbols(a, doc, currentProcedure, localCandidates, target, receiver, member, qualified)
	if !qualified {
		localMatches = a.symbolsInCurrentModule(doc, localMatches)
	}
	if len(localMatches) == 1 {
		if a.conditionallyCompiledCallSymbol(doc, localMatches[0], conditionalLines) {
			return Signature{}, false, true, nil
		}
		return signatureFromSymbol(localMatches[0]), true, false, nil
	}
	if len(localMatches) > 1 {
		return Signature{}, false, true, nil
	}
	syms, err := a.WorkspaceSymbolsQuery([]Document{doc}, WorkspaceSymbolQuery{Text: query, Mode: WorkspaceSymbolQueryExact})
	if err != nil {
		return Signature{}, false, false, err
	}
	matches := argumentProjectCallSymbols(a, doc, currentProcedure, syms, target, receiver, member, qualified)
	if !qualified {
		local := a.symbolsInCurrentModule(doc, matches)
		if len(local) == 1 {
			if a.conditionallyCompiledCallSymbol(doc, local[0], conditionalLines) {
				return Signature{}, false, true, nil
			}
			return signatureFromSymbol(local[0]), true, false, nil
		}
		if len(local) > 1 {
			return Signature{}, false, true, nil
		}
	}
	if len(matches) > 1 {
		return Signature{}, false, true, nil
	}
	if len(matches) != 1 {
		return Signature{}, false, false, nil
	}
	if a.conditionallyCompiledCallSymbol(doc, matches[0], conditionalLines) {
		return Signature{}, false, true, nil
	}
	return signatureFromSymbol(matches[0]), true, false, nil
}

func argumentProjectCallSymbols(a Analyzer, doc Document, currentProcedure string, syms []Symbol, target, receiver, member string, qualified bool) []Symbol {
	matches := matchingProjectCallSymbols(a, doc, currentProcedure, syms, target, receiver, member, qualified)
	if qualified {
		return matches
	}
	out := make([]Symbol, 0, len(matches))
	for _, sym := range matches {
		switch strings.ToLower(strings.TrimSpace(sym.ModuleKind)) {
		case "class", "form", "document":
			if !a.isCurrentModuleSymbol(doc, sym) {
				continue
			}
		default:
		}
		out = append(out, sym)
	}
	return out
}

// StatefulExcelCallArgumentDiagnostics reports resolved Range.Find and
// Range.Replace calls that omit Excel settings documented as saved and reused
// by later UI operations or macro calls. It is intentionally separate from
// Diagnostics so batch and real-time analysis can share this typed path without
// duplicating the rest of language-server diagnostics.
func (a Analyzer) StatefulExcelCallArgumentDiagnostics(doc Document) []Diagnostic {
	out, _ := a.StatefulExcelCallArgumentDiagnosticsContext(context.Background(), doc)
	return out
}

// StatefulExcelCallArgumentDiagnosticsContext is the cancellable form used by
// realtime analysis of large modules.
func (a Analyzer) StatefulExcelCallArgumentDiagnosticsContext(ctx context.Context, doc Document) ([]Diagnostic, error) {
	if !a.Config.Analyze.DetectStatefulExcelCallArguments || a.DB == nil {
		return nil, nil
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	doc = a.projectConditionalDocument(doc)
	index, ok := a.documentIndexFor(doc)
	if !ok || index == nil {
		return nil, nil
	}
	typeContext := newDocumentTypeContext(doc, documentLines(doc), nil, index)
	var out []Diagnostic
	for i, logicalLine := range logicalLinesForCallAnalysis(doc.AnalysisSource()) {
		if i&0x3f == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		for _, call := range callsOnLine(logicalLine.Text) {
			wanted := statefulExcelCallParameters(statefulExcelCallMember(call.Target))
			if len(wanted) == 0 {
				continue
			}
			callRange := logicalLine.callRange(call)
			call.DiagnosticRange = &callRange
			sig, ok, err := a.resolveCallSignatureAtContext(doc, call.Target, callRange.Start, []Document{doc}, typeContext)
			if err != nil || !ok || !strings.EqualFold(sig.receiverType, "Excel.Range") {
				continue
			}
			omitted := omittedCallParameters(sig.Parameters, call.Arguments, wanted)
			if len(omitted) == 0 {
				continue
			}
			out = append(out, Diagnostic{
				Code:       "VBA215",
				Severity:   "warning",
				Source:     "xlflow",
				Message:    "Range." + sig.memberName + " omits stateful argument(s): " + strings.Join(omitted, ", ") + ".",
				Range:      callRange,
				Rule:       "VBA215",
				Confidence: "high",
			})
		}
	}
	return out, ctx.Err()
}

// ImplicitApproximateLookupDiagnostics reports resolved Excel lookup calls
// whose optional match-mode argument is omitted. The rule makes the caller's
// intent explicit without judging whether an intentional approximate lookup is
// correct for the workbook's data.
func (a Analyzer) ImplicitApproximateLookupDiagnostics(doc Document) []Diagnostic {
	out, _ := a.ImplicitApproximateLookupDiagnosticsContext(context.Background(), doc)
	return out
}

// ImplicitApproximateLookupDiagnosticsContext is the cancellable form used by
// batch and realtime analysis.
func (a Analyzer) ImplicitApproximateLookupDiagnosticsContext(ctx context.Context, doc Document) ([]Diagnostic, error) {
	if !a.Config.Analyze.DetectImplicitApproximateLookups || a.DB == nil {
		return nil, nil
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	doc = a.projectConditionalDocument(doc)
	index, ok := a.documentIndexFor(doc)
	if !ok || index == nil {
		return nil, nil
	}
	typeContext := newDocumentTypeContext(doc, documentLines(doc), nil, index)
	var out []Diagnostic
	for i, logicalLine := range logicalLinesForCallAnalysis(doc.AnalysisSource()) {
		if i&0x3f == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		for _, call := range callsOnLine(logicalLine.Text) {
			parameter := implicitApproximateLookupParameter(call.Target)
			if parameter == "" {
				continue
			}
			callRange := logicalLine.callRange(call)
			call.DiagnosticRange = &callRange
			sig, resolved, err := a.resolveCallSignatureAtContextWithLocalPriority(doc, call.Target, callRange.Start, []Document{doc}, typeContext, true)
			if err != nil || !resolved || !excelLookupReceiver(sig.receiverType) {
				continue
			}
			if len(omittedCallParameters(sig.Parameters, call.Arguments, []string{parameter})) == 0 {
				continue
			}
			api := excelLookupAPIName(sig)
			out = append(out, Diagnostic{
				Code:       "VBA251",
				Severity:   "warning",
				Source:     "xlflow",
				Message:    api + " omits its match-mode argument; Excel defaults to approximate matching. Make the matching mode explicit.",
				Range:      callRange,
				Rule:       "VBA251",
				Confidence: "high",
			})
		}
	}
	return out, ctx.Err()
}

func implicitApproximateLookupParameter(target string) string {
	trimmed := strings.TrimSpace(target)
	_, member, ok := splitCallTarget(trimmed)
	if !ok {
		if member, ok = strings.CutPrefix(trimmed, "."); ok {
			member = strings.TrimSpace(member)
		} else {
			member = trimmed
		}
	}
	switch strings.ToLower(strings.TrimSpace(member)) {
	case "match":
		return "Arg3"
	case "vlookup", "hlookup":
		return "Arg4"
	default:
		return ""
	}
}

func excelLookupReceiver(receiver string) bool {
	return strings.EqualFold(strings.TrimSpace(receiver), "Excel.Application") || strings.EqualFold(strings.TrimSpace(receiver), "Excel.WorksheetFunction")
}

func excelLookupAPIName(sig Signature) string {
	switch {
	case strings.EqualFold(strings.TrimSpace(sig.receiverType), "Excel.Application"):
		return "Application." + sig.memberName
	case strings.EqualFold(strings.TrimSpace(sig.receiverType), "Excel.WorksheetFunction"):
		return "WorksheetFunction." + sig.memberName
	}
	return sigLabelName(sig.Label)
}

func statefulExcelCallMember(target string) string {
	_, member, ok := splitCallTarget(target)
	if !ok && strings.HasPrefix(strings.TrimSpace(target), ".") {
		member = strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(target), "."))
	}
	if len(statefulExcelCallParameters(member)) == 0 {
		return ""
	}
	return member
}

func statefulExcelCallParameters(member string) []string {
	switch strings.ToLower(strings.TrimSpace(member)) {
	case "find":
		return []string{"LookIn", "LookAt", "SearchOrder", "MatchByte"}
	case "replace":
		return []string{"LookAt", "SearchOrder", "MatchCase", "MatchByte"}
	default:
		return nil
	}
}

func omittedCallParameters(params []Parameter, args []argument, wanted []string) []string {
	supplied := make(map[string]bool, len(args))
	positional := 0
	for _, arg := range args {
		param, next, ok := signatureParameterForArgument(params, arg, positional)
		if arg.Name == "" {
			positional = next
		}
		if !ok || strings.TrimSpace(arg.Text) == "" {
			continue
		}
		supplied[strings.ToLower(param.Name)] = true
	}
	omitted := make([]string, 0, len(wanted))
	for _, name := range wanted {
		if !supplied[strings.ToLower(name)] {
			omitted = append(omitted, name)
		}
	}
	return omitted
}

func (a Analyzer) arrayObjectArgumentDiagnostics(doc Document, pos Position, lineNo int, call parsedCall, sig Signature) []Diagnostic {
	if !sig.projectLocal {
		return nil
	}
	var out []Diagnostic
	positional := 0
	for _, arg := range call.Arguments {
		param, next, ok := signatureParameterForArgument(sig.Parameters, arg, positional)
		if arg.Name == "" {
			positional = next
		}
		if !ok || param.ParamArray || param.IsArray || !strings.EqualFold(param.Type, "Object") || !isIdentifier(arg.Text) {
			continue
		}
		inferred, ok := a.inferWordTypeInfoAt(doc, arg.Text, byteOffsetForDocumentPosition(doc, pos))
		if !ok || !inferred.IsArray {
			continue
		}
		out = append(out, callDiagnostic(lineNo, call, fmt.Sprintf("Argument `%s` has type %s, but parameter `%s` expects %s.", arg.Text, displayInferredType(inferred), param.Name, displayParameterType(param))))
	}
	return out
}

func signatureParameterForArgument(params []Parameter, arg argument, positional int) (Parameter, int, bool) {
	if arg.Name != "" {
		for _, param := range params {
			if strings.EqualFold(param.Name, arg.Name) {
				return param, positional, true
			}
		}
		return Parameter{}, positional, false
	}
	if positional >= len(params) {
		return Parameter{}, positional + 1, false
	}
	return params[positional], positional + 1, true
}

func displayInferredType(inferred inferredType) string {
	if inferred.IsArray {
		return inferred.Type + "()"
	}
	return inferred.Type
}

func displayParameterType(param Parameter) string {
	if param.IsArray {
		return param.Type + "()"
	}
	return param.Type
}

type logicalCallAnalysisLine struct {
	Text     string
	Segments []logicalCallAnalysisSegment
}

type logicalCallAnalysisSegment struct {
	LogicalStart int
	Line         int
	Text         string
}

func logicalLinesForCallAnalysis(source string) []logicalCallAnalysisLine {
	lines := normalizedLines(source)
	out := make([]logicalCallAnalysisLine, 0, len(lines))
	for lineNo := 0; lineNo < len(lines); {
		logicalLine := logicalCallAnalysisLine{}
		var text strings.Builder
		for {
			code := stripLineComment(lines[lineNo])
			continued := hasExplicitContinuation(code)
			fragment := code
			if continued {
				fragment = strings.TrimRight(trimExplicitContinuation(code), " \t")
			}
			logicalLine.Segments = append(logicalLine.Segments, logicalCallAnalysisSegment{
				LogicalStart: text.Len(),
				Line:         lineNo,
				Text:         fragment,
			})
			text.WriteString(fragment)
			if continued {
				text.WriteByte(' ')
			}
			lineNo++
			if !continued || lineNo == len(lines) {
				break
			}
		}
		logicalLine.Text = text.String()
		out = append(out, logicalLine)
	}
	return out
}

type argumentSpan struct{ start, end int }

// Isolate complete method statements before parsing arguments. A colon can
// also be part of a named argument, a time literal, a label or a string.
// Only IR boundaries split the line. Keep expressions outside these spans
// (such as an If condition) available to the existing call scanner.
func (line logicalCallAnalysisLine) argumentSpans(spans []argumentSpan, statements map[int][]ast.Range) []argumentSpan {
	cursor := 0
	for i, segment := range line.Segments {
		for _, r := range statements[segment.Line] {
			last := i + r.EndLine - r.StartLine
			if last < i || last >= len(line.Segments) {
				continue
			}
			start := segment.LogicalStart + r.StartColumn - 1
			end := line.Segments[last].LogicalStart + r.EndColumn - 1
			if start < cursor || start >= end || start >= segment.LogicalStart+len(segment.Text) ||
				end > line.Segments[last].LogicalStart+len(line.Segments[last].Text) {
				continue
			}
			// The parser can represent Call holder.Pick(1).Import() as
			// adjacent call statements. Preserve the whole chain unless
			// the source confirms an actual statement boundary.
			tail := strings.TrimLeft(line.Text[end:], " \t")
			colon := strings.HasPrefix(tail, ":") && !strings.HasPrefix(tail, ":=")
			elseBranch := len(tail) > 4 && strings.EqualFold(tail[:4], "Else") && (tail[4] == ' ' || tail[4] == '\t')
			if tail != "" && !colon && !elseBranch {
				continue
			}
			if start > cursor && strings.TrimSpace(line.Text[cursor:start]) != "" {
				spans = append(spans, argumentSpan{cursor, start})
			}
			spans = append(spans, argumentSpan{start, end})
			cursor = end
		}
	}
	if cursor < len(line.Text) && strings.TrimSpace(line.Text[cursor:]) != "" {
		spans = append(spans, argumentSpan{cursor, len(line.Text)})
	}
	return spans
}

func (line logicalCallAnalysisLine) callRange(call parsedCall) Range {
	startLine, startColumn := line.positionForOffset(call.Start)
	endLine, endColumn := line.positionForOffset(call.End)
	return Range{
		Start: Position{Line: startLine, Character: startColumn},
		End:   Position{Line: endLine, Character: endColumn},
	}
}

func (line logicalCallAnalysisLine) bytePosition(offset int) argumentSiteKey {
	segment, column := line.segmentAt(offset)
	return argumentSiteKey{segment.Line, column}
}

func (line logicalCallAnalysisLine) positionForOffset(offset int) (int, int) {
	segment, column := line.segmentAt(offset)
	return segment.Line, utf16Len(segment.Text[:column])
}

func (line logicalCallAnalysisLine) segmentAt(offset int) (logicalCallAnalysisSegment, int) {
	if len(line.Segments) == 0 {
		return logicalCallAnalysisSegment{}, 0
	}
	offset = max(0, min(offset, len(line.Text)))
	segment := line.Segments[len(line.Segments)-1]
	for _, candidate := range line.Segments {
		if offset <= candidate.LogicalStart+len(candidate.Text) {
			segment = candidate
			break
		}
	}
	column := max(0, min(offset-segment.LogicalStart, len(segment.Text)))
	return segment, column
}

func (a Analyzer) documentationDiagnosticsParsed(doc Document, parsed *ast.ParsedDocument) []Diagnostic {
	syms, err := a.documentSymbolsParsed(doc, parsed)
	if err != nil {
		return nil
	}
	linked := map[int]bool{}
	declarations := map[int]bool{}
	var out []Diagnostic
	for _, sym := range syms {
		if sym.Range.Start.Line >= 0 {
			declarations[sym.Range.Start.Line+1] = true
		}
		if sym.DocStartLine > 0 {
			linked[sym.DocStartLine] = true
		}
		if !documentationValidSymbol(sym) || !doccomments.HasDocumentation(sym.Documentation) {
			continue
		}
		proc := procedureFromSymbol(sym)
		for _, diag := range doccomments.Validate(proc, sym.Documentation, max(1, sym.DocStartLine)) {
			out = append(out, Diagnostic{
				Code:     diag.Code,
				Severity: "warning",
				Source:   "xlflow",
				Message:  diag.Message,
				Range: Range{
					Start: Position{Line: max(0, diag.Line-1), Character: max(0, diag.Column-1)},
					End:   Position{Line: max(0, diag.Line-1), Character: max(1, diag.Column)},
				},
			})
		}
	}
	for _, diag := range doccomments.UnlinkedDocDiagnostics(doc.AnalysisSource(), linked, declarations) {
		out = append(out, Diagnostic{
			Code:     diag.Code,
			Severity: "warning",
			Source:   "xlflow",
			Message:  diag.Message,
			Range: Range{
				Start: Position{Line: max(0, diag.Line-1), Character: 0},
				End:   Position{Line: max(0, diag.Line-1), Character: 3},
			},
		})
	}
	return out
}

func (a Analyzer) unknownMemberDiagnosticsContext(ctx context.Context, doc Document) []Diagnostic {
	if a.DB == nil {
		return nil
	}
	var out []Diagnostic
	seen := map[string]bool{}
	lines := documentLines(doc)
	for lineNo, line := range lines {
		if lineNo&0x3f == 0 && ctx.Err() != nil {
			return nil
		}
		code := stripLineComment(line)
		if isDeclarationLineForTypeDiagnostics(code) {
			continue
		}
		scan := codeWithoutStringLiterals(code)
		for _, match := range memberExprRe.FindAllStringSubmatchIndex(scan, -1) {
			if len(match) < 6 {
				continue
			}
			expr := strings.TrimSpace(code[match[2]:match[5]])
			key := fmt.Sprintf("%d:%s", lineNo, strings.ToLower(expr))
			if seen[key] {
				continue
			}
			seen[key] = true
			if diag, ok := a.unknownMemberDiagnosticForExpression(doc, lineNo, line, expr, match[2], byteOffsetForDocumentPosition(doc, Position{Line: lineNo, Character: utf16Len(line)})); ok {
				out = append(out, diag)
			}
		}
	}
	return out
}

func (a Analyzer) unknownMemberDiagnosticForExpression(doc Document, lineNo int, line, expr string, exprStartByte, offset int) (Diagnostic, bool) {
	parts := splitMemberExpression(expr)
	if len(parts) < 2 {
		return Diagnostic{}, false
	}
	current, ok := a.typeDiagnosticBaseType(doc, parts[0], offset)
	if !ok || lowConfidenceDiagnosticType(current) {
		return Diagnostic{}, false
	}
	for _, raw := range parts[1:] {
		member, called := memberNameAndCalled(raw)
		if member == "" {
			continue
		}
		if lowConfidenceDiagnosticType(current) {
			return Diagnostic{}, false
		}
		receiverType := current
		if info, found := a.DB.ResolveMember(receiverType, member); found {
			if info.ReturnType == "" {
				return Diagnostic{}, false
			}
			current = info.ReturnType
			if called {
				if typ, ok := a.receiverAfterCalls(current, raw, a.memberCallUsesReturnedDefault(receiverType, member)); ok {
					current = typ
				} else {
					return Diagnostic{}, false
				}
			}
			continue
		}
		if !a.completeMemberSetType(current) {
			return Diagnostic{}, false
		}
		return a.unknownMemberDiagnostic(lineNo, line, exprStartByte, expr, current, member), true
	}
	return Diagnostic{}, false
}

func (a Analyzer) typeDiagnosticBaseType(doc Document, raw string, offset int) (string, bool) {
	base := strings.TrimSpace(raw)
	called := strings.Contains(base, "(")
	if idx := strings.Index(base, "("); idx >= 0 {
		base = strings.TrimSpace(base[:idx])
	}
	if base == "" {
		return "", false
	}
	var current string
	baseUsesDefaultIndex := false
	switch {
	case strings.EqualFold(base, "Me"):
		instance, ok := a.currentInstanceType(doc)
		if !ok || currentInstanceLowConfidence(instance) {
			return "", false
		}
		current = instance.Type
	case a.DB != nil:
		if typ, ok := a.DB.ResolveGlobal(base); ok {
			current = typ.Name
			baseUsesDefaultIndex = typ.Collection || strings.EqualFold(typ.Kind, "collection")
		}
	}
	if current == "" {
		if inferred, ok := a.inferWordTypeInfoAt(doc, base, offset); ok {
			current = inferred.Type
			baseUsesDefaultIndex = !inferred.IsArray && !inferred.ConsumesCall
		}
	}
	if current == "" {
		if typ, ok := a.DB.ResolveType(base); ok {
			current = typ.Name
		}
	}
	if current == "" {
		return "", false
	}
	if called {
		if typ, ok := a.receiverAfterCalls(current, raw, baseUsesDefaultIndex); ok {
			current = typ
		} else {
			return "", false
		}
		if baseUsesDefaultIndex && strings.EqualFold(current, "Object") {
			return "", false
		}
	}
	if typ, ok := a.DB.ResolveType(current); ok {
		current = typ.Name
	}
	return current, true
}

func memberNameAndCalled(raw string) (string, bool) {
	member := strings.TrimSpace(raw)
	called := strings.Contains(member, "(")
	if idx := strings.Index(member, "("); idx >= 0 {
		member = strings.TrimSpace(member[:idx])
	}
	return member, called
}

func lowConfidenceDiagnosticType(typ string) bool {
	return typ == "" || strings.EqualFold(typ, "Object") || strings.EqualFold(typ, "Variant")
}

func (a Analyzer) completeMemberSetType(typ string) bool {
	if a.DB == nil || a.TypeDBResolutionIncomplete {
		return false
	}
	info, ok := a.DB.ResolveType(typ)
	if !ok {
		return false
	}
	return strings.EqualFold(info.Source, "typelib") && strings.EqualFold(info.Confidence, "generated")
}

func (a Analyzer) unknownMemberDiagnostic(lineNo int, line string, exprStartByte int, expr, receiverType, member string) Diagnostic {
	memberStart := strings.LastIndex(strings.ToLower(expr), strings.ToLower(member))
	start := exprStartByte
	end := exprStartByte + len(expr)
	if memberStart >= 0 {
		start = exprStartByte + memberStart
		end = start + len(member)
	}
	message := fmt.Sprintf("Unknown member %q on %s.", member, receiverType)
	if suggestion, ok := a.closestMemberName(receiverType, member); ok {
		message += fmt.Sprintf(" Did you mean %q?", suggestion)
	}
	return Diagnostic{
		Code:       "VB033",
		Severity:   "warning",
		Source:     "xlflow",
		Rule:       "vba/type/unknown-member",
		Confidence: "high",
		Message:    message,
		Range: Range{
			Start: Position{Line: lineNo, Character: utf16Len(line[:max(0, min(start, len(line)))])},
			End:   Position{Line: lineNo, Character: utf16Len(line[:max(0, min(end, len(line)))])},
		},
	}
}

func (a Analyzer) closestMemberName(receiverType, name string) (string, bool) {
	if a.DB == nil {
		return "", false
	}
	candidates := make([]string, 0)
	for _, member := range a.DB.Members(receiverType) {
		candidates = append(candidates, member.Name)
	}
	return closestName(candidates, name)
}

func isDeclarationLineForTypeDiagnostics(line string) bool {
	trimmed := strings.TrimSpace(line)
	lower := strings.ToLower(trimmed)
	return strings.HasPrefix(lower, "dim ") ||
		strings.HasPrefix(lower, "private ") ||
		strings.HasPrefix(lower, "public ") ||
		strings.HasPrefix(lower, "friend ") ||
		strings.HasPrefix(lower, "static ") ||
		isDeclarationCallPrefix(trimmed)
}

func codeWithoutStringLiterals(line string) string {
	if !strings.Contains(line, `"`) {
		return line
	}
	var b strings.Builder
	b.Grow(len(line))
	inString := false
	for i := 0; i < len(line); i++ {
		if line[i] == '"' {
			b.WriteByte(' ')
			if inString && i+1 < len(line) && line[i+1] == '"' {
				i++
				b.WriteByte(' ')
				continue
			}
			inString = !inString
			continue
		}
		if inString {
			b.WriteByte(' ')
		} else {
			b.WriteByte(line[i])
		}
	}
	return b.String()
}

func (a Analyzer) propertyAccessDiagnosticsContext(ctx context.Context, doc Document) []Diagnostic {
	if a.DB == nil {
		return nil
	}
	var out []Diagnostic
	lines := documentLines(doc)
	for lineNo, line := range lines {
		if lineNo&0x3f == 0 && ctx.Err() != nil {
			return nil
		}
		code := stripLineComment(line)
		if isDeclarationLineForTypeDiagnostics(code) {
			continue
		}
		eq := assignmentOperatorIndex(code)
		if eq >= 0 {
			if diag, ok := a.readOnlyAssignmentDiagnostic(doc, lineNo, line, strings.TrimSpace(code[:eq])); ok {
				out = append(out, diag)
			}
			out = append(out, a.writeOnlyReadDiagnostics(doc, lineNo, line, code[eq+1:], eq+1)...)
			continue
		}
		out = append(out, a.writeOnlyReadDiagnostics(doc, lineNo, line, code, 0)...)
	}
	return out
}

func (a Analyzer) readOnlyAssignmentDiagnostic(doc Document, lineNo int, line, lhs string) (Diagnostic, bool) {
	clean := strings.TrimSpace(lhs)
	lower := strings.ToLower(clean)
	if strings.HasPrefix(lower, "set ") {
		clean = strings.TrimSpace(clean[4:])
	} else if strings.HasPrefix(lower, "let ") {
		clean = strings.TrimSpace(clean[4:])
	}
	access, ok := a.memberAccessInfo(doc, lineNo, line, clean)
	if !ok || !access.Member.ReadOnly {
		return Diagnostic{}, false
	}
	exprStart := strings.Index(line, clean)
	if exprStart < 0 {
		exprStart = 0
	}
	return propertyAccessDiagnostic("VB034", "vba/type/readonly-assignment", lineNo, line, exprStart, clean, access.Member.Name, fmt.Sprintf("Property %q on %s is read-only.", access.Member.Name, access.ReceiverType)), true
}

func (a Analyzer) writeOnlyReadDiagnostics(doc Document, lineNo int, line, text string, textStart int) []Diagnostic {
	var out []Diagnostic
	seen := map[string]bool{}
	for _, match := range memberExprRe.FindAllStringSubmatchIndex(text, -1) {
		if len(match) < 6 {
			continue
		}
		expr := strings.TrimSpace(text[match[2]:match[5]])
		key := strings.ToLower(expr)
		if seen[key] {
			continue
		}
		seen[key] = true
		access, ok := a.memberAccessInfo(doc, lineNo, line, expr)
		if !ok || !access.Member.WriteOnly {
			continue
		}
		out = append(out, propertyAccessDiagnostic("VB035", "vba/type/writeonly-read", lineNo, line, textStart+match[2], expr, access.Member.Name, fmt.Sprintf("Property %q on %s is write-only.", access.Member.Name, access.ReceiverType)))
	}
	return out
}

type memberAccessInfo struct {
	ReceiverType string
	Member       vbadb.MemberInfo
	Kind         string
}

func (a Analyzer) memberAccessInfo(doc Document, lineNo int, line, expr string) (memberAccessInfo, bool) {
	receiver, memberName, ok := splitCallTarget(expr)
	if !ok {
		return memberAccessInfo{}, false
	}
	offset := byteOffsetForDocumentPosition(doc, Position{Line: lineNo, Character: utf16Len(line)})
	receiverType, ok := a.resolveDocumentExpressionTypeAt(doc, receiver, offset)
	if !ok || lowConfidenceDiagnosticType(receiverType) {
		return memberAccessInfo{}, false
	}
	if typ, ok := a.DB.ResolveType(receiverType); ok {
		receiverType = typ.Name
	}
	memberName, _ = memberNameAndCalled(memberName)
	member, ok := a.DB.ResolveMember(receiverType, memberName)
	if !ok {
		return memberAccessInfo{}, false
	}
	return memberAccessInfo{ReceiverType: receiverType, Member: member, Kind: a.memberKind(receiverType, memberName)}, true
}

func propertyAccessDiagnostic(code, rule string, lineNo int, line string, exprStart int, expr, member, message string) Diagnostic {
	memberStart := strings.LastIndex(strings.ToLower(expr), strings.ToLower(member))
	start := exprStart
	end := exprStart + len(expr)
	if memberStart >= 0 {
		start = exprStart + memberStart
		end = start + len(member)
	}
	return Diagnostic{
		Code:       code,
		Severity:   "warning",
		Source:     "xlflow",
		Rule:       rule,
		Confidence: "high",
		Message:    message,
		Range: Range{
			Start: Position{Line: lineNo, Character: utf16Len(line[:max(0, min(start, len(line)))])},
			End:   Position{Line: lineNo, Character: utf16Len(line[:max(0, min(end, len(line)))])},
		},
	}
}

func (a Analyzer) assignmentDiagnosticsContext(ctx context.Context, doc Document) []Diagnostic {
	return a.assignmentDiagnosticsInLinesContext(ctx, doc, 0, -1)
}

// The same predicate serves diagnostics and selected-line correction discovery.
func (a Analyzer) assignmentDiagnosticsInLinesContext(ctx context.Context, doc Document, start, end int) []Diagnostic {
	if a.DB == nil {
		return nil
	}
	var out []Diagnostic
	lines := documentLines(doc)
	if end < 0 {
		end = len(lines)
	}
	for lineNo := max(0, start); lineNo < min(end, len(lines)); lineNo++ {
		line := lines[lineNo]
		if lineNo&0x3f == 0 && ctx.Err() != nil {
			return nil
		}
		code := stripLineComment(line)
		if isDeclarationLineForTypeDiagnostics(code) {
			continue
		}
		eq := assignmentOperatorIndex(code)
		if eq < 0 {
			continue
		}
		lhsText := strings.TrimSpace(code[:eq])
		setUsed, lhsExpr := assignmentLHSExpression(lhsText)
		if disallowedValueAssignmentLHS(lhsExpr) {
			continue
		}
		if lhsExpr == "" {
			continue
		}
		offset := byteOffsetForDocumentPosition(doc, Position{Line: lineNo, Character: utf16Len(line)})
		rhsExpr := strings.TrimSpace(code[eq+1:])
		if diag, ok := a.noReturnValueDiagnostic(doc, lineNo, line, rhsExpr); ok {
			out = append(out, diag)
			continue
		}
		lhsType, ok := a.assignmentLHSType(doc, lineNo, line, lhsExpr, offset)
		if !ok {
			continue
		}
		lhsStart := strings.Index(line, lhsExpr)
		if lhsStart < 0 {
			lhsStart = 0
		}
		if setUsed {
			if valueDiagnosticType(lhsType) {
				out = append(out, assignmentDiagnostic("VB037", "vba/type/set-not-allowed", lineNo, line, lhsStart, lhsExpr, fmt.Sprintf("'Set' cannot be used with value type %q.", lhsType)))
				continue
			}
			rhsType, ok := a.resolveDocumentExpressionTypeAt(doc, rhsExpr, offset)
			if !ok || !concreteObjectDiagnosticType(lhsType) || !concreteObjectDiagnosticType(rhsType) {
				continue
			}
			rhsType = canonicalDiagnosticType(a.DB, rhsType)
			if assignable, known := a.DB.IsAssignable(lhsType, rhsType); known && !assignable {
				out = append(out, assignmentDiagnostic("VB038", "vba/type/incompatible-assignment", lineNo, line, lhsStart, lhsExpr, fmt.Sprintf("Cannot assign %s to %s.", rhsType, lhsType)))
			}
			continue
		}
		if !concreteObjectDiagnosticType(lhsType) {
			continue
		}
		rhsType, ok := a.resolveDocumentExpressionTypeAt(doc, rhsExpr, offset)
		if !ok || !concreteObjectDiagnosticType(rhsType) {
			continue
		}
		out = append(out, assignmentDiagnostic("VB036", "vba/type/set-required", lineNo, line, lhsStart, lhsExpr, "Object assignment requires 'Set'."))
	}
	return out
}

func assignmentLHSExpression(lhs string) (setUsed bool, expr string) {
	clean := strings.TrimSpace(lhs)
	lower := strings.ToLower(clean)
	if strings.HasPrefix(lower, "set ") {
		return true, strings.TrimSpace(clean[4:])
	}
	if strings.HasPrefix(lower, "let ") {
		return false, strings.TrimSpace(clean[4:])
	}
	return false, clean
}

func (a Analyzer) assignmentLHSType(doc Document, lineNo int, line, lhsExpr string, offset int) (string, bool) {
	if strings.Contains(lhsExpr, ".") {
		access, ok := a.memberAccessInfo(doc, lineNo, line, lhsExpr)
		if !ok || access.Member.ReturnType == "" {
			return "", false
		}
		return canonicalDiagnosticType(a.DB, access.Member.ReturnType), true
	}
	inferred, ok := a.inferWordTypeInfoAt(doc, lhsExpr, offset)
	if !ok {
		return "", false
	}
	return canonicalDiagnosticType(a.DB, inferred.Type), true
}

func (a Analyzer) noReturnValueDiagnostic(doc Document, lineNo int, line, rhsExpr string) (Diagnostic, bool) {
	if rhsExpr == "" || !strings.Contains(rhsExpr, ".") {
		return Diagnostic{}, false
	}
	access, ok := a.memberAccessInfo(doc, lineNo, line, rhsExpr)
	if !ok || access.Kind != "method" || access.Member.ReturnType != "" {
		return Diagnostic{}, false
	}
	exprStart := strings.Index(line, rhsExpr)
	if exprStart < 0 {
		exprStart = 0
	}
	return assignmentDiagnostic("VB039", "vba/type/no-return-value", lineNo, line, exprStart, rhsExpr, fmt.Sprintf("Method %q on %s does not return a value.", access.Member.Name, access.ReceiverType)), true
}

func canonicalDiagnosticType(db *vbadb.DB, typ string) string {
	if db != nil {
		if resolved, ok := db.ResolveType(typ); ok {
			return resolved.Name
		}
	}
	return strings.TrimSpace(typ)
}

func concreteObjectDiagnosticType(typ string) bool {
	typ = strings.TrimSpace(typ)
	return !lowConfidenceDiagnosticType(typ) && objectLikeType(typ)
}

func valueDiagnosticType(typ string) bool {
	switch strings.ToLower(strings.TrimSpace(typ)) {
	case "boolean", "byte", "currency", "date", "decimal", "double", "integer", "long", "longlong", "longptr", "single", "string":
		return true
	default:
		return false
	}
}

func assignmentDiagnostic(code, rule string, lineNo int, line string, exprStart int, expr, message string) Diagnostic {
	severity := "warning"
	if metadata, ok := staticrules.Lookup(code); ok {
		severity = string(metadata.DefaultSeverity)
	}
	return Diagnostic{
		Code:       code,
		Severity:   severity,
		Source:     "xlflow",
		Rule:       rule,
		Confidence: "high",
		Message:    message,
		Range: Range{
			Start: Position{Line: lineNo, Character: utf16Len(line[:max(0, min(exprStart, len(line)))])},
			End:   Position{Line: lineNo, Character: utf16Len(line[:max(0, min(exprStart+len(expr), len(line)))])},
		},
	}
}

type parsedCall struct {
	Target          string
	Arguments       []argument
	Line            string
	Start           int
	End             int
	Parenthesized   bool
	DiagnosticRange *Range
}

func callsOnLine(line string) []parsedCall {
	if isDeclarationCallPrefix(line) {
		return nil
	}
	parenCalls := filterAssignmentTargetCalls(line, parenCallsOnLine(line))
	var out []parsedCall
	if call, ok := parenlessCallOnLine(line); ok {
		for _, parenCall := range parenCalls {
			if parenthesizedArgumentPrefix(parenCall, call) {
				continue
			}
			out = append(out, parenCall)
		}
		out = append(out, call)
	} else {
		out = append(out, parenCalls...)
	}
	return out
}

func filterAssignmentTargetCalls(line string, calls []parsedCall) []parsedCall {
	if len(calls) == 0 {
		return nil
	}
	assignment := assignmentOperatorIndex(line)
	out := make([]parsedCall, 0, len(calls))
	for _, call := range calls {
		if callIsAssignmentTarget(line, assignment, call) {
			continue
		}
		out = append(out, call)
	}
	return out
}

func callIsAssignmentTarget(line string, assignment int, call parsedCall) bool {
	if assignment >= 0 && call.Start < assignment && call.End <= assignment {
		prefix := strings.Fields(strings.ToLower(strings.TrimSpace(line[:min(call.Start, len(line))])))
		return len(prefix) == 0 || (len(prefix) == 1 && (prefix[0] == "let" || prefix[0] == "set"))
	}
	prefix := strings.Fields(strings.ToLower(strings.TrimSpace(line[:min(call.Start, len(line))])))
	return (len(prefix) == 1 && prefix[0] == "redim") || (len(prefix) == 2 && prefix[0] == "redim" && prefix[1] == "preserve")
}

func parenthesizedArgumentPrefix(inner, outer parsedCall) bool {
	if !strings.EqualFold(inner.Target, outer.Target) || inner.Start != outer.Start || inner.End > outer.End {
		return false
	}
	if len(inner.Arguments) != 1 || len(outer.Arguments) == 0 {
		return false
	}
	return strings.HasPrefix(strings.TrimSpace(outer.Arguments[0].Text), "(")
}

func isDeclarationCallPrefix(text string) bool {
	trimmed := strings.TrimSpace(text)
	lower := strings.ToLower(trimmed)
	for _, prefix := range []string{
		"sub ",
		"public sub ",
		"private sub ",
		"friend sub ",
		"function ",
		"public function ",
		"private function ",
		"friend function ",
		"property get ",
		"property let ",
		"property set ",
		"public property ",
		"private property ",
		"friend property ",
		"declare ",
		"public declare ",
		"private declare ",
	} {
		if strings.HasPrefix(lower, prefix) {
			return true
		}
	}
	return false
}

func parenCallsOnLine(line string) []parsedCall {
	var out []parsedCall
	inString := false
	bracketDepth := 0
	for i := 0; i < len(line); i++ {
		if bracketDepth > 0 {
			if line[i] == ']' {
				bracketDepth--
			}
			continue
		}
		switch line[i] {
		case '[':
			if !inString {
				bracketDepth++
			}
		case '"':
			if inString && i+1 < len(line) && line[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '(':
			if inString {
				continue
			}
			target := callTargetBeforeOpen(line[:i])
			if target == "" {
				continue
			}
			close := matchingParen(line, i)
			if close < 0 {
				continue
			}
			start := strings.LastIndex(line[:i], target)
			if start < 0 {
				start = max(0, i-len(target))
			}
			out = append(out, parsedCall{
				Target:        target,
				Arguments:     parseArguments(line[i+1 : close]),
				Line:          line,
				Start:         start,
				End:           close + 1,
				Parenthesized: true,
			})
		}
	}
	return out
}

func parenlessCallOnLine(line string) (parsedCall, bool) {
	text := strings.TrimLeft(line, " \t")
	if strings.TrimSpace(text) == "" {
		return parsedCall{}, false
	}
	lower := strings.ToLower(strings.TrimSpace(text))
	for _, prefix := range []string{"if ", "elseif ", "do ", "loop ", "for ", "dim ", "set ", "let ", "with ", "select ", "case ", "option ", "end ", "debug.print"} {
		if strings.HasPrefix(lower, prefix) {
			return parsedCall{}, false
		}
	}
	sep := firstTopLevelWhitespace(text)
	if sep < 0 {
		return parsedCall{}, false
	}
	head := strings.TrimSpace(text[:sep])
	argsText := strings.TrimSpace(text[sep+1:])
	target := callTargetBeforeOpenLike(head)
	if target == "" || !isParenlessCallTarget(target) || hasTopLevelAssignmentOperator(argsText) {
		return parsedCall{}, false
	}
	start := strings.LastIndex(line, target)
	if start < 0 {
		start = 0
	}
	return parsedCall{Target: target, Arguments: parseArguments(argsText), Line: line, Start: start, End: len(line)}, true
}

func isParenlessCallTarget(target string) bool {
	target = strings.TrimSpace(target)
	if target == "" || strings.HasSuffix(target, ".") {
		return false
	}
	parts := splitMemberExpression(target)
	if len(parts) == 0 {
		return false
	}
	for i, part := range parts {
		part = strings.TrimSpace(part)
		if part == "" {
			// A leading dot is valid inside a With block; empty components in
			// the middle or at the end are not valid call targets.
			if i == 0 && strings.HasPrefix(strings.TrimSpace(target), ".") {
				continue
			}
			return false
		}
		if open := strings.IndexByte(part, '('); open >= 0 {
			if !isIdentifier(strings.TrimSpace(part[:open])) {
				return false
			}
			// VBA permits chained default-member/indexing calls such as
			// dict("k")("1"). Reject anything other than another complete
			// parenthesized suffix after each closing parenthesis.
			suffix := strings.TrimSpace(part[open:])
			for suffix != "" {
				if suffix[0] != '(' {
					return false
				}
				close := matchingParen(suffix, 0)
				if close < 0 {
					return false
				}
				suffix = strings.TrimSpace(suffix[close+1:])
			}
			continue
		}
		if !isIdentifier(part) {
			return false
		}
	}
	return true
}

func firstTopLevelWhitespace(text string) int {
	inString := false
	depth := 0
	bracketDepth := 0
	for i := 0; i < len(text); i++ {
		if bracketDepth > 0 {
			if text[i] == ']' {
				bracketDepth--
			}
			continue
		}
		switch text[i] {
		case '[':
			if !inString {
				bracketDepth++
			}
		case '"':
			if inString && i+1 < len(text) && text[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '(':
			if !inString {
				depth++
			}
		case ')':
			if !inString && depth > 0 {
				depth--
			}
		case ' ', '\t':
			if !inString && depth == 0 {
				return i
			}
		}
	}
	return -1
}

func callTargetBeforeOpenLike(prefix string) string {
	target := expressionBefore(prefix)
	target = strings.TrimSpace(target)
	if strings.HasPrefix(strings.ToLower(target), "call ") {
		target = strings.TrimSpace(target[len("call "):])
	}
	return strings.TrimSpace(target)
}

func matchingParen(line string, open int) int {
	inString := false
	depth := 0
	bracketDepth := 0
	for i := open; i < len(line); i++ {
		if bracketDepth > 0 {
			if line[i] == ']' {
				bracketDepth--
			}
			continue
		}
		switch line[i] {
		case '[':
			if !inString {
				bracketDepth++
			}
		case '"':
			if inString && i+1 < len(line) && line[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '(':
			if !inString {
				depth++
			}
		case ')':
			if !inString {
				depth--
				if depth == 0 {
					return i
				}
			}
		}
	}
	return -1
}

func diagnosticsForCallArguments(lineNo int, call parsedCall, sig Signature, confirmedMethod bool) []Diagnostic {
	messages := make([]string, 0, 2)
	minArgs, maxArgs := signatureArityForCall(call, sig)
	got := len(call.Arguments)
	if got < minArgs {
		messages = append(messages, fmt.Sprintf("Argument count mismatch: %s expects at least %d argument(s), got %d.", sigLabelName(sig.Label), minArgs, got))
	}
	if maxArgs >= 0 && got > maxArgs {
		messages = append(messages, fmt.Sprintf("Argument count mismatch: %s expects at most %d argument(s), got %d.", sigLabelName(sig.Label), maxArgs, got))
	}
	seenNamed := make(map[string]bool)
	namedArgumentsStarted := false
	for _, arg := range call.Arguments {
		if arg.Name == "" {
			if namedArgumentsStarted {
				messages = append(messages, "Positional arguments cannot follow a named argument.")
			}
			continue
		}
		namedArgumentsStarted = true
		key := strings.ToLower(strings.TrimSpace(arg.Name))
		if seenNamed[key] {
			messages = append(messages, fmt.Sprintf("Named argument %s is supplied more than once.", arg.Name))
			continue
		}
		seenNamed[key] = true
		if !signatureHasParameter(sig.Parameters, arg.Name) {
			msg := fmt.Sprintf("Unknown named argument: %s.", arg.Name)
			if suggestion, ok := closestParameterName(sig.Parameters, arg.Name); ok {
				msg += fmt.Sprintf(" Did you mean %q?", suggestion)
			}
			messages = append(messages, msg)
		}
	}
	if len(messages) == 0 && confirmedMethod && minArgs > 0 {
		var required []string
		for _, p := range sig.Parameters {
			if !p.Optional && !p.ParamArray {
				required = append(required, p.Name)
			}
		}
		if missing := omittedCallParameters(sig.Parameters, call.Arguments, required); len(missing) > 0 {
			messages = append(messages, "Missing required argument(s): "+strings.Join(missing, ", ")+".")
		}
	}
	if len(messages) == 0 {
		return nil
	}
	return []Diagnostic{compileEquivalentCallDiagnostic(lineNo, call, strings.Join(messages, " "))}
}

func signatureArityForCall(call parsedCall, sig Signature) (min int, max int) {
	if strings.EqualFold(sig.receiverType, "VBA.Global") && strings.EqualFold(sig.memberName, "Seek") {
		if call.Parenthesized {
			return 1, 1
		}
		return 2, 2
	}
	return signatureArity(sig.Parameters)
}

func signatureArity(params []Parameter) (min int, max int) {
	max = len(params)
	for _, param := range params {
		if param.ParamArray {
			max = -1
			continue
		}
		if !param.Optional {
			min++
		}
	}
	return min, max
}

func signatureHasParameter(params []Parameter, name string) bool {
	for _, param := range params {
		if strings.EqualFold(param.Name, name) {
			return true
		}
	}
	return false
}

func closestParameterName(params []Parameter, name string) (string, bool) {
	candidates := make([]string, 0, len(params))
	for _, param := range params {
		candidates = append(candidates, param.Name)
	}
	return closestName(candidates, name)
}

func closestName(candidates []string, name string) (string, bool) {
	name = strings.TrimSpace(name)
	if name == "" {
		return "", false
	}
	best := ""
	bestDistance := 4
	for _, candidate := range candidates {
		candidate = strings.TrimSpace(candidate)
		if candidate == "" || strings.EqualFold(candidate, name) {
			continue
		}
		distance := editDistance(strings.ToLower(name), strings.ToLower(candidate))
		if distance < bestDistance || distance == bestDistance && (best == "" || strings.ToLower(candidate) < strings.ToLower(best)) {
			best = candidate
			bestDistance = distance
		}
	}
	limit := 1
	if len(name) >= 4 {
		limit = 2
	}
	if best == "" || bestDistance > limit {
		return "", false
	}
	return best, true
}

func editDistance(a, b string) int {
	if a == b {
		return 0
	}
	ar := []rune(a)
	br := []rune(b)
	prev := make([]int, len(br)+1)
	for j := range prev {
		prev[j] = j
	}
	for i, ra := range ar {
		current := make([]int, len(br)+1)
		current[0] = i + 1
		for j, rb := range br {
			cost := 0
			if ra != rb {
				cost = 1
			}
			current[j+1] = min(min(current[j]+1, prev[j+1]+1), prev[j]+cost)
		}
		prev = current
	}
	return prev[len(br)]
}

func callDiagnostic(lineNo int, call parsedCall, msg string) Diagnostic {
	return callDiagnosticWithRule(lineNo, call, "VB030", "warning", msg)
}

func compileEquivalentCallDiagnostic(lineNo int, call parsedCall, msg string) Diagnostic {
	severity := "error"
	if metadata, ok := staticrules.Lookup("VB045"); ok {
		severity = string(metadata.DefaultSeverity)
	}
	return callDiagnosticWithRule(lineNo, call, "VB045", severity, msg)
}

func callDiagnosticWithRule(lineNo int, call parsedCall, code, severity, msg string) Diagnostic {
	r := Range{
		Start: Position{Line: lineNo, Character: utf16Len(call.Line[:max(0, min(call.Start, len(call.Line)))])},
		End:   Position{Line: lineNo, Character: utf16Len(call.Line[:max(0, min(call.End, len(call.Line)))])},
	}
	if call.DiagnosticRange != nil {
		r = *call.DiagnosticRange
	}
	return Diagnostic{
		Code:     code,
		Severity: severity,
		Source:   "xlflow",
		Message:  msg,
		Range:    r,
	}
}

func hasOptionExplicit(source string) bool {
	for _, line := range normalizedLines(source) {
		text := strings.TrimSpace(stripLineComment(line))
		if text == "" {
			continue
		}
		if strings.EqualFold(text, "Option Explicit") {
			return true
		}
	}
	return false
}

func sigLabelName(label string) string {
	name := strings.TrimSpace(label)
	if idx := strings.Index(name, "("); idx >= 0 {
		name = name[:idx]
	}
	if idx := strings.Index(name, " As "); idx >= 0 {
		name = name[:idx]
	}
	if idx := strings.LastIndex(name, "."); idx >= 0 {
		name = name[idx+1:]
	}
	return strings.TrimSpace(name)
}

func symbolSignatureLabel(sym Symbol) string {
	var b strings.Builder
	b.WriteString(sym.Name)
	b.WriteString("(")
	for i, param := range sym.Parameters {
		if i > 0 {
			b.WriteString(", ")
		}
		writeParameterLabel(&b, param)
	}
	b.WriteString(")")
	if sym.ReturnType != "" {
		b.WriteString(" As ")
		b.WriteString(sym.ReturnType)
	}
	return b.String()
}

func writeParameterLabel(b *strings.Builder, param Parameter) {
	if param.ParamArray {
		b.WriteString("ParamArray ")
	} else if param.Optional {
		b.WriteString("Optional ")
	}
	b.WriteString(param.Name)
	if param.Type != "" {
		b.WriteString(" As ")
		b.WriteString(param.Type)
	}
}

func lastUnclosedParen(prefix string) int {
	inString := false
	var stack []int
	for i := 0; i < len(prefix); i++ {
		switch prefix[i] {
		case '"':
			if inString && i+1 < len(prefix) && prefix[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '(':
			if !inString {
				stack = append(stack, i)
			}
		case ')':
			if !inString && len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		}
	}
	if len(stack) == 0 {
		return -1
	}
	return stack[len(stack)-1]
}

func callTargetBeforeOpen(prefix string) string {
	target := expressionBefore(prefix)
	target = strings.TrimSpace(target)
	if strings.HasPrefix(strings.ToLower(target), "call ") {
		target = strings.TrimSpace(target[len("call "):])
	}
	target = suffixAfterLastUnmatchedOpen(target)
	target = lastTopLevelSpaceSeparatedField(target)
	return strings.TrimSpace(target)
}

func suffixAfterLastUnmatchedOpen(text string) string {
	stack := make([]int, 0, 2)
	inString := false
	for i := 0; i < len(text); i++ {
		switch text[i] {
		case '"':
			if inString && i+1 < len(text) && text[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '(':
			if !inString {
				stack = append(stack, i)
			}
		case ')':
			if !inString && len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		}
	}
	if len(stack) == 0 {
		return text
	}
	return strings.TrimSpace(text[stack[len(stack)-1]+1:])
}

func lastTopLevelSpaceSeparatedField(text string) string {
	text = strings.TrimSpace(text)
	if text == "" {
		return ""
	}
	targetDepth := unmatchedParenDepth(text)
	inString := false
	depth := 0
	start := 0
	for i := 0; i < len(text); i++ {
		switch text[i] {
		case '"':
			if inString && i+1 < len(text) && text[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '(':
			if !inString {
				depth++
			}
		case ')':
			if !inString && depth > 0 {
				depth--
			}
		case ',', ' ', '\t':
			if !inString && callTargetBoundaryDepth(depth, targetDepth) {
				start = i + 1
			}
		}
	}
	return strings.TrimSpace(text[start:])
}

func unmatchedParenDepth(text string) int {
	inString := false
	depth := 0
	for i := 0; i < len(text); i++ {
		switch text[i] {
		case '"':
			if inString && i+1 < len(text) && text[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '(':
			if !inString {
				depth++
			}
		case ')':
			if !inString && depth > 0 {
				depth--
			}
		}
	}
	return depth
}

func callTargetBoundaryDepth(depth, targetDepth int) bool {
	return depth == 0 || (targetDepth > 0 && depth == targetDepth)
}

func parseArguments(text string) []argument {
	if strings.TrimSpace(text) == "" {
		return nil
	}
	parts := splitTopLevel(text, ',')
	args := make([]argument, 0, len(parts))
	for _, part := range parts {
		argText := strings.TrimSpace(part)
		arg := argument{Text: argText}
		if name, value, ok := strings.Cut(argText, ":="); ok && isIdentifier(strings.TrimSpace(name)) {
			arg.Name = strings.TrimSpace(name)
			arg.Text = strings.TrimSpace(value)
		}
		args = append(args, arg)
	}
	return args
}

func splitTopLevel(text string, sep byte) []string {
	inString := false
	depth := 0
	bracketDepth := 0
	start := 0
	var out []string
	for i := 0; i < len(text); i++ {
		if bracketDepth > 0 {
			if text[i] == ']' {
				bracketDepth--
			}
			continue
		}
		switch text[i] {
		case '[':
			if !inString {
				bracketDepth++
			}
		case '"':
			if inString && i+1 < len(text) && text[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '(':
			if !inString {
				depth++
			}
		case ')':
			if !inString && depth > 0 {
				depth--
			}
		default:
			if text[i] == sep && !inString && depth == 0 {
				out = append(out, text[start:i])
				start = i + 1
			}
		}
	}
	out = append(out, text[start:])
	return out
}

func hasTopLevelAssignmentOperator(text string) bool {
	inString := false
	depth := 0
	bracketDepth := 0
	for i := 0; i < len(text); i++ {
		if bracketDepth > 0 {
			if text[i] == ']' {
				bracketDepth--
			}
			continue
		}
		switch text[i] {
		case '[':
			if !inString {
				bracketDepth++
			}
		case '"':
			if inString && i+1 < len(text) && text[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '(':
			if !inString {
				depth++
			}
		case ')':
			if !inString && depth > 0 {
				depth--
			}
		case '=':
			if !inString && depth == 0 && (i == 0 || text[i-1] != ':') {
				return true
			}
		}
	}
	return false
}

func isIdentifier(value string) bool {
	if value == "" {
		return false
	}
	for i, r := range value {
		if i == 0 {
			if !isIdentStartRune(r) {
				return false
			}
			continue
		}
		if !isIdentRune(r) {
			return false
		}
	}
	return true
}

func (a Analyzer) typeCompletions(prefix string, replaceRange Range, doc Document, open []Document) ([]Completion, error) {
	var out []Completion
	for _, typ := range a.typeCompletionNames() {
		if !completionMatches(typ.Label, prefix) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:        typ.Label,
			Kind:         "type",
			Detail:       typ.Detail,
			ReplaceRange: &replace,
		})
	}
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, replaceRange.End, open, WorkspaceSymbolQuery{Text: prefix, Mode: WorkspaceSymbolQueryPrefix, TypeNamespace: true})
	if err != nil {
		return nil, err
	}
	currentProcedure := currentProcedureNameForDocument(doc, replaceRange.End)
	intro := strings.Fields(utf16Prefix(lineAt(doc.AnalysisSource(), replaceRange.Start.Line), replaceRange.Start.Character))
	newContext := len(intro) > 0 && strings.EqualFold(intro[len(intro)-1], "New")
	for _, sym := range a.completionTypeScopeSymbols(doc, syms) {
		if newContext && standardModuleQualifier(sym) {
			continue
		}
		if !a.visibleCompletionSymbol(doc, currentProcedure, sym) || (!typeSymbolCompletion(sym) && !standardModuleQualifier(sym)) || !completionMatches(sym.Name, prefix) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:        sym.Name,
			Kind:         completionKindForSourceSymbol(sym),
			Detail:       sym.Detail,
			ReplaceRange: &replace,
		})
	}
	return uniqueCompletions(out), nil
}

func (a Analyzer) progIDCompletions(prefix string, replaceRange Range, quoteInsert bool) []Completion {
	var out []Completion
	for _, progID := range a.DB.ProgIDsList() {
		if !completionMatches(progID, prefix) {
			continue
		}
		replace := replaceRange
		insertText := progID
		if quoteInsert {
			insertText = `"` + progID + `"`
		}
		detail := "ProgID"
		if typ, ok := a.DB.ResolveProgID(progID); ok {
			detail = typ.Name
		}
		progIDKind := progIDVersionKind(progID)
		detail = strings.TrimSpace(detail + " - " + progIDKind + " ProgID")
		out = append(out, Completion{
			Label:        progID,
			Kind:         "type",
			Detail:       detail,
			InsertText:   insertText,
			SortText:     progIDSortText(progID),
			ReplaceRange: &replace,
		})
	}
	return uniqueCompletions(out)
}

func progIDVersionKind(progID string) string {
	if progIDHasVersionSuffix(progID) {
		return "versioned"
	}
	return "version-independent"
}

func progIDSortText(progID string) string {
	prefix := "1:"
	if progIDHasVersionSuffix(progID) {
		prefix = "2:"
	}
	return prefix + strings.ToLower(progID)
}

func progIDHasVersionSuffix(progID string) bool {
	parts := strings.Split(progID, ".")
	if len(parts) < 2 {
		return false
	}
	last := parts[len(parts)-1]
	if last == "" {
		return false
	}
	for _, r := range last {
		if r < '0' || r > '9' {
			return false
		}
	}
	return true
}

func (a Analyzer) namespaceCompletions(namespace, prefix string) []Completion {
	namespace = strings.TrimSpace(namespace)
	if namespace == "" || strings.Contains(namespace, ".") {
		return nil
	}
	var out []Completion
	for _, name := range a.DB.TypeNames() {
		library, short, ok := strings.Cut(name, ".")
		if !ok || !strings.EqualFold(library, namespace) || !completionMatches(short, prefix) {
			continue
		}
		out = append(out, Completion{
			Label:  short,
			Kind:   "type",
			Detail: name,
		})
	}
	return uniqueCompletions(out)
}

func (a Analyzer) callCompletions(prefix string, replaceRange Range, doc Document, pos Position, open []Document) ([]Completion, error) {
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: prefix, Mode: WorkspaceSymbolQueryPrefix})
	if err != nil {
		return nil, err
	}
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	var out []Completion
	for _, sym := range a.completionScopeSymbols(doc, currentProcedure, syms) {
		if (!callableCompletionSymbol(sym) && !standardModuleQualifier(sym)) || !a.visibleCompletionSymbol(doc, currentProcedure, sym) || !completionMatches(sym.Name, prefix) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:        sym.Name,
			Kind:         completionKindForSourceSymbol(sym),
			Detail:       sym.Detail,
			ReplaceRange: &replace,
		})
	}
	return uniqueCompletions(out), nil
}

func (a Analyzer) namedArgumentCompletionContext(doc Document, pos Position) (argPrefix string, replaceRange Range, call callContext, ok bool) {
	line := lineAt(doc.AnalysisSource(), pos.Line)
	prefix := utf16Prefix(line, pos.Character)
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	if strings.HasSuffix(beforeWord, ":=") {
		return "", Range{}, callContext{}, false
	}
	logicalPrefix := logicalCallPrefixAt(doc.AnalysisSource(), pos)
	call, ok = callContextFromPrefix(logicalPrefix)
	if !ok || call.Target == "" {
		return "", Range{}, callContext{}, false
	}
	start := len(prefix) - len(wordPrefix)
	return wordPrefix, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(prefix[:start])},
		End:   pos,
	}, call, true
}

func (a Analyzer) namedArgumentCompletions(doc Document, pos Position, open []Document, call callContext, prefix string, replaceRange Range) ([]Completion, error) {
	sig, ok, err := a.resolveCallSignature(doc, call.Target, pos, open)
	if err != nil || !ok || len(sig.Parameters) == 0 {
		return nil, err
	}
	used := map[string]bool{}
	for _, arg := range call.Arguments {
		if arg.Name != "" {
			used[strings.ToLower(arg.Name)] = true
		}
	}
	out := make([]Completion, 0, len(sig.Parameters))
	for _, param := range sig.Parameters {
		if param.Name == "" || used[strings.ToLower(param.Name)] || !completionMatches(param.Name, prefix) {
			continue
		}
		replace := replaceRange
		detail := param.Type
		if param.Optional {
			detail = strings.TrimSpace("Optional " + detail)
		}
		out = append(out, Completion{
			Label:        param.Name + ":=",
			Kind:         "variable",
			Detail:       detail,
			InsertText:   param.Name + ":=${1}",
			Snippet:      true,
			ReplaceRange: &replace,
		})
	}
	return uniqueCompletions(out), nil
}

func (a Analyzer) setRHSCompletions(prefix string, replaceRange Range, doc Document, pos Position, open []Document) ([]Completion, error) {
	var out []Completion
	replace := replaceRange
	if completionMatches("New", prefix) {
		out = append(out, Completion{
			Label:        "New",
			Kind:         "keyword",
			Detail:       "Create a new object instance",
			InsertText:   "New ${1:Collection}",
			Snippet:      true,
			ReplaceRange: &replace,
		})
	}
	if completionMatches("Nothing", prefix) {
		out = append(out, Completion{
			Label:        "Nothing",
			Kind:         "constant",
			Detail:       "Object literal",
			ReplaceRange: &replace,
		})
	}
	if completionMatches("CreateObject", prefix) {
		out = append(out, Completion{
			Label:        "CreateObject",
			Kind:         "function",
			Detail:       "Create object from ProgID",
			InsertText:   "CreateObject(\"${1:Scripting.Dictionary}\")",
			Snippet:      true,
			ReplaceRange: &replace,
		})
	}
	for _, member := range a.DB.Members("VBA.Global") {
		if !completionMatches(member.Name, prefix) || !objectLikeType(member.ReturnType) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:        member.Name,
			Kind:         "function",
			Detail:       a.signatureFromMember("VBA.Global", member, "method").Label,
			ReplaceRange: &replace,
		})
	}
	for _, global := range a.DB.GlobalsList() {
		if !completionMatches(global.Name, prefix) || !objectLikeType(global.ReturnType) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:        global.Name,
			Kind:         "variable",
			Detail:       global.ReturnType,
			ReplaceRange: &replace,
		})
	}
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: prefix, Mode: WorkspaceSymbolQueryPrefix})
	if err != nil {
		return nil, err
	}
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	for _, sym := range syms {
		if !a.visibleCompletionSymbol(doc, currentProcedure, sym) || !completionMatches(sym.Name, prefix) {
			continue
		}
		if !setRHSCompletionSymbol(sym) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:        sym.Name,
			Kind:         completionKindForSourceSymbol(sym),
			Detail:       sym.Detail,
			ReplaceRange: &replace,
		})
	}
	return uniqueCompletions(out), nil
}

func (a Analyzer) valueRHSCompletions(prefix string, replaceRange Range, doc Document, pos Position, open []Document) ([]Completion, error) {
	var out []Completion
	out = append(out, builtinLiteralCompletions(prefix, replaceRange)...)
	out = append(out, a.vbaGlobalMemberCompletions(prefix, replaceRange)...)
	for _, constant := range a.DB.ConstantsList() {
		if !completionMatches(constant.Name, prefix) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:         constant.Name,
			Kind:          "constant",
			Detail:        firstNonEmpty(constant.EnumGroup, constant.Type, constant.Kind),
			Documentation: constant.Summary,
			ReplaceRange:  &replace,
		})
	}
	for _, global := range a.DB.GlobalsList() {
		if !completionMatches(global.Name, prefix) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:        global.Name,
			Kind:         "variable",
			Detail:       global.ReturnType,
			ReplaceRange: &replace,
		})
	}
	for _, control := range a.positiveFormControls(doc) {
		if !completionMatches(control.Name, prefix) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:        control.Name,
			Kind:         "variable",
			Detail:       control.Type,
			ReplaceRange: &replace,
		})
	}
	out = append(out, localValueCompletionsFromSource(doc, pos, prefix, replaceRange)...)
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: prefix, Mode: WorkspaceSymbolQueryPrefix})
	if err != nil {
		return nil, err
	}
	syms = a.positiveLegacySourceSymbols(doc, syms)
	currentProcedure := currentProcedureNameForDocument(doc, pos)
	for _, sym := range a.completionScopeSymbols(doc, currentProcedure, syms) {
		if !a.visibleCompletionSymbol(doc, currentProcedure, sym) || !completionMatches(sym.Name, prefix) {
			continue
		}
		if !valueRHSCompletionSymbol(sym) && !standardModuleQualifier(sym) && !strings.EqualFold(sym.Kind, "enum") {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:        sym.Name,
			Kind:         completionKindForSourceSymbol(sym),
			Detail:       sym.Detail,
			ReplaceRange: &replace,
		})
	}
	return uniqueCompletions(out), nil
}

func localValueCompletionsFromSource(doc Document, pos Position, prefix string, replaceRange Range) []Completion {
	lines := documentLines(doc)
	if pos.Line >= len(lines) {
		return nil
	}
	startLine := 0
	if scope, ok := currentProcedureRangeForDocument(doc, pos); ok {
		startLine = scope.Start.Line
	}
	var out []Completion
	dimRe := regexp.MustCompile(`(?i)^\s*Dim\s+([A-Za-z_][A-Za-z0-9_]*)\s*(?:As\s+([A-Za-z_][A-Za-z0-9_.]*))?`)
	constRe := regexp.MustCompile(`(?i)^\s*(?:Private\s+|Public\s+)?Const\s+([A-Za-z_][A-Za-z0-9_]*)\s*(?:As\s+([A-Za-z_][A-Za-z0-9_.]*))?`)
	for lineNo := startLine; lineNo <= pos.Line && lineNo < len(lines); lineNo++ {
		text := stripLineComment(lines[lineNo])
		if m := dimRe.FindStringSubmatch(text); len(m) > 0 {
			if completionMatches(m[1], prefix) {
				replace := replaceRange
				out = append(out, Completion{
					Label:        m[1],
					Kind:         "variable",
					Detail:       firstNonEmpty(m[2], "Variant"),
					ReplaceRange: &replace,
				})
			}
		}
		if m := constRe.FindStringSubmatch(text); len(m) > 0 {
			if completionMatches(m[1], prefix) {
				replace := replaceRange
				out = append(out, Completion{
					Label:        m[1],
					Kind:         "constant",
					Detail:       firstNonEmpty(m[2], "Variant"),
					ReplaceRange: &replace,
				})
			}
		}
	}
	return out
}

type typeCompletionName struct {
	Label  string
	Detail string
}

func (a Analyzer) typeCompletionNames() []typeCompletionName {
	seen := map[string]bool{}
	out := make([]typeCompletionName, 0)
	add := func(label, detail string) {
		label = strings.TrimSpace(label)
		if label == "" {
			return
		}
		key := strings.ToLower(label)
		if seen[key] {
			return
		}
		seen[key] = true
		out = append(out, typeCompletionName{Label: label, Detail: detail})
	}
	for _, name := range builtinVBATypeNames {
		add(name, "VBA built-in type")
	}
	for _, name := range a.DB.TypeNames() {
		add(name, "type")
	}
	for _, canonical := range a.DB.Aliases {
		typ, ok := a.DB.ResolveType(canonical)
		if !ok {
			continue
		}
		for _, label := range append([]string{shortTypeName(typ.Name)}, typ.Aliases...) {
			detail := typ.Name
			if strings.EqualFold(label, typ.Name) {
				detail = "type"
			}
			add(label, detail)
		}
	}
	sort.SliceStable(out, func(i, j int) bool {
		return strings.ToLower(out[i].Label) < strings.ToLower(out[j].Label)
	})
	return out
}

var builtinVBATypeNames = []string{
	"Boolean",
	"Byte",
	"Currency",
	"Date",
	"Decimal",
	"Double",
	"Integer",
	"Long",
	"LongLong",
	"LongPtr",
	"Object",
	"Single",
	"String",
	"Variant",
}

func shortTypeName(name string) string {
	if idx := strings.LastIndex(name, "."); idx >= 0 {
		return name[idx+1:]
	}
	return name
}

func typeSymbolCompletion(sym Symbol) bool {
	switch strings.ToLower(sym.Kind) {
	case "type", "enum":
		return true
	case "module":
		return strings.EqualFold(sym.ModuleKind, "class")
	default:
		return false
	}
}

func (a Analyzer) visibleCompletionSymbol(doc Document, currentProcedure string, sym Symbol) bool {
	if strings.EqualFold(sym.Kind, "module") {
		return true
	}
	if sym.Parent != "" && !strings.EqualFold(sym.Kind, "enum_member") {
		return currentProcedure != "" && strings.EqualFold(sym.Parent, currentProcedure) && a.sameDocumentSymbol(doc, sym)
	}
	if a.sameDocumentSymbol(doc, sym) {
		return true
	}
	return !strings.EqualFold(sym.Visibility, "Private")
}

func currentProcedureNameForDocument(doc Document, pos Position) string {
	name, _ := currentProcedureForDocument(doc, pos)
	return name
}

func currentProcedureRangeForDocument(doc Document, pos Position) (Range, bool) {
	_, scope := currentProcedureForDocument(doc, pos)
	if scope == nil {
		return Range{}, false
	}
	return *scope, true
}

func currentProcedureForDocument(doc Document, pos Position) (string, *Range) {
	if snapshot := analysisSnapshotForDocument(doc); snapshot != nil {
		return snapshot.procedureAt(pos)
	}
	return currentProcedureForLines(documentLines(doc), pos)
}

func currentProcedureForLines(lines []string, pos Position) (string, *Range) {
	depth := 0
	current := ""
	var scope *Range
	for lineNo, line := range lines {
		if lineNo > pos.Line && scope == nil {
			break
		}
		text := strings.TrimSpace(line[:codeLimit(line)])
		if text == "" {
			continue
		}
		lower := strings.ToLower(text)
		switch {
		case strings.HasPrefix(lower, "end sub") || strings.HasPrefix(lower, "end function") || strings.HasPrefix(lower, "end property"):
			if depth > 0 {
				depth--
			}
			if depth == 0 {
				if scope != nil {
					scope.End = Position{Line: lineNo, Character: utf16Len(line)}
				}
				if lineNo < pos.Line {
					current = ""
					scope = nil
				}
				if lineNo >= pos.Line {
					return current, scope
				}
			}
		case procedureStartLine(lower):
			if lineNo > pos.Line {
				return current, scope
			}
			depth++
			if depth == 1 {
				current = procedureNameFromLine(text)
				scope = &Range{Start: Position{Line: lineNo, Character: 0}, End: Position{Line: len(lines), Character: 0}}
			}
		}
	}
	return current, scope
}

type procedureScope struct {
	name   string
	range_ Range
}

type documentTypeContext struct {
	lines           []string
	symbols         []Symbol
	procedures      []procedureScope
	procedureByLine []int
	index           *documentIndex
}

func newDocumentTypeContext(doc Document, lines []string, symbols []Symbol, index *documentIndex) *documentTypeContext {
	ctx := &documentTypeContext{
		lines:           lines,
		symbols:         symbols,
		procedureByLine: make([]int, len(lines)),
		index:           index,
	}
	for i := range ctx.procedureByLine {
		ctx.procedureByLine[i] = -1
	}
	if snapshot := analysisSnapshotForDocument(doc); snapshot != nil {
		snapshot.initProcedures()
		ctx.procedures = make([]procedureScope, len(snapshot.procedures))
		for i, procedure := range snapshot.procedures {
			ctx.procedures[i] = procedureScope{name: procedure.Name, range_: procedure.Range}
		}
		copy(ctx.procedureByLine, snapshot.procedureLines)
		return ctx
	}
	depth := 0
	active := -1
	for lineNo, line := range lines {
		text := strings.TrimSpace(line[:codeLimit(line)])
		if text == "" {
			continue
		}
		lower := strings.ToLower(text)
		switch {
		case strings.HasPrefix(lower, "end sub") || strings.HasPrefix(lower, "end function") || strings.HasPrefix(lower, "end property"):
			if depth > 0 {
				depth--
			}
			if depth == 0 && active >= 0 {
				ctx.procedures[active].range_.End = Position{Line: lineNo, Character: utf16Len(line)}
				active = -1
			}
		case procedureStartLine(lower):
			depth++
			if depth == 1 {
				name := procedureNameFromLine(text)
				if name != "" {
					ctx.procedures = append(ctx.procedures, procedureScope{
						name:   name,
						range_: Range{Start: Position{Line: lineNo}, End: Position{Line: len(lines)}},
					})
					active = len(ctx.procedures) - 1
				}
			}
		}
	}
	for index, procedure := range ctx.procedures {
		lastLine := min(procedure.range_.End.Line, len(ctx.procedureByLine)-1)
		for lineNo := procedure.range_.Start.Line; lineNo <= lastLine; lineNo++ {
			ctx.procedureByLine[lineNo] = index
		}
	}
	return ctx
}

func (a Analyzer) documentIndexFor(doc Document) (*documentIndex, bool) {
	load := func() ([]Symbol, error) {
		parsed, closeParsed, err := parsedDocumentForDocument(doc)
		if err != nil {
			return nil, err
		}
		defer closeParsed()
		return a.inspectDocumentSourceSymbols(doc, parsed)
	}
	if snapshot := analysisSnapshotForDocument(doc); snapshot != nil {
		index, _, err := snapshot.documentIndex(load)
		return index, err == nil && index != nil
	}
	syms, err := load()
	if err != nil {
		return nil, false
	}
	lines := documentLines(doc)
	procedures, procedureLines := procedureIndexForLines(lines)
	return buildDocumentIndex(doc.AnalysisSource(), lines, procedures, procedureLines, syms), true
}

func (c *documentTypeContext) procedureAt(pos Position) (string, *Range) {
	if c == nil {
		return "", nil
	}
	if pos.Line < 0 || pos.Line >= len(c.procedureByLine) {
		return "", nil
	}
	index := c.procedureByLine[pos.Line]
	if index < 0 || index >= len(c.procedures) {
		return "", nil
	}
	scope := &c.procedures[index]
	if comparePosition(scope.range_.Start, pos) <= 0 && comparePosition(pos, scope.range_.End) <= 0 {
		return scope.name, &scope.range_
	}
	return "", nil
}

func procedureNameFromLine(text string) string {
	fields := strings.Fields(text)
	for len(fields) > 0 {
		switch strings.ToLower(fields[0]) {
		case "public", "private", "friend", "static":
			fields = fields[1:]
		default:
			goto done
		}
	}
done:
	if len(fields) == 0 {
		return ""
	}
	switch strings.ToLower(fields[0]) {
	case "sub", "function":
		if len(fields) > 1 {
			return trimProcedureName(fields[1])
		}
	case "property":
		if len(fields) > 2 {
			return trimProcedureName(fields[2])
		}
	}
	return ""
}

func trimProcedureName(name string) string {
	if idx := strings.IndexAny(name, "("); idx >= 0 {
		name = name[:idx]
	}
	return strings.TrimSpace(name)
}

func (a Analyzer) sameDocumentSymbol(doc Document, sym Symbol) bool {
	if doc.URI != "" && sym.File != "" && sym.File == doc.URI {
		return true
	}
	docKeys := a.workspacePathKeys(doc.Path)
	if len(docKeys) == 0 {
		return false
	}
	return hasAnyPathKey(keySet(docKeys), a.workspacePathKeys(sym.File))
}

func keySet(keys []string) map[string]bool {
	out := make(map[string]bool, len(keys))
	for _, key := range keys {
		out[key] = true
	}
	return out
}

func (a Analyzer) inferWordType(doc Document, word string) (string, bool) {
	return a.inferWordTypeAt(doc, word, -1)
}

type inferredType struct {
	Type         string
	IsArray      bool
	Source       string
	ConsumesCall bool
}

type assignmentInferenceKey struct {
	name      string
	procedure string
	offset    int
}

// typeInferenceState is request-local. It prevents an assignment RHS from
// recursively selecting the same assignment while leaving sibling requests
// and earlier-assignment propagation independent.
type typeInferenceState struct {
	activeAssignments map[assignmentInferenceKey]struct{}
	// Additional same-form knowledge is positive-only. Diagnostic consumers
	// retain the established receiver boundary unless separately authorized.
	explicitFormPositive bool
	// With providers filter control keys without enabling explicit-owner lookup.
	positiveWith bool
	// Only the API-only facade supplies this detached, positive Me view.
	formPositiveBinding *formPositiveBinding
	// A failed control key cannot borrow an enclosing With receiver or globals.
	unresolvedControl bool
	// Keep recovered control-derived receivers from unqualified hover fallback.
	recoveredControlAlias bool
}

func (a Analyzer) inferWordTypeAt(doc Document, word string, offset int) (string, bool) {
	inferred, ok := a.inferWordTypeInfoAtContext(doc, word, offset, nil)
	return inferred.Type, ok
}

func (a Analyzer) inferWordTypeInfoAt(doc Document, word string, offset int) (inferredType, bool) {
	return a.inferWordTypeInfoAtContext(doc, word, offset, nil)
}

// Hover must not refine an Object alias from only a Controls key's quoted prefix.
// Diagnostic callers retain inferWordTypeInfoAt and its existing applicability.
func (a Analyzer) inferPositiveHoverWordTypeInfoAt(doc Document, word string, offset int) (inferredType, bool) {
	return a.inferWordTypeInfoAtContextWithState(doc, word, offset, nil, newPositiveWithState())
}

func (a Analyzer) inferWordTypeInfoAtContext(doc Document, word string, offset int, ctx *documentTypeContext) (inferredType, bool) {
	return a.inferWordTypeInfoAtContextWithState(doc, word, offset, ctx, &typeInferenceState{
		activeAssignments: make(map[assignmentInferenceKey]struct{}),
	})
}

func (a Analyzer) inferWordTypeInfoAtContextWithState(doc Document, word string, offset int, ctx *documentTypeContext, state *typeInferenceState) (inferredType, bool) {
	if strings.EqualFold(word, "Me") {
		if instance, ok := a.currentInstanceType(doc); ok {
			return inferredType{Type: instance.Type, Source: instance.Source}, true
		}
	}
	control, controlKnown := userforms.Control{}, false
	if state.explicitFormPositive || state.positiveWith {
		control, controlKnown = a.resolvePositiveFormControl(doc, word)
	} else {
		control, controlKnown = a.resolveFormControl(doc, word)
	}
	if controlKnown {
		return inferredType{Type: control.Type, Source: "UserForm control"}, true
	}
	var declared inferredType
	if offset >= 0 {
		if inferred, ok := a.visibleSymbolTypeInfoAtContext(doc, word, offset, ctx); ok {
			declared = inferred
			if !isObjectFallbackType(inferred.Type) {
				return inferred, true
			}
		} else if currentProcedureNameAt(doc, positionForDocumentByteOffset(doc, offset), ctx) != "" {
			if typ, ok := a.DB.ResolveGlobal(word); ok {
				return inferredType{Type: typ.Name, Source: "built-in global"}, true
			}
			return inferredType{}, false
		}
	}
	if declared.Type != "" && !isObjectFallbackType(declared.Type) {
		return declared, true
	}
	index := (*documentIndex)(nil)
	if ctx != nil {
		index = ctx.index
	}
	if index == nil {
		var ok bool
		index, ok = a.documentIndexFor(doc)
		if !ok || index == nil {
			if declared.Type != "" {
				return declared, true
			}
			return inferredType{}, false
		}
	}
	lookupOffset := offset
	if lookupOffset < 0 {
		lookupOffset = len(doc.AnalysisSource())
	}
	lookupPosition := positionForDocumentByteOffset(doc, lookupOffset)
	procedure := currentProcedureNameAt(doc, lookupPosition, ctx)
	assignment, ok := index.nearestAssignment(word, procedure, lookupPosition)
	for ok {
		key := assignmentInferenceKey{
			name:      indexName(assignment.name),
			procedure: indexName(assignment.procedure),
			offset:    assignment.offset,
		}
		if _, active := state.activeAssignments[key]; active {
			assignment, ok = index.nearestAssignmentBefore(word, procedure, lookupPosition, assignment.offset)
			continue
		}
		if match := newAssignmentExprRe.FindStringSubmatch(assignment.expression); len(match) == 2 {
			return inferredType{Type: match[1], Source: "inferred from Set New"}, true
		}
		if match := createObjectExprRe.FindStringSubmatch(assignment.expression); len(match) == 2 {
			if typ, ok := a.DB.ResolveProgID(match[1]); ok {
				return inferredType{Type: typ.Name, Source: "inferred from CreateObject"}, true
			}
		}
		state.activeAssignments[key] = struct{}{}
		defer delete(state.activeAssignments, key)
		expression := assignment.expression
		recoveredControl := false
		if state.positiveWith || state.explicitFormPositive {
			if complete := index.positiveAssignmentExpression(assignment, lookupOffset); complete != expression && meControlAssignment(complete) {
				if instance, ok := a.currentInstanceType(doc); ok && strings.EqualFold(instance.Type, "MSForms.UserForm") {
					expression = complete
					recoveredControl = true
					state.recoveredControlAlias = true
				}
			}
		}
		if typ, ok := a.resolveDocumentExpressionTypeAtContextWithState(doc, expression, assignment.offset, ctx, state); ok {
			if recoveredControl && isObjectFallbackType(typ) {
				state.unresolvedControl = true
			}
			return inferredType{Type: typ, Source: "inferred from Set assignment"}, true
		}
		if recoveredControl {
			state.unresolvedControl = true
		}
		break
	}
	if declared.Type != "" {
		return declared, true
	}
	if typ, ok := a.DB.ResolveGlobal(word); ok {
		return inferredType{Type: typ.Name, Source: "built-in global"}, true
	}
	return inferredType{}, false
}

func (a Analyzer) visibleSymbolTypeInfoAtContext(doc Document, word string, offset int, ctx *documentTypeContext) (inferredType, bool) {
	pos := positionForDocumentByteOffset(doc, offset)
	currentProcedure := currentProcedureNameAt(doc, pos, ctx)
	var syms []Symbol
	if ctx != nil {
		if ctx.index != nil {
			syms = ctx.index.symbolsByName[indexName(word)]
		} else {
			syms = ctx.symbols
		}
	} else {
		index, ok := a.documentIndexFor(doc)
		if !ok {
			return inferredType{}, false
		}
		syms = index.symbolsByName[indexName(word)]
	}
	var fallback inferredType
	for _, sym := range syms {
		if !strings.EqualFold(sym.Name, word) || sym.ReturnType == "" || !a.visibleDefinitionSymbol(doc, currentProcedure, sym) {
			continue
		}
		inferred := inferredType{Type: sym.ReturnType, IsArray: sym.IsArray, Source: "declaration", ConsumesCall: consumesRootCall(sym)}
		if isLocalSymbol(sym) || strings.EqualFold(sym.Kind, "function_return") {
			return inferred, true
		}
		if fallback.Type == "" {
			fallback = inferred
		}
	}
	if fallback.Type != "" {
		return fallback, true
	}
	return inferredType{}, false
}

func currentProcedureNameAt(doc Document, pos Position, ctx *documentTypeContext) string {
	if ctx != nil {
		name, _ := ctx.procedureAt(pos)
		return name
	}
	return currentProcedureNameForDocument(doc, pos)
}

func isObjectFallbackType(name string) bool {
	return strings.EqualFold(name, "Object") || strings.EqualFold(name, "Variant")
}

func (a Analyzer) inferExpressionType(source string, pos Position) (string, bool) {
	line := lineAt(source, pos.Line)
	if line == "" {
		return "", false
	}
	prefix := utf16Prefix(line, pos.Character)
	expr := expressionBefore(prefix)
	if expr == "" {
		return "", false
	}
	return a.ResolveExpressionType(expr)
}

func (a Analyzer) memberHover(doc Document, word string, wordRange Range, offset int) (*Hover, bool) {
	line := lineAt(doc.AnalysisSource(), wordRange.Start.Line)
	if line == "" {
		return nil, false
	}
	startByte := byteIndexForUTF16(line, wordRange.Start.Character)
	if startByte > len(line) {
		startByte = len(line)
	}
	beforeWord := strings.TrimRight(line[:startByte], " \t")
	if !strings.HasSuffix(beforeWord, ".") {
		return nil, false
	}
	beforeDot := strings.TrimSuffix(beforeWord, ".")
	receiverExpr := expressionBefore(beforeDot)
	if startByte < codeLimit(line) && positiveFormCodePrefix(beforeDot) {
		statements := splitRecoveryStatements(beforeDot)
		fields := strings.Fields(statements[len(statements)-1])
		if len(fields) == 2 && strings.EqualFold(fields[1], "Me") &&
			(strings.EqualFold(fields[0], "Debug.Print") || strings.EqualFold(fields[0], "Set")) {
			receiverExpr = "Me"
		}
	}
	if withRelativeDotPrefix(beforeDot) {
		receiverExpr = ""
	}
	if receiverExpr == "" {
		state := newPositiveWithState()
		receiverType, ok := a.withReceiverTypeAt(doc, wordRange.Start, offset, nil, state)
		if state.unresolvedControl {
			// This is a handled member position, not an unqualified control name.
			return nil, true
		}
		if !ok {
			return nil, false
		}
		if typ, ok := a.DB.ResolveType(receiverType); ok {
			receiverType = typ.Name
		}
		member, ok := a.DB.ResolveMember(receiverType, word)
		if !ok {
			return nil, state.recoveredControlAlias
		}
		return &Hover{Contents: memberHover(receiverType, member, a.memberKind(receiverType, word)), Range: wordRange}, true
	}
	if strings.EqualFold(receiverExpr, "Me") {
		// Only authored module declarations may bypass the unknown-control
		// guard. Do not re-enter the Designer/global fallback on a catalog miss.
		if a.positiveFormLookup != nil && !hasConditionalDirectives(doc.Source) {
			if parsed, closeParsed, err := parsedDocumentForDocument(doc); err == nil {
				complete := false
				_ = parsed.Read(func(view ast.ParsedView) error { complete = !view.HasError && !view.HasMissing; return nil })
				syms, sourceErr := a.inspectDocumentSourceSymbols(doc, parsed)
				defer closeParsed()
				if sourceErr == nil && complete {
					var matches []Symbol
					for _, sym := range syms {
						if strings.EqualFold(sym.Name, word) && sym.Parent == "" && len(sym.ConditionalBranches) == 0 && sym.Kind != "module" {
							matches = append(matches, sym)
						}
					}
					if sym, known := a.authoredMeHoverSymbol(doc, parsed, matches); known {
						return &Hover{Contents: symbolHoverWithDocumentation(firstNonEmpty(sym.Detail, sym.Kind+" "+sym.Name), symbolSource(sym), sym.Documentation), Range: wordRange}, true
					}
					if len(matches) != 0 {
						return nil, true
					}
				}
			}
		}
		if control, ok := a.controlForPositiveFormState(doc, word, &typeInferenceState{explicitFormPositive: true}, true); ok {
			return &Hover{Contents: variableHover(word, control.Type, "UserForm control"), Range: wordRange}, true
		}
		if a.positiveFormLookup != nil {
			if _, known := a.DB.ResolveMember("MSForms.UserForm", word); !known {
				return nil, true
			}
		}
	}
	recoveredReceiver := false
	receiverType, ok := a.interactiveReceiverTypeAt(doc, receiverExpr, offset)
	if !ok {
		state := newPositiveWithState()
		state.explicitFormPositive = true
		receiverType, ok = a.resolveDocumentExpressionTypeAtContextWithState(doc, receiverExpr, offset, nil, state)
		recoveredReceiver = state.recoveredControlAlias
		if state.unresolvedControl {
			return nil, true
		}
	}
	if !ok {
		return nil, false
	}
	if typ, ok := a.DB.ResolveType(receiverType); ok {
		receiverType = typ.Name
	}
	if strings.EqualFold(receiverType, "Object") && sheetsDefaultExpression(receiverExpr) {
		if _, ok := a.DB.ResolveMember("Excel.Worksheet", word); ok {
			receiverType = "Excel.Worksheet"
		}
	}
	member, ok := a.DB.ResolveMember(receiverType, word)
	if !ok {
		return nil, recoveredReceiver
	}
	return &Hover{Contents: memberHover(receiverType, member, a.memberKind(receiverType, word)), Range: wordRange}, true
}

// Authored accessor groups reuse the existing declaration/signature contracts;
// a shared spelling alone never turns duplicate or mixed declarations positive.
func (a Analyzer) authoredMeHoverSymbol(doc Document, parsed *ast.ParsedDocument, matches []Symbol) (Symbol, bool) {
	if len(matches) == 1 && matches[0].Kind != "property_get" && matches[0].Kind != "property_let" && matches[0].Kind != "property_set" {
		return matches[0], true
	}
	seen := map[string]bool{}
	var selected Symbol
	for _, sym := range matches {
		if seen[sym.Kind] {
			return Symbol{}, false
		}
		seen[sym.Kind] = true
		switch sym.Kind {
		case "property_get":
			selected = sym
		case "property_let", "property_set":
		default:
			return Symbol{}, false
		}
	}
	if selected.Name == "" {
		if len(matches) != 1 {
			return Symbol{}, false
		}
		// Keep an independently valid lone setter hoverable; accessor groups
		// continue to select their getter after the existing signature checks.
		selected = matches[0]
	}
	issues, err := (lint.Linter{Config: config.Default(), ModuleKind: doc.ModuleKind}).LintParsed(parsed)
	if err != nil {
		return Symbol{}, false
	}
	for _, issue := range issues {
		if issue.Code != "VB046" && issue.Code != "VB048" && issue.Code != "VB049" {
			continue
		}
		if issue.Line <= 0 || issue.Column <= 0 {
			return Symbol{}, false
		}
		rng := issueRange(doc.Source, issue.Line, issue.Column)
		for _, accessor := range matches {
			if rangeContains(accessor.Range, rng) {
				return Symbol{}, false
			}
		}
	}
	return selected, true
}

// interactiveReceiverTypeAt resolves the simple receiver form used by hover
// without building the full document index. Other expression forms continue
// through resolveDocumentExpressionTypeAt, whose callers include batch
// diagnostics and therefore must retain their conservative type inference.
func (a Analyzer) interactiveReceiverTypeAt(doc Document, expr string, offset int) (string, bool) {
	expr = strings.TrimSpace(expr)
	if !isIdentifier(expr) {
		return "", false
	}
	inferred, ok := a.interactiveTypeInfo(doc, expr, offset)
	if !ok || isObjectFallbackType(inferred.Type) {
		return "", false
	}
	return inferred.Type, true
}

func (a Analyzer) interactiveTypeInfo(doc Document, word string, offset int) (inferredType, bool) {
	if analysisSnapshotForDocument(doc) == nil || strings.TrimSpace(word) == "" {
		return inferredType{}, false
	}
	pos := positionForDocumentByteOffset(doc, offset)
	requestPosition := pos
	query := WorkspaceSymbolQuery{
		Text:            word,
		Mode:            WorkspaceSymbolQueryExact,
		Interactive:     true,
		DocumentPath:    doc.Path,
		Procedure:       currentProcedureNameForDocument(doc, pos),
		RequestPosition: &requestPosition,
	}
	syms, handled := a.LightweightDocumentSymbols(doc, query)
	if !handled {
		return inferredType{}, false
	}
	var fallback inferredType
	for _, sym := range syms {
		if !strings.EqualFold(sym.Name, word) || strings.TrimSpace(sym.ReturnType) == "" {
			continue
		}
		inferred := inferredType{Type: sym.ReturnType, IsArray: sym.IsArray, Source: "declaration"}
		if isLocalSymbol(sym) || strings.EqualFold(sym.Kind, "function_return") {
			return inferred, true
		}
		if fallback.Type == "" {
			fallback = inferred
		}
	}
	if fallback.Type == "" {
		return inferredType{}, false
	}
	return fallback, true
}

func (a Analyzer) memberKind(receiverType, memberName string) string {
	typ, ok := a.DB.ResolveType(receiverType)
	if !ok {
		return ""
	}
	for _, member := range typ.Properties {
		if strings.EqualFold(member.Name, memberName) {
			return "property"
		}
	}
	for _, member := range typ.Methods {
		if strings.EqualFold(member.Name, memberName) {
			return "method"
		}
	}
	for _, member := range typ.Events {
		if strings.EqualFold(member.Name, memberName) {
			return "event"
		}
	}
	if typ.DefaultMember != "" && strings.EqualFold(typ.DefaultMember, memberName) {
		return "default_member"
	}
	return ""
}

func (a Analyzer) ResolveExpressionType(expr string) (string, bool) {
	return a.resolveExpressionType(Document{}, expr, false)
}

// ResolveDocumentExpressionTypeAt resolves an expression using the local
// declarations and module context available at a source position. It is a
// protocol-neutral positive query, including bounded same-form knowledge.
// Diagnostic consumers use ResolveDocumentExpressionTypeForDiagnosticsAt.
func (a Analyzer) ResolveDocumentExpressionTypeAt(doc Document, expr string, line int) (string, bool) {
	a = a.withNormalFormPositives(doc)
	if a.DB == nil {
		return "", false
	}
	if line < 0 {
		line = 0
	}
	offset := byteOffsetForDocumentPosition(doc, Position{Line: line, Character: 0})
	return a.resolvePositiveDocumentExpressionTypeAtContext(doc, expr, offset, nil)
}

// ResolveDocumentExpressionTypeForDiagnosticsAt preserves the established
// diagnostic applicability of type knowledge. A positive-only form enrichment
// cannot authorize a new negative result through this adapter.
func (a Analyzer) ResolveDocumentExpressionTypeForDiagnosticsAt(doc Document, expr string, line int) (string, bool) {
	if a.DB == nil {
		return "", false
	}
	offset := byteOffsetForDocumentPosition(doc, Position{Line: max(0, line), Character: 0})
	return a.resolveDocumentExpressionTypeAt(doc, expr, offset)
}

// DocumentExpressionTypeResolver owns the immutable document indexes used by
// repeated type queries. Analyzer rules use ResolveDiagnosticAt on one resolver
// per revision rather than borrowing additional positive-only type knowledge.
type DocumentExpressionTypeResolver struct {
	analyzer    Analyzer
	document    Document
	typeContext *documentTypeContext
}

// NewDocumentExpressionTypeResolver prepares a revision-scoped resolver for
// repeated expression type queries against one document.
func (a Analyzer) NewDocumentExpressionTypeResolver(doc Document) (*DocumentExpressionTypeResolver, bool) {
	if a.DB == nil {
		return nil, false
	}
	a = a.withNormalFormPositives(doc)
	index, ok := a.documentIndexFor(doc)
	if !ok || index == nil {
		return nil, false
	}
	a.formControlLookup = make(map[string]userforms.Control)
	for _, control := range a.formControls(doc) {
		a.formControlLookup[strings.ToLower(control.Name)] = control
	}
	a.explicitFormPositiveName = ""
	if form, trusted := explicitOwnedForm(doc); trusted {
		a.explicitFormPositiveName = form.Name
	}
	a.formControlsKnown = true
	return &DocumentExpressionTypeResolver{
		analyzer:    a,
		document:    doc,
		typeContext: newDocumentTypeContext(doc, documentLines(doc), nil, index),
	}, true
}

// ResolveAt resolves a positive expression using the prepared document revision.
// Diagnostic consumers use ResolveDiagnosticAt on the same immutable indexes.
func (r *DocumentExpressionTypeResolver) ResolveAt(expr string, line int) (string, bool) {
	if r == nil {
		return "", false
	}
	if line < 0 {
		line = 0
	}
	offset := byteOffsetForDocumentPosition(r.document, Position{Line: line, Character: 0})
	return r.analyzer.resolvePositiveDocumentExpressionTypeAtContext(r.document, expr, offset, r.typeContext)
}

// ResolveDiagnosticAt reuses the same immutable indexes while withholding
// type facts whose additional diagnostic applicability has not been accepted.
func (r *DocumentExpressionTypeResolver) ResolveDiagnosticAt(expr string, line int) (string, bool) {
	if r == nil {
		return "", false
	}
	offset := byteOffsetForDocumentPosition(r.document, Position{Line: max(0, line), Character: 0})
	return r.analyzer.resolveDocumentExpressionTypeAtContext(r.document, expr, offset, r.typeContext)
}

func (a Analyzer) resolvePositiveDocumentExpressionTypeAtContext(doc Document, expr string, offset int, ctx *documentTypeContext) (string, bool) {
	return a.resolveDocumentExpressionTypeAtContextWithState(doc, expr, offset, ctx, &typeInferenceState{
		activeAssignments:    make(map[assignmentInferenceKey]struct{}),
		explicitFormPositive: true,
	})
}

func (a Analyzer) resolveDocumentExpressionTypeAt(doc Document, expr string, offset int) (string, bool) {
	return a.resolveDocumentExpressionTypeAtContext(doc, expr, offset, nil)
}

func (a Analyzer) resolveDocumentExpressionTypeAtContext(doc Document, expr string, offset int, ctx *documentTypeContext) (string, bool) {
	return a.resolveDocumentExpressionTypeAtContextWithState(doc, expr, offset, ctx, &typeInferenceState{
		activeAssignments: make(map[assignmentInferenceKey]struct{}),
	})
}

func (a Analyzer) resolveDocumentExpressionTypeAtContextWithState(doc Document, expr string, offset int, ctx *documentTypeContext, state *typeInferenceState) (string, bool) {
	return a.resolveExpressionTypeAtContextWithState(doc, expr, true, offset, ctx, state)
}

func (a Analyzer) resolveExpressionType(doc Document, expr string, useDocument bool) (string, bool) {
	return a.resolveExpressionTypeAtContext(doc, expr, useDocument, -1, nil)
}

func (a Analyzer) resolveExpressionTypeAtContext(doc Document, expr string, useDocument bool, offset int, ctx *documentTypeContext) (string, bool) {
	return a.resolveExpressionTypeAtContextWithState(doc, expr, useDocument, offset, ctx, &typeInferenceState{
		activeAssignments: make(map[assignmentInferenceKey]struct{}),
	})
}

func (a Analyzer) resolveExpressionTypeAtContextWithState(doc Document, expr string, useDocument bool, offset int, ctx *documentTypeContext, state *typeInferenceState) (string, bool) {
	parts := splitMemberExpression(expr)
	if len(parts) == 0 {
		return "", false
	}
	base := strings.TrimSpace(parts[0])
	if idx := strings.Index(base, "("); idx >= 0 {
		base = strings.TrimSpace(base[:idx])
	}
	var current string
	formMode := false
	providedMe := (state.formPositiveBinding != nil || state.explicitFormPositive && a.positiveFormLookup != nil) && strings.EqualFold(strings.TrimSpace(parts[0]), "Me")
	explicitFormControls := false
	baseUsesDefaultIndex := false
	if useDocument && strings.EqualFold(base, "Me") {
		instance, ok := a.currentInstanceType(doc)
		if !ok {
			return "", false
		}
		current = instance.Type
		formMode = strings.EqualFold(current, "MSForms.UserForm")
	} else if useDocument && state.explicitFormPositive && !strings.Contains(parts[0], "(") && a.explicitOwnedFormReceiver(doc, base, offset, ctx) {
		current = "MSForms.UserForm"
		formMode = true
		explicitFormControls = true
	} else if useDocument {
		if inferred, ok := a.inferWordTypeInfoAtContextWithState(doc, base, offset, ctx, state); ok {
			current = inferred.Type
			decl, visible := a.visibleSymbolTypeInfoAtContext(doc, base, offset, ctx)
			baseUsesDefaultIndex = visible && !decl.IsArray && !decl.ConsumesCall
			if !visible {
				if typ, resolved := a.DB.ResolveType(current); resolved {
					baseUsesDefaultIndex = typ.Collection || strings.EqualFold(typ.Kind, "collection")
				}
			}
		} else if typ, ok := a.DB.ResolveGlobal(base); ok {
			current = typ.Name
			baseUsesDefaultIndex = typ.Collection || strings.EqualFold(typ.Kind, "collection")
		} else if typ, ok := a.DB.ResolveType(base); ok {
			current = typ.Name
		} else {
			return "", false
		}
	} else if typ, ok := a.DB.ResolveGlobal(base); ok {
		current = typ.Name
		baseUsesDefaultIndex = typ.Collection || strings.EqualFold(typ.Kind, "collection")
	} else if typ, ok := a.DB.ResolveType(base); ok {
		current = typ.Name
	} else {
		return "", false
	}
	if strings.Contains(parts[0], "(") {
		if typ, ok := a.receiverAfterCalls(current, parts[0], baseUsesDefaultIndex); ok {
			current = typ
		} else {
			return "", false
		}
		if baseUsesDefaultIndex && strings.EqualFold(current, "Object") && sheetsDefaultExpression(parts[0]) {
			current = "Excel.Worksheet"
		}
	}
	pendingSheetsDefault := strings.EqualFold(current, "Object") && sheetsDefaultExpression(parts[0])
	for memberIndex, raw := range parts[1:] {
		member := strings.TrimSpace(raw)
		called := strings.Contains(member, "(")
		args := ""
		if idx := strings.Index(member, "("); idx >= 0 {
			args = member[idx:]
			member = strings.TrimSpace(member[:idx])
		}
		if member == "" {
			continue
		}
		if formMode {
			if memberIndex == 0 && providedMe && state.explicitFormPositive && !called && a.moduleAuthoredFormMember(doc, member) {
				return "", false
			}
			control, controlKnown := userforms.Control{}, false
			if !providedMe || !called {
				control, controlKnown = a.controlForPositiveFormState(doc, member, state, providedMe)
			}
			if controlKnown {
				current = control.Type
				formMode = false
				continue
			}
			if strings.EqualFold(member, "Controls") {
				controlName := ""
				strictKey := called && (explicitFormControls || state.explicitFormPositive || state.positiveWith)
				if strictKey {
					controlName = singleFormControlStringArgument(args)
				} else {
					controlName = firstStringArgument(args)
				}
				if controlName != "" {
					if control, ok := a.controlForPositiveFormState(doc, controlName, state, providedMe); ok {
						current = control.Type
						formMode = false
						continue
					}
				}
				if strictKey {
					state.unresolvedControl = true
					return "", false
				}
			}
		}
		if pendingSheetsDefault {
			if _, ok := a.DB.ResolveMember("Excel.Worksheet", member); ok {
				current = "Excel.Worksheet"
			}
		}
		receiverType := current
		if info, ok := a.DB.ResolveMember(receiverType, member); ok && info.ReturnType != "" {
			current = info.ReturnType
			if providedMe {
				// The supplied view belongs only to the initial Me instance. A
				// returned property cannot borrow its controls on a later hop.
				formMode = false
			}
		} else {
			return "", false
		}
		if called {
			returnedDefault := a.memberCallUsesReturnedDefault(receiverType, member)
			if typ, ok := a.receiverAfterCalls(current, raw, returnedDefault); ok {
				current = typ
			} else {
				return "", false
			}
			if returnedDefault && strings.EqualFold(current, "Object") && strings.EqualFold(member, "Sheets") {
				current = "Excel.Worksheet"
			}
		}
		pendingSheetsDefault = called && strings.EqualFold(current, "Object") && strings.EqualFold(member, "Sheets")
	}
	return current, true
}

// memberCallUsesReturnedDefault distinguishes a parameterized property or
// method call from VBA's shorthand indexing of the returned collection. Only
// a zero-argument property can leave the source parentheses for the returned
// object's default member to consume.
func (a Analyzer) memberCallUsesReturnedDefault(receiverType, member string) bool {
	typ, ok := a.DB.ResolveType(receiverType)
	if !ok {
		return false
	}
	for _, property := range typ.Properties {
		if strings.EqualFold(property.Name, member) {
			return len(property.Parameters) == 0
		}
	}
	return false
}

func sheetsDefaultExpression(expr string) bool {
	parts := splitMemberExpression(expr)
	if len(parts) == 0 {
		return false
	}
	last := strings.TrimSpace(parts[len(parts)-1])
	if !strings.Contains(last, "(") {
		return false
	}
	if idx := strings.Index(last, "("); idx >= 0 {
		last = strings.TrimSpace(last[:idx])
	}
	return strings.EqualFold(last, "Sheets")
}

func (a Analyzer) withBlockTypeAt(doc Document, pos Position, offset int) (string, bool) {
	return a.withBlockTypeAtContext(doc, pos, offset, nil)
}

func (a Analyzer) withBlockTypeAtContext(doc Document, pos Position, offset int, ctx *documentTypeContext) (string, bool) {
	return a.withReceiverTypeAt(doc, pos, offset, ctx, nil)
}

func (a Analyzer) positiveWithBlockTypeAt(doc Document, pos Position, offset int) (string, bool) {
	return a.withReceiverTypeAt(doc, pos, offset, nil, newPositiveWithState())
}

func newPositiveWithState() *typeInferenceState {
	return &typeInferenceState{
		activeAssignments: make(map[assignmentInferenceKey]struct{}),
		positiveWith:      true,
	}
}

func (a Analyzer) withReceiverTypeAt(doc Document, pos Position, offset int, ctx *documentTypeContext, state *typeInferenceState) (string, bool) {
	index := (*documentIndex)(nil)
	if ctx != nil {
		index = ctx.index
	}
	if index == nil {
		var ok bool
		index, ok = a.documentIndexFor(doc)
		if !ok || index == nil {
			return "", false
		}
	}
	block, ok := index.withBlockAt(pos)
	if !ok {
		return "", false
	}
	chain := make([]int, 0, 4)
	for block >= 0 {
		chain = append(chain, block)
		block = index.withBlocks[block].parent
	}
	var stack []string
	for i := len(chain) - 1; i >= 0; i-- {
		candidate := index.withBlocks[chain[i]]
		typ, found := a.resolveWithExpressionTypeAtContext(doc, candidate.receiver, stack, offset, ctx, state)
		if !found {
			stack = append(stack, "")
			continue
		}
		if state != nil && !isObjectFallbackType(typ) {
			// A declared Object fallback from a rejected alias is not a known
			// independent receiver; retain the rejection for positive providers.
			state.unresolvedControl = false
		}
		stack = append(stack, typ)
	}
	// An unresolved control must not borrow a surrounding With receiver.
	if state != nil && state.unresolvedControl {
		return "", false
	}
	for i := len(stack) - 1; i >= 0; i-- {
		if stack[i] != "" {
			return stack[i], true
		}
	}
	return "", false
}

func (a Analyzer) resolveWithExpressionTypeAtContext(doc Document, expr string, stack []string, offset int, ctx *documentTypeContext, state *typeInferenceState) (string, bool) {
	expr = strings.TrimSpace(expr)
	if strings.HasPrefix(expr, ".") {
		if len(stack) == 0 || stack[len(stack)-1] == "" {
			return "", false
		}
		return a.resolveMemberChainFromType(stack[len(stack)-1], expr)
	}
	if state != nil {
		return a.resolveDocumentExpressionTypeAtContextWithState(doc, expr, offset, ctx, state)
	}
	return a.resolveDocumentExpressionTypeAtContext(doc, expr, offset, ctx)
}

func (a Analyzer) resolveMemberChainFromType(baseType, expr string) (string, bool) {
	current := baseType
	for _, raw := range splitMemberExpression(strings.TrimPrefix(strings.TrimSpace(expr), ".")) {
		member := strings.TrimSpace(raw)
		called := strings.Contains(member, "(")
		if idx := strings.Index(member, "("); idx >= 0 {
			member = strings.TrimSpace(member[:idx])
		}
		if member == "" {
			continue
		}
		receiverType := current
		info, ok := a.DB.ResolveMember(receiverType, member)
		if !ok || info.ReturnType == "" {
			return "", false
		}
		current = info.ReturnType
		if called {
			if typ, ok := a.receiverAfterCalls(current, raw, a.memberCallUsesReturnedDefault(receiverType, member)); ok {
				current = typ
			} else {
				return "", false
			}
		}
	}
	return current, true
}

func stripLineComment(line string) string {
	inString := false
	for i := 0; i < len(line); i++ {
		switch line[i] {
		case '"':
			if inString && i+1 < len(line) && line[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '\'':
			if !inString {
				return line[:i]
			}
		}
	}
	return line
}

func consumesRootCall(sym Symbol) bool {
	switch strings.ToLower(sym.Kind) {
	case "function", "declare_function":
		return true
	case "property", "property_get":
		return len(sym.Parameters) > 0
	}
	return false
}

// A call or an array subscript consumes just the first argument group.
// Each further group needs evidence on the previous result.
func (a Analyzer) receiverAfterCalls(name, raw string, firstIndexes bool) (string, bool) {
	open := strings.IndexByte(raw, '(')
	if open < 0 {
		return name, true
	}
	close := matchingParen(raw, open)
	if close < 0 {
		return "", false
	}
	if firstIndexes {
		var ok bool
		name, ok = a.receiverAfterIndex(name, raw[:close+1])
		if !ok {
			return "", false
		}
	}
	for tail := strings.TrimSpace(raw[close+1:]); tail != ""; tail = strings.TrimSpace(tail[close+1:]) {
		if tail[0] != '(' {
			return "", false
		}
		close = matchingParen(tail, 0)
		if close < 0 {
			return "", false
		}
		if isObjectFallbackType(name) {
			// Preserve late binding without attributing a known default member.
			continue
		}
		// Do not promote an invalid default call to a known result.
		if typ, found := a.DB.ResolveType(name); found && typ.DefaultMember != "" && (!strings.EqualFold(typ.Kind, "collection") || typ.ElementType == "") {
			if member, known := a.DB.ResolveMember(typ.Name, typ.DefaultMember); known && !defaultMemberAcceptsArguments(member, len(parseArguments(tail[1:close]))) {
				return "", false
			}
		}
		result, ok := a.indexedMemberResultType(name)
		if !ok {
			return "", false
		}
		name = result
	}
	return name, true
}

// Preserve legacy non-collection fallbacks. An empty argument list does
// not establish an index into a zero-argument property's result.
func (a Analyzer) receiverAfterIndex(name, raw string) (string, bool) {
	if result, ok := a.indexedMemberResultType(name); ok {
		return result, true
	}
	if _, args, found := strings.Cut(raw, "("); found && strings.TrimSpace(strings.TrimSuffix(strings.TrimSpace(args), ")")) != "" {
		if t, ok := a.DB.ResolveType(name); ok && (t.Collection || strings.EqualFold(t.Kind, "collection")) {
			return "", false
		}
	}
	return name, true
}

func (a Analyzer) indexedMemberResultType(name string) (string, bool) {
	typ, ok := a.DB.ResolveType(name)
	if !ok {
		return "", false
	}
	if strings.EqualFold(typ.Kind, "collection") && typ.ElementType != "" {
		return typ.ElementType, true
	}
	if typ.DefaultMember == "" {
		return "", false
	}
	if member, ok := a.DB.ResolveMember(typ.Name, typ.DefaultMember); ok && member.ReturnType != "" {
		return member.ReturnType, true
	}
	return typ.DefaultMemberType, typ.DefaultMemberType != ""
}

func (a Analyzer) formControlSymbols(doc Document) []Symbol {
	controls := a.formControls(doc)
	_, typedOwner := explicitOwnedForm(doc)
	out := make([]Symbol, 0, len(controls))
	for _, control := range controls {
		returnType := ""
		if typedOwner && a.DB != nil {
			if typ, ok := a.DB.ResolveType(control.Type); ok {
				returnType = typ.Name
			}
		}
		out = append(out, Symbol{
			Name:       control.Name,
			Kind:       "field",
			Detail:     control.Name + " As " + control.Type,
			ReturnType: returnType,
			File:       firstNonEmpty(doc.URI, doc.Path),
			Module:     a.formName(doc),
			Range: Range{
				Start: Position{Line: max(0, control.StartLine-1), Character: max(0, control.StartColumn-1)},
				End:   Position{Line: max(0, control.EndLine-1), Character: max(0, control.EndColumn-1)},
			},
			Selection: Range{
				Start: Position{Line: max(0, control.StartLine-1), Character: max(0, control.StartColumn-1)},
				End:   Position{Line: max(0, control.StartLine-1), Character: max(0, control.StartColumn-1+utf16Len(control.Name))},
			},
		})
	}
	return out
}

// Authored module matches block Designer borrowing in positive initial-Me
// chains. This does not establish a new typed module-member resolver.
func (a Analyzer) moduleAuthoredFormMember(doc Document, name string) bool {
	if hasConditionalDirectives(doc.Source) {
		return true
	}
	parsed, closeParsed, err := parsedDocumentForDocument(doc)
	if err != nil {
		return true
	}
	defer closeParsed()
	complete := false
	_ = parsed.Read(func(view ast.ParsedView) error { complete = !view.HasError && !view.HasMissing; return nil })
	syms, err := a.inspectDocumentSourceSymbols(doc, parsed)
	if err != nil || !complete {
		return true
	}
	for _, sym := range syms {
		if sym.Parent == "" && sym.Kind != "module" && strings.EqualFold(sym.Name, name) {
			return true
		}
	}
	return false
}

func (a Analyzer) formControls(doc Document) []userforms.Control {
	form := userforms.Parse(a.formSource(doc))
	return form.Controls
}

func (a Analyzer) resolveFormControl(doc Document, name string) (userforms.Control, bool) {
	if a.formControlsKnown {
		control, ok := a.formControlLookup[strings.ToLower(name)]
		return control, ok
	}
	for _, control := range a.formControls(doc) {
		if strings.EqualFold(control.Name, name) {
			return control, true
		}
	}
	return userforms.Control{}, false
}

func (a Analyzer) isFormDocument(doc Document) bool {
	return strings.EqualFold(doc.ModuleKind, "form") || strings.EqualFold(filepath.Ext(doc.Path), ".frm") || a.formSource(doc) != ""
}

type currentInstanceInfo struct {
	Type       string
	Source     string
	Confidence string
}

func (a Analyzer) currentInstanceType(doc Document) (currentInstanceInfo, bool) {
	if a.isFormDocument(doc) {
		return currentInstanceInfo{Type: "MSForms.UserForm", Source: "UserForm instance", Confidence: "high"}, true
	}
	name := moduleNameForCurrentInstance(doc)
	if a.isWorkbookDocument(doc) {
		if strings.EqualFold(name, "ThisWorkbook") {
			return currentInstanceInfo{Type: "Excel.Workbook", Source: "workbook document instance", Confidence: "high"}, true
		}
		if looksLikeWorksheetModuleName(name) {
			return currentInstanceInfo{Type: "Excel.Worksheet", Source: "worksheet document instance", Confidence: "high"}, true
		}
		if looksLikeChartModuleName(name) {
			return currentInstanceInfo{Type: "Excel.Chart", Source: "chart document instance", Confidence: "high"}, true
		}
		return currentInstanceInfo{Type: "Object", Source: "document instance", Confidence: "low"}, true
	}
	if strings.EqualFold(name, "ThisWorkbook") {
		return currentInstanceInfo{Type: "Excel.Workbook", Source: "inferred workbook document instance", Confidence: "medium"}, true
	}
	if looksLikeWorksheetModuleName(name) {
		return currentInstanceInfo{Type: "Excel.Worksheet", Source: "inferred worksheet document instance", Confidence: "medium"}, true
	}
	if looksLikeChartModuleName(name) {
		return currentInstanceInfo{Type: "Excel.Chart", Source: "inferred chart document instance", Confidence: "medium"}, true
	}
	if strings.EqualFold(doc.ModuleKind, "class") || strings.EqualFold(filepath.Ext(doc.Path), ".cls") {
		return currentInstanceInfo{Type: "Object", Source: "class instance", Confidence: "low"}, true
	}
	return currentInstanceInfo{Type: "Object", Source: "current instance", Confidence: "low"}, true
}

func currentInstanceLowConfidence(instance currentInstanceInfo) bool {
	return strings.EqualFold(instance.Confidence, "low") || lowConfidenceDiagnosticType(instance.Type)
}

func (a Analyzer) isWorkbookDocument(doc Document) bool {
	if strings.EqualFold(doc.ModuleKind, "document") {
		return true
	}
	if strings.TrimSpace(a.RootDir) == "" || strings.TrimSpace(a.Config.Src.Workbook) == "" || strings.TrimSpace(doc.Path) == "" {
		return false
	}
	root := filepath.Join(a.RootDir, filepath.FromSlash(a.Config.Src.Workbook))
	return pathInsideRoot(doc.Path, root)
}

func pathInsideRoot(path, root string) bool {
	cleanPath, err := filepath.Abs(filepath.Clean(path))
	if err != nil {
		cleanPath = filepath.Clean(path)
	}
	cleanRoot, err := filepath.Abs(filepath.Clean(root))
	if err != nil {
		cleanRoot = filepath.Clean(root)
	}
	if runtime.GOOS == "windows" {
		cleanPath = strings.ToLower(cleanPath)
		cleanRoot = strings.ToLower(cleanRoot)
	}
	if cleanPath == cleanRoot {
		return true
	}
	rel, err := filepath.Rel(cleanRoot, cleanPath)
	if err != nil {
		return false
	}
	return rel != "." && rel != ".." && !strings.HasPrefix(rel, ".."+string(filepath.Separator))
}

func moduleNameForCurrentInstance(doc Document) string {
	for line := range strings.SplitSeq(doc.AnalysisSource(), "\n") {
		match := attrNameRe.FindStringSubmatch(line)
		if match != nil && strings.TrimSpace(match[1]) != "" {
			return strings.TrimSpace(match[1])
		}
	}
	return moduleNameForDocument(doc)
}

var attrNameRe = regexp.MustCompile(`(?i)^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"`)
var worksheetModuleNameRe = regexp.MustCompile(`(?i)^sheet\d+$`)
var chartModuleNameRe = regexp.MustCompile(`(?i)^chart\d+$`)

func looksLikeWorksheetModuleName(name string) bool {
	return worksheetModuleNameRe.MatchString(strings.TrimSpace(name))
}

func looksLikeChartModuleName(name string) bool {
	return chartModuleNameRe.MatchString(strings.TrimSpace(name))
}

func (a Analyzer) formName(doc Document) string {
	form := userforms.Parse(a.formSource(doc))
	if form.Name != "" {
		return form.Name
	}
	return strings.TrimSuffix(filepath.Base(doc.Path), filepath.Ext(doc.Path))
}

func (a Analyzer) formSource(doc Document) string {
	if strings.EqualFold(filepath.Ext(doc.Path), ".frm") {
		return doc.Source
	}
	if a.SourceOnly {
		return ""
	}
	for _, path := range a.candidateFormPaths(doc) {
		body, err := os.ReadFile(path)
		if err == nil {
			return string(body)
		}
	}
	return ""
}

func (a Analyzer) candidateFormPaths(doc Document) []string {
	if a.SourceOnly {
		return nil
	}
	name := strings.TrimSuffix(filepath.Base(doc.Path), filepath.Ext(doc.Path))
	var paths []string
	if a.RootDir != "" && a.Config.Src.Forms != "" {
		formsRoot := filepath.FromSlash(a.Config.Src.Forms)
		if !filepath.IsAbs(formsRoot) {
			formsRoot = filepath.Join(a.RootDir, formsRoot)
		}
		paths = append(paths, filepath.Join(formsRoot, name+".frm"))
		if parent := filepath.Base(filepath.Dir(doc.Path)); strings.EqualFold(parent, "code") {
			paths = append(paths, filepath.Join(filepath.Dir(filepath.Dir(doc.Path)), name+".frm"))
		}
	}
	return paths
}

func (a Analyzer) workspaceDocuments(open []Document) ([]Document, error) {
	out := make([]Document, 0, len(open))
	seen := map[string]bool{}
	for _, doc := range open {
		doc = a.configureConditionalDocument(doc)
		key := pathKey(doc.Path)
		if key == "" {
			key = doc.URI
		}
		seen[key] = true
		out = append(out, doc)
	}
	if a.SourceOnly {
		return out, nil
	}
	dirs := []struct {
		path string
		kind string
	}{
		{a.Config.Src.Modules, "standard"},
		{a.Config.Src.Classes, "class"},
		{a.Config.Src.Forms, "form"},
		{a.Config.Src.Workbook, "document"},
	}
	for _, dir := range dirs {
		if strings.TrimSpace(dir.path) == "" {
			continue
		}
		root := filepath.Join(a.RootDir, filepath.FromSlash(dir.path))
		if dir.kind == "form" && filepath.IsAbs(filepath.FromSlash(dir.path)) {
			root = filepath.FromSlash(dir.path)
		}
		err := filepath.WalkDir(root, func(path string, d os.DirEntry, walkErr error) error {
			if walkErr != nil {
				if os.IsNotExist(walkErr) {
					return nil
				}
				return walkErr
			}
			if d.IsDir() {
				return nil
			}
			ext := strings.ToLower(filepath.Ext(path))
			if ext != ".bas" && ext != ".cls" && ext != ".frm" {
				return nil
			}
			key := pathKey(path)
			if seen[key] {
				return nil
			}
			body, err := os.ReadFile(path)
			if err != nil {
				return err
			}
			seen[key] = true
			doc := Document{Path: path, Source: string(body), ModuleKind: dir.kind}
			out = append(out, a.configureConditionalDocument(doc))
			return nil
		})
		if err != nil && !os.IsNotExist(err) {
			return nil, err
		}
	}
	return out, nil
}

func identifierRanges(source, name string) []Range {
	if strings.TrimSpace(name) == "" {
		return nil
	}
	var out []Range
	for lineNo, line := range normalizedLines(source) {
		limit := codeLimit(line)
		for start := 0; start < limit; {
			r, size := firstRune(line[start:limit])
			if !isIdentStartRune(r) {
				start += max(1, size)
				continue
			}
			end := start + size
			for end < limit {
				r, size = firstRune(line[end:limit])
				if !isIdentRune(r) {
					break
				}
				end += size
			}
			if strings.EqualFold(line[start:end], name) {
				out = append(out, Range{
					Start: Position{Line: lineNo, Character: utf16Len(line[:start])},
					End:   Position{Line: lineNo, Character: utf16Len(line[:end])},
				})
			}
			start = end
		}
	}
	return out
}

func codeLimit(line string) int {
	inString := false
	for i := 0; i < len(line); i++ {
		switch line[i] {
		case '"':
			if inString && i+1 < len(line) && line[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '\'':
			if !inString {
				return i
			}
		}
	}
	return len(line)
}

func (a Analyzer) memberCompletions(receiverType, prefix string) []Completion {
	typ, ok := a.DB.ResolveType(receiverType)
	if !ok {
		return nil
	}
	// Match TypeInfo.Members' property/method/event duplicate precedence on
	// this resolved record, including aliases, without inferring kind from a
	// return type (functions can return values too).
	kinds := map[string]string{}
	for _, category := range []struct {
		kind    string
		members []vbadb.MemberInfo
	}{{"property", typ.Properties}, {"method", typ.Methods}, {"event", typ.Events}} {
		for _, member := range category.members {
			key := strings.ToLower(strings.TrimSpace(member.Name))
			if _, exists := kinds[key]; !exists {
				kinds[key] = category.kind
			}
		}
	}
	var out []Completion
	for _, member := range typ.Members() {
		if !completionMatches(member.Name, prefix) {
			continue
		}
		kind := kinds[strings.ToLower(strings.TrimSpace(member.Name))]
		if kind == "" {
			// A synthesized default has no declared category. Preserve its
			// historical classification rather than inventing one.
			kind = "method"
			if member.ReadOnly || member.WriteOnly || member.ReturnType != "" {
				kind = "property"
			}
		}
		out = append(out, Completion{
			Label:         member.Name,
			Kind:          kind,
			Detail:        a.signatureFromMember(receiverType, member, kind).Label,
			Documentation: member.Summary,
		})
	}
	return uniqueCompletions(out)
}

func (a Analyzer) resolveMemberCompletionReceiverType(doc Document, pos Position, receiverExpr string) (string, bool) {
	offset := byteOffsetForDocumentPosition(doc, pos)
	if strings.HasPrefix(strings.TrimSpace(receiverExpr), ".") {
		receiverType, ok := a.positiveWithBlockTypeAt(doc, pos, offset)
		if !ok {
			return "", false
		}
		return a.resolveRelativeMemberExpressionType(receiverType, receiverExpr)
	}
	if receiverType, ok := a.lightweightProcedureExpressionType(doc, pos, receiverExpr); ok {
		return receiverType, true
	}
	// A document without a snapshot would rebuild its index for each lookup.
	if doc.Snapshot == nil && strings.Contains(receiverExpr, "(") {
		if index, ok := a.documentIndexFor(doc); ok {
			ctx := newDocumentTypeContext(doc, documentLines(doc), nil, index)
			return a.resolvePositiveDocumentExpressionTypeAtContext(doc, receiverExpr, offset, ctx)
		}
	}
	return a.resolvePositiveDocumentExpressionTypeAtContext(doc, receiverExpr, offset, nil)
}

// lightweightProcedureExpressionType keeps the first interactive request from
// forcing full-document symbol extraction. It parses only the current
// procedure and resolves any remaining member chain through the type database.
func (a Analyzer) lightweightProcedureExpressionType(doc Document, pos Position, expr string) (string, bool) {
	procedureRange, ok := currentProcedureRangeForDocument(doc, pos)
	if !ok {
		return "", false
	}
	start := byteOffsetForDocumentPosition(doc, procedureRange.Start)
	end := byteOffsetForDocumentPosition(doc, procedureRange.End)
	source := doc.AnalysisSource()
	if end < len(source) {
		_, end = rawLineBounds(source, end)
	}
	if start < 0 || end <= start || end > len(source) {
		return "", false
	}
	parts := splitMemberExpression(expr)
	if len(parts) == 0 {
		return "", false
	}
	base := strings.TrimSpace(parts[0])
	if index := strings.Index(base, "("); index >= 0 {
		// The fragment cannot distinguish all callable and indexed roots.
		return "", false
	}
	fragment := doc
	fragment.Source = source[start:end]
	fragment.Snapshot = nil
	fragment.ProjectConditionals = false
	fragment.ConditionalConstants = nil
	parsed, closeParsed, err := parsedDocumentForDocument(fragment)
	if err != nil {
		return "", false
	}
	defer closeParsed()
	symbols, err := a.documentSymbolsParsed(fragment, parsed)
	if err != nil {
		return "", false
	}
	current := ""
	for _, symbol := range symbols {
		if strings.EqualFold(symbol.Name, base) && symbol.ReturnType != "" && (isLocalSymbol(symbol) || strings.EqualFold(symbol.Kind, "parameter")) {
			current = symbol.ReturnType
			break
		}
	}
	if current == "" {
		return "", false
	}
	if isObjectFallbackType(current) {
		return "", false
	}
	if len(parts) == 1 {
		return current, true
	}
	return a.resolveRelativeMemberExpressionType(current, "."+strings.Join(parts[1:], "."))
}

func (a Analyzer) resolveRelativeMemberExpressionType(receiverType, expr string) (string, bool) {
	current := receiverType
	if typ, ok := a.DB.ResolveType(current); ok {
		current = typ.Name
	}
	for _, raw := range splitMemberExpression(strings.TrimPrefix(strings.TrimSpace(expr), ".")) {
		member := strings.TrimSpace(raw)
		if member == "" {
			continue
		}
		called := strings.Contains(member, "(")
		if idx := strings.Index(member, "("); idx >= 0 {
			member = strings.TrimSpace(member[:idx])
		}
		if member == "" {
			continue
		}
		memberReceiverType := current
		info, ok := a.DB.ResolveMember(memberReceiverType, member)
		if !ok || info.ReturnType == "" {
			return "", false
		}
		current = info.ReturnType
		if called {
			if typ, ok := a.receiverAfterCalls(current, raw, a.memberCallUsesReturnedDefault(memberReceiverType, member)); ok {
				current = typ
			} else {
				return "", false
			}
		}
	}
	return current, true
}

func callableCompletionSymbol(sym Symbol) bool {
	switch strings.ToLower(sym.Kind) {
	case "sub", "function", "declare_sub", "declare_function":
		return true
	default:
		return false
	}
}

func setRHSCompletionSymbol(sym Symbol) bool {
	switch strings.ToLower(sym.Kind) {
	case "class":
		return true
	case "module":
		return strings.EqualFold(sym.ModuleKind, "class") || strings.EqualFold(sym.ModuleKind, "form")
	case "function", "property", "property_get":
		return objectLikeType(returnTypeFromDetail(sym.Detail))
	default:
		return false
	}
}

func valueRHSCompletionSymbol(sym Symbol) bool {
	switch strings.ToLower(sym.Kind) {
	case "const", "enum_member", "module_variable", "local_variable", "field", "parameter", "function", "property", "property_get":
		return true
	default:
		return false
	}
}

func returnTypeFromDetail(detail string) string {
	re := regexp.MustCompile(`(?i)\bAs\s+([A-Za-z_][A-Za-z0-9_.]*)\s*$`)
	if m := re.FindStringSubmatch(strings.TrimSpace(detail)); len(m) > 1 {
		return m[1]
	}
	return ""
}

func objectLikeType(name string) bool {
	name = strings.TrimSpace(name)
	if name == "" {
		return false
	}
	if isObjectFallbackType(name) {
		return true
	}
	if strings.Contains(name, ".") {
		return true
	}
	switch strings.ToLower(name) {
	case "boolean", "byte", "currency", "date", "decimal", "double", "integer", "long", "longlong", "longptr", "single", "string", "variant", "any":
		return false
	default:
		return true
	}
}

func (a Analyzer) syntaxCompletions(doc Document, pos Position, prefix string) []Completion {
	start, typed, ok := statementPrefix(prefix)
	if !ok {
		return nil
	}
	replaceRange := Range{
		Start: Position{Line: pos.Line, Character: utf16Len(prefix[:start])},
		End:   pos,
	}
	if isModuleLevelPosition(doc.AnalysisSource(), pos) {
		if typed == "" && moduleHasContent(doc.AnalysisSource()) {
			return nil
		}
		return completionsFromSpecs(moduleCompletionSpecs(doc.AnalysisSource()), typed, replaceRange)
	}
	return completionsFromSpecs(procedureStatementCompletions, typed, replaceRange)
}

func moduleHasContent(source string) bool {
	for _, line := range normalizedLines(source) {
		if strings.TrimSpace(stripLineComment(line)) != "" {
			return true
		}
	}
	return false
}

func moduleCompletionSpecs(source string) []syntaxCompletionSpec {
	if !hasOptionExplicit(source) {
		return moduleDeclarationCompletions
	}
	out := make([]syntaxCompletionSpec, 0, len(moduleDeclarationCompletions))
	for _, spec := range moduleDeclarationCompletions {
		if strings.EqualFold(spec.label, "Option Explicit") {
			continue
		}
		out = append(out, spec)
	}
	return out
}

func (a Analyzer) globalCompletions(prefix string) []Completion {
	var out []Completion
	out = append(out, builtinLiteralCompletions(prefix, Range{})...)
	out = append(out, a.vbaGlobalMemberCompletions(prefix, Range{})...)
	for _, typ := range a.DB.TypeNames() {
		if completionMatches(typ, prefix) {
			out = append(out, Completion{Label: typ, Kind: "type", Detail: "type"})
		}
	}
	for _, constant := range a.DB.ConstantsList() {
		if completionMatches(constant.Name, prefix) {
			out = append(out, Completion{
				Label:         constant.Name,
				Kind:          "constant",
				Detail:        firstNonEmpty(constant.EnumGroup, constant.Type, constant.Kind),
				Documentation: constant.Summary,
			})
		}
	}
	for _, global := range a.DB.GlobalsList() {
		if completionMatches(global.Name, prefix) {
			out = append(out, Completion{
				Label:  global.Name,
				Kind:   "variable",
				Detail: global.ReturnType,
			})
		}
	}
	return uniqueCompletions(out)
}

func builtinLiteralCompletions(prefix string, replaceRange Range) []Completion {
	literals := []struct {
		label  string
		detail string
	}{
		{"True", "Boolean literal"},
		{"False", "Boolean literal"},
		{"Nothing", "Object literal"},
		{"Null", "Variant literal"},
		{"Empty", "Variant literal"},
	}
	var out []Completion
	for _, literal := range literals {
		if !completionMatches(literal.label, prefix) {
			continue
		}
		replace := replaceRange
		item := Completion{Label: literal.label, Kind: "constant", Detail: literal.detail}
		if replaceRange != (Range{}) {
			item.ReplaceRange = &replace
		}
		out = append(out, item)
	}
	return out
}

func (a Analyzer) vbaGlobalMemberCompletions(prefix string, replaceRange Range) []Completion {
	var out []Completion
	for _, member := range a.DB.Members("VBA.Global") {
		if !completionMatches(member.Name, prefix) {
			continue
		}
		kind := "function"
		replace := replaceRange
		item := Completion{
			Label:  member.Name,
			Kind:   kind,
			Detail: a.signatureFromMember("VBA.Global", member, "method").Label,
		}
		if replaceRange != (Range{}) {
			item.ReplaceRange = &replace
		}
		out = append(out, item)
	}
	return out
}

type syntaxCompletionSpec struct {
	label         string
	detail        string
	insertText    string
	documentation string
}

var moduleDeclarationCompletions = []syntaxCompletionSpec{
	{
		label:         "Option Explicit",
		detail:        "Require explicit variable declarations",
		insertText:    "Option Explicit",
		documentation: "Adds the module-level `Option Explicit` declaration.",
	},
	{
		label:         "Option Base 1",
		detail:        "Set default array lower bound",
		insertText:    "Option Base 1",
		documentation: "Adds the module-level `Option Base 1` declaration.",
	},
	{
		label:         "Option Private Module",
		detail:        "Hide module members from external projects",
		insertText:    "Option Private Module",
		documentation: "Adds the module-level `Option Private Module` declaration.",
	},
	{
		label:         "Public",
		detail:        "Public declaration modifier",
		insertText:    "Public ",
		documentation: "Starts a public module-level declaration.",
	},
	{
		label:         "Private",
		detail:        "Private declaration modifier",
		insertText:    "Private ",
		documentation: "Starts a private module-level declaration.",
	},
	{
		label:         "Friend",
		detail:        "Friend declaration modifier",
		insertText:    "Friend ",
		documentation: "Starts a friend declaration in a class module.",
	},
	{
		label:         "Sub",
		detail:        "Procedure declaration",
		insertText:    "Sub ${1:Name}()\n    $0\nEnd Sub",
		documentation: "Creates a module-level Sub procedure.",
	},
	{
		label:         "Public Sub",
		detail:        "Public procedure declaration",
		insertText:    "Public Sub ${1:Name}()\n    $0\nEnd Sub",
		documentation: "Creates a public Sub procedure.",
	},
	{
		label:         "Private Sub",
		detail:        "Private procedure declaration",
		insertText:    "Private Sub ${1:Name}()\n    $0\nEnd Sub",
		documentation: "Creates a private Sub procedure.",
	},
	{
		label:         "Function",
		detail:        "Function declaration",
		insertText:    "Function ${1:Name}() As ${2:Variant}\n    $0\nEnd Function",
		documentation: "Creates a module-level Function procedure.",
	},
	{
		label:         "Public Function",
		detail:        "Public function declaration",
		insertText:    "Public Function ${1:Name}() As ${2:Variant}\n    $0\nEnd Function",
		documentation: "Creates a public Function procedure.",
	},
	{
		label:         "Private Function",
		detail:        "Private function declaration",
		insertText:    "Private Function ${1:Name}() As ${2:Variant}\n    $0\nEnd Function",
		documentation: "Creates a private Function procedure.",
	},
	{
		label:         "Property Get",
		detail:        "Property getter declaration",
		insertText:    "Property Get ${1:Name}() As ${2:Variant}\n    $0\nEnd Property",
		documentation: "Creates a Property Get procedure.",
	},
	{
		label:         "Property Let",
		detail:        "Property setter declaration",
		insertText:    "Property Let ${1:Name}(ByVal ${2:value} As ${3:Variant})\n    $0\nEnd Property",
		documentation: "Creates a Property Let procedure.",
	},
	{
		label:         "Property Set",
		detail:        "Object property setter declaration",
		insertText:    "Property Set ${1:Name}(ByVal ${2:value} As ${3:Object})\n    $0\nEnd Property",
		documentation: "Creates a Property Set procedure.",
	},
	{
		label:         "Public Property Get",
		detail:        "Public property getter declaration",
		insertText:    "Public Property Get ${1:Name}() As ${2:Variant}\n    $0\nEnd Property",
		documentation: "Creates a public Property Get procedure.",
	},
	{
		label:         "Public Property Let",
		detail:        "Public property setter declaration",
		insertText:    "Public Property Let ${1:Name}(ByVal ${2:value} As ${3:Variant})\n    $0\nEnd Property",
		documentation: "Creates a public Property Let procedure.",
	},
	{
		label:         "Public Property Set",
		detail:        "Public object property setter declaration",
		insertText:    "Public Property Set ${1:Name}(ByVal ${2:value} As ${3:Object})\n    $0\nEnd Property",
		documentation: "Creates a public Property Set procedure.",
	},
	{
		label:         "Private Property Get",
		detail:        "Private property getter declaration",
		insertText:    "Private Property Get ${1:Name}() As ${2:Variant}\n    $0\nEnd Property",
		documentation: "Creates a private Property Get procedure.",
	},
	{
		label:         "Private Property Let",
		detail:        "Private property setter declaration",
		insertText:    "Private Property Let ${1:Name}(ByVal ${2:value} As ${3:Variant})\n    $0\nEnd Property",
		documentation: "Creates a private Property Let procedure.",
	},
	{
		label:         "Private Property Set",
		detail:        "Private object property setter declaration",
		insertText:    "Private Property Set ${1:Name}(ByVal ${2:value} As ${3:Object})\n    $0\nEnd Property",
		documentation: "Creates a private Property Set procedure.",
	},
	{
		label:         "Dim",
		detail:        "Module variable declaration",
		insertText:    "Dim ${1:name} As ${2:Variant}",
		documentation: "Declares a module-level variable.",
	},
	{
		label:         "Const",
		detail:        "Constant declaration",
		insertText:    "Const ${1:Name} As ${2:Variant} = ${3:value}",
		documentation: "Declares a module-level constant.",
	},
	{
		label:         "Public Const",
		detail:        "Public constant declaration",
		insertText:    "Public Const ${1:Name} As ${2:Variant} = ${3:value}",
		documentation: "Declares a public module-level constant.",
	},
	{
		label:         "Private Const",
		detail:        "Private constant declaration",
		insertText:    "Private Const ${1:Name} As ${2:Variant} = ${3:value}",
		documentation: "Declares a private module-level constant.",
	},
	{
		label:         "Type",
		detail:        "User-defined type declaration",
		insertText:    "Type ${1:Name}\n    ${2:Field} As ${3:Variant}\nEnd Type",
		documentation: "Declares a user-defined type.",
	},
	{
		label:         "Public Type",
		detail:        "Public user-defined type declaration",
		insertText:    "Public Type ${1:Name}\n    ${2:Field} As ${3:Variant}\nEnd Type",
		documentation: "Declares a public user-defined type.",
	},
	{
		label:         "Private Type",
		detail:        "Private user-defined type declaration",
		insertText:    "Private Type ${1:Name}\n    ${2:Field} As ${3:Variant}\nEnd Type",
		documentation: "Declares a private user-defined type.",
	},
	{
		label:         "Enum",
		detail:        "Enum declaration",
		insertText:    "Enum ${1:Name}\n    ${2:Member} = ${3:0}\nEnd Enum",
		documentation: "Declares an enum.",
	},
	{
		label:         "Public Enum",
		detail:        "Public enum declaration",
		insertText:    "Public Enum ${1:Name}\n    ${2:Member} = ${3:0}\nEnd Enum",
		documentation: "Declares a public enum.",
	},
	{
		label:         "Private Enum",
		detail:        "Private enum declaration",
		insertText:    "Private Enum ${1:Name}\n    ${2:Member} = ${3:0}\nEnd Enum",
		documentation: "Declares a private enum.",
	},
	{
		label:         "Declare PtrSafe Function",
		detail:        "External function declaration",
		insertText:    "Public Declare PtrSafe Function ${1:Name} Lib \"${2:library}\" (${3:args}) As ${4:LongPtr}",
		documentation: "Declares an external PtrSafe function.",
	},
	{
		label:         "Declare PtrSafe Sub",
		detail:        "External sub declaration",
		insertText:    "Public Declare PtrSafe Sub ${1:Name} Lib \"${2:library}\" (${3:args})",
		documentation: "Declares an external PtrSafe subroutine.",
	},
}

var procedureStatementCompletions = []syntaxCompletionSpec{
	{
		label:         "Dim",
		detail:        "Local variable declaration",
		insertText:    "Dim ${1:name} As ${2:Variant}",
		documentation: "Declares a procedure-local variable.",
	},
	{
		label:         "Set",
		detail:        "Object assignment",
		insertText:    "Set ${1:target} = ${2:expression}",
		documentation: "Assigns an object reference in a procedure.",
	},
	{
		label:         "Debug.Print",
		detail:        "Write to the Immediate window",
		insertText:    "Debug.Print ${1:expression}",
		documentation: "Writes an expression to the VBA Immediate window.",
	},
	{
		label:         "If Then",
		detail:        "Conditional block",
		insertText:    "If ${1:condition} Then\n    $0\nEnd If",
		documentation: "Creates an If block.",
	},
	{
		label:         "If Else",
		detail:        "Conditional block with Else",
		insertText:    "If ${1:condition} Then\n    ${2:statements}\nElse\n    $0\nEnd If",
		documentation: "Creates an If block with an Else branch.",
	},
	{
		label:         "For Next",
		detail:        "Counter loop",
		insertText:    "For ${1:i} = ${2:1} To ${3:10}\n    $0\nNext ${1:i}",
		documentation: "Creates a For...Next loop.",
	},
	{
		label:         "For Each",
		detail:        "Collection loop",
		insertText:    "For Each ${1:item} In ${2:collection}\n    $0\nNext ${1:item}",
		documentation: "Creates a For Each loop.",
	},
	{
		label:         "Do While",
		detail:        "Condition loop",
		insertText:    "Do While ${1:condition}\n    $0\nLoop",
		documentation: "Creates a Do While loop.",
	},
	{
		label:         "Do Until",
		detail:        "Condition loop",
		insertText:    "Do Until ${1:condition}\n    $0\nLoop",
		documentation: "Creates a Do Until loop.",
	},
	{
		label:         "Select Case",
		detail:        "Select block",
		insertText:    "Select Case ${1:expression}\nCase ${2:value}\n    $0\nEnd Select",
		documentation: "Creates a Select Case block.",
	},
	{
		label:         "With",
		detail:        "With block",
		insertText:    "With ${1:expression}\n    $0\nEnd With",
		documentation: "Creates a With block.",
	},
}

func completionsFromSpecs(specs []syntaxCompletionSpec, prefix string, replaceRange Range) []Completion {
	var out []Completion
	for _, spec := range specs {
		if !completionMatches(spec.label, prefix) {
			continue
		}
		if strings.EqualFold(strings.TrimSpace(spec.label), strings.TrimSpace(prefix)) {
			continue
		}
		replace := replaceRange
		out = append(out, Completion{
			Label:         spec.label,
			Kind:          "snippet",
			Detail:        spec.detail,
			Documentation: spec.documentation,
			InsertText:    spec.insertText,
			Snippet:       strings.Contains(spec.insertText, "$"),
			ReplaceRange:  &replace,
		})
	}
	return out
}

func memberCompletionContext(prefix string) (memberPrefix string, receiverExpr string, ok bool) {
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	if !strings.HasSuffix(beforeWord, ".") {
		return "", "", false
	}
	beforeDot := strings.TrimSuffix(beforeWord, ".")
	receiver := expressionBefore(beforeDot)
	if simple := simpleCompletionReceiver(beforeDot); simple != "" {
		receiver = simple
	}
	receiver = trimUnclosedCallReceiver(receiver)
	receiver = trimWithExpressionPrefix(receiver)
	if fields := strings.Fields(receiver); len(fields) > 1 {
		receiver = fields[len(fields)-1]
	}
	if receiver == "" {
		return "", "", false
	}
	return wordPrefix, receiver, true
}

func trimUnclosedCallReceiver(expr string) string {
	open := lastUnclosedParen(expr)
	if open < 0 {
		return expr
	}
	inner := strings.TrimSpace(expr[open+1:])
	if inner == "" {
		return expr
	}
	return inner
}

func trimWithExpressionPrefix(expr string) string {
	trimmed := strings.TrimSpace(expr)
	if len(trimmed) < len("With ") || !strings.EqualFold(trimmed[:len("With")], "With") || !isSpaceByte(trimmed[len("With")]) {
		return expr
	}
	rest := strings.TrimSpace(trimmed[len("With"):])
	if rest == "" {
		return expr
	}
	return rest
}

func isSpaceByte(ch byte) bool {
	return ch == ' ' || ch == '\t'
}

func (a Analyzer) withBlockMemberCompletionContext(doc Document, pos Position, prefix string) (memberPrefix string, receiverType string, ok bool) {
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	if !strings.HasSuffix(beforeWord, ".") {
		return "", "", false
	}
	beforeDot := strings.TrimSuffix(beforeWord, ".")
	if strings.TrimSpace(beforeDot) != "" && !withRelativeDotPrefix(beforeDot) {
		return "", "", false
	}
	state := newPositiveWithState()
	typ, ok := a.withReceiverTypeAt(doc, pos, byteOffsetForDocumentPosition(doc, pos), nil, state)
	if state.unresolvedControl {
		// Keep this a member position, without offering unrelated global names.
		return wordPrefix, "", true
	}
	if !ok {
		return "", "", false
	}
	return wordPrefix, typ, true
}

func withRelativeDotPrefix(beforeDot string) bool {
	fields := strings.Fields(beforeDot)
	return len(fields) > 0 && strings.EqualFold(fields[len(fields)-1], "With")
}

func typeCompletionContext(prefix string, pos Position) (typePrefix string, replaceRange Range, ok bool) {
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	if !endsWithTypeIntro(beforeWord) {
		return "", Range{}, false
	}
	start := len(prefix) - len(wordPrefix)
	return wordPrefix, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(prefix[:start])},
		End:   pos,
	}, true
}

func procedureParameterCompletionContext(prefix string, pos Position) (paramPrefix string, replaceRange Range, ok bool) {
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	lower := strings.ToLower(strings.TrimSpace(beforeWord))
	if !procedureDeclarationParameterPrefix(lower) {
		return "", Range{}, false
	}
	start := len(prefix) - len(wordPrefix)
	return wordPrefix, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(prefix[:start])},
		End:   pos,
	}, true
}

func procedureDeclarationParameterPrefix(lower string) bool {
	open := strings.LastIndex(lower, "(")
	if open < 0 || strings.LastIndex(lower, ")") > open {
		return false
	}
	head := strings.TrimSpace(lower[:open])
	return regexp.MustCompile(`(?i)\b(sub|function|property\s+(get|let|set))\s+[A-Za-z_][A-Za-z0-9_]*\s*$`).MatchString(head)
}

func parameterModifierCompletions(prefix string, replaceRange Range) []Completion {
	specs := []syntaxCompletionSpec{
		{label: "ByVal", detail: "Pass parameter by value", insertText: "ByVal "},
		{label: "ByRef", detail: "Pass parameter by reference", insertText: "ByRef "},
		{label: "Optional", detail: "Optional parameter", insertText: "Optional "},
		{label: "ParamArray", detail: "Variable-length argument list", insertText: "ParamArray "},
	}
	return completionsFromSpecs(specs, prefix, replaceRange)
}

func callCompletionContext(prefix string, pos Position) (callPrefix string, replaceRange Range, ok bool) {
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	if !regexp.MustCompile(`(?i)(^|:)\s*Call\s*$`).MatchString(beforeWord) {
		return "", Range{}, false
	}
	start := len(prefix) - len(wordPrefix)
	return wordPrefix, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(prefix[:start])},
		End:   pos,
	}, true
}

func setRHSCompletionContext(prefix string, pos Position) (rhsPrefix string, replaceRange Range, ok bool) {
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	if !regexp.MustCompile(`(?i)(^|:)\s*Set\s+[A-Za-z_][A-Za-z0-9_]*\s*=\s*$`).MatchString(beforeWord) {
		return "", Range{}, false
	}
	start := len(prefix) - len(wordPrefix)
	return wordPrefix, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(prefix[:start])},
		End:   pos,
	}, true
}

func valueRHSCompletionContext(prefix string, pos Position) (rhsPrefix string, replaceRange Range, ok bool) {
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	eq := assignmentOperatorIndex(beforeWord)
	if eq < 0 {
		return "", Range{}, false
	}
	lhs := strings.TrimSpace(beforeWord[:eq])
	if disallowedValueAssignmentLHS(lhs) {
		return "", Range{}, false
	}
	if strings.TrimSpace(beforeWord[eq+1:]) != "" {
		return "", Range{}, false
	}
	start := len(prefix) - len(wordPrefix)
	return wordPrefix, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(prefix[:start])},
		End:   pos,
	}, true
}

func conditionCompletionContext(prefix string, pos Position) (conditionPrefix string, replaceRange Range, ok bool) {
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	if !conditionExpressionPrefix(beforeWord) {
		return "", Range{}, false
	}
	start := len(prefix) - len(wordPrefix)
	return wordPrefix, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(prefix[:start])},
		End:   pos,
	}, true
}

func forEachInCompletionContext(prefix string, pos Position) (eachPrefix string, replaceRange Range, ok bool) {
	wordPrefix := currentIdentifierPrefix(prefix)
	beforeWord := strings.TrimRight(prefix[:len(prefix)-len(wordPrefix)], " \t")
	if !regexp.MustCompile(`(?i)(^|:)\s*For\s+Each\s+[A-Za-z_][A-Za-z0-9_]*\s+In\s*$`).MatchString(beforeWord) {
		return "", Range{}, false
	}
	start := len(prefix) - len(wordPrefix)
	return wordPrefix, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(prefix[:start])},
		End:   pos,
	}, true
}

func createObjectProgIDCompletionContext(prefix string, pos Position) (progIDPrefix string, replaceRange Range, quoteInsert bool, ok bool) {
	quote := strings.LastIndex(prefix, `"`)
	createObjectArgStart := regexp.MustCompile(`(?i)\bCreateObject\s*(?:\(\s*)?(?:Class\s*:=\s*)?$`)
	if quote >= 0 {
		beforeQuote := prefix[:quote]
		if !createObjectArgStart.MatchString(beforeQuote) {
			return "", Range{}, false, false
		}
		progIDPrefix = prefix[quote+1:]
		if strings.Contains(progIDPrefix, `"`) {
			return "", Range{}, false, false
		}
		return progIDPrefix, Range{
			Start: Position{Line: pos.Line, Character: utf16Len(prefix[:quote+1])},
			End:   pos,
		}, false, true
	}
	if !createObjectArgStart.MatchString(prefix) {
		return "", Range{}, false, false
	}
	return "", Range{
		Start: pos,
		End:   pos,
	}, true, true
}

func insideOpenString(prefix string) bool {
	inString := false
	for i := 0; i < len(prefix); i++ {
		if prefix[i] != '"' {
			continue
		}
		if inString && i+1 < len(prefix) && prefix[i+1] == '"' {
			i++
			continue
		}
		inString = !inString
	}
	return inString
}

func assignmentOperatorIndex(prefix string) int {
	inString := false
	depth := 0
	idx := -1
	for i := 0; i < len(prefix); i++ {
		ch := prefix[i]
		if ch == '"' {
			if inString && i+1 < len(prefix) && prefix[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
			continue
		}
		if inString {
			continue
		}
		switch ch {
		case '(':
			depth++
		case ')':
			if depth > 0 {
				depth--
			}
		case '=':
			if depth == 0 && isAssignmentEqual(prefix, i) {
				idx = i
			}
		}
	}
	return idx
}

func isAssignmentEqual(prefix string, idx int) bool {
	if idx > 0 {
		switch prefix[idx-1] {
		case '<', '>', '=':
			return false
		}
	}
	if idx+1 < len(prefix) {
		switch prefix[idx+1] {
		case '<', '>', '=':
			return false
		}
	}
	return true
}

func disallowedValueAssignmentLHS(lhs string) bool {
	fields := strings.Fields(strings.ToLower(lhs))
	if len(fields) == 0 {
		return true
	}
	switch fields[0] {
	case "set", "if", "elseif", "while", "until", "for", "case", "select":
		return true
	case "do", "loop":
		return len(fields) > 1 && (fields[1] == "while" || fields[1] == "until")
	default:
		return false
	}
}

func conditionExpressionPrefix(prefix string) bool {
	clean := strings.TrimSpace(stripLineComment(prefix))
	if clean == "" {
		return false
	}
	lower := strings.ToLower(clean)
	if regexp.MustCompile(`\bthen\b`).MatchString(lower) {
		return false
	}
	switch {
	case lower == "if" || strings.HasPrefix(lower, "if "):
		return true
	case lower == "elseif" || strings.HasPrefix(lower, "elseif "):
		return true
	case lower == "while" || strings.HasPrefix(lower, "while "):
		return true
	case lower == "do while" || strings.HasPrefix(lower, "do while "):
		return true
	case lower == "do until" || strings.HasPrefix(lower, "do until "):
		return true
	case lower == "loop while" || strings.HasPrefix(lower, "loop while "):
		return true
	case lower == "loop until" || strings.HasPrefix(lower, "loop until "):
		return true
	default:
		return false
	}
}

func endsWithTypeIntro(prefix string) bool {
	fields := strings.Fields(prefix)
	if len(fields) == 0 {
		return false
	}
	last := strings.ToLower(fields[len(fields)-1])
	if last == "as" || last == "new" {
		return true
	}
	return false
}

func statementPrefix(prefix string) (start int, typed string, ok bool) {
	start = len(prefix) - len(strings.TrimLeft(prefix, " \t"))
	typed = strings.TrimSpace(prefix[start:])
	if typed == "" {
		return start, typed, true
	}
	for _, r := range typed {
		if isIdentRune(r) || r == ' ' || r == '\t' {
			continue
		}
		return 0, "", false
	}
	return start, strings.Join(strings.Fields(typed), " "), true
}

func isModuleLevelPosition(source string, pos Position) bool {
	lines := normalizedLines(source)
	if pos.Line <= 0 {
		return true
	}
	depth := 0
	for lineNo, line := range lines {
		if lineNo >= pos.Line {
			break
		}
		text := strings.TrimSpace(line[:codeLimit(line)])
		if text == "" {
			continue
		}
		lower := strings.ToLower(text)
		switch {
		case strings.HasPrefix(lower, "end sub") || strings.HasPrefix(lower, "end function") || strings.HasPrefix(lower, "end property"):
			if depth > 0 {
				depth--
			}
		case procedureStartLine(lower):
			depth++
		}
	}
	return depth == 0
}

func procedureStartLine(lower string) bool {
	if strings.HasPrefix(lower, "end ") {
		return false
	}
	fields := strings.Fields(lower)
	for len(fields) > 0 {
		switch fields[0] {
		case "public", "private", "friend", "static":
			fields = fields[1:]
		default:
			goto done
		}
	}
done:
	if len(fields) == 0 {
		return false
	}
	switch fields[0] {
	case "sub", "function":
		return true
	case "property":
		return len(fields) > 1 && (fields[1] == "get" || fields[1] == "let" || fields[1] == "set")
	default:
		return false
	}
}

func currentIdentifierPrefix(prefix string) string {
	end := len(prefix)
	start := end
	for start > 0 {
		r, size := lastRune(prefix[:start])
		if !isCompletionIdentRune(r) {
			break
		}
		start -= size
	}
	return prefix[start:end]
}

func isCompletionIdentRune(r rune) bool {
	return isIdentRune(r) || unicode.IsLetter(r) || unicode.IsDigit(r) || unicode.IsMark(r)
}

// Extract only a simple qualifier chain here. The general expression parser
// still owns calls/indexers; completion also needs Unicode source names.
func simpleCompletionReceiver(prefix string) string {
	prefix = strings.TrimRight(prefix, " \t")
	start := len(prefix)
	for start > 0 {
		r, size := lastRune(prefix[:start])
		if r != '.' && !isCompletionIdentRune(r) {
			break
		}
		start -= size
	}
	name := prefix[start:]
	if strings.HasPrefix(name, ".") {
		return ""
	}
	return name
}

func completionMatches(label, prefix string) bool {
	prefix = strings.TrimSpace(prefix)
	return prefix == "" || strings.HasPrefix(strings.ToLower(label), strings.ToLower(prefix))
}

func uniqueCompletions(items []Completion) []Completion {
	seen := map[string]bool{}
	out := items[:0]
	for _, item := range items {
		if item.Label == "" {
			continue
		}
		key := strings.ToLower(item.Kind + "\x00" + item.Label)
		if seen[key] {
			continue
		}
		seen[key] = true
		out = append(out, item)
	}
	sort.SliceStable(out, func(i, j int) bool {
		if out[i].Label != out[j].Label {
			return strings.ToLower(out[i].Label) < strings.ToLower(out[j].Label)
		}
		return out[i].Kind < out[j].Kind
	})
	return out
}

func completionKindForSourceSymbol(sym Symbol) string {
	if strings.EqualFold(sym.Kind, "module") && strings.EqualFold(sym.ModuleKind, "class") {
		return "type"
	}
	return completionKindForSymbol(sym.Kind)
}

func completionKindForSymbol(kind string) string {
	switch strings.ToLower(kind) {
	case "sub", "function", "property", "property_get", "property_let", "property_set":
		return "function"
	case "const":
		return "constant"
	case "module_variable", "local_variable", "field", "parameter":
		return "variable"
	case "class":
		return "type"
	case "module", "enum", "enum_member":
		return strings.ToLower(kind)
	case "type":
		return "struct"
	default:
		return "symbol"
	}
}

func locationKey(path string, r Range) string {
	return fmt.Sprintf("%s:%d:%d:%d:%d", pathKey(path), r.Start.Line, r.Start.Character, r.End.Line, r.End.Character)
}

func pathKey(path string) string {
	if strings.TrimSpace(path) == "" {
		return ""
	}
	clean := filepath.Clean(path)
	if runtime.GOOS == "windows" {
		clean = strings.ToLower(clean)
	}
	return clean
}

func symbolsFromFile(file symbols.FileResult, uri string) []Symbol {
	out := make([]Symbol, 0, len(file.Symbols))
	for _, sym := range file.Symbols {
		if strings.TrimSpace(sym.Name) == "" {
			continue
		}
		var documentation doccomments.SymbolDocumentation
		if sym.Documentation != nil {
			documentation = *sym.Documentation
		}
		converted := Symbol{
			Name:                sym.Name,
			Kind:                sym.Kind,
			Detail:              firstNonEmpty(sym.Signature, sym.Kind+" "+sym.Name),
			ReturnType:          sym.ReturnType,
			IsArray:             sym.IsArray,
			Parameters:          symbolParameters(sym.Parameters),
			Documentation:       documentation,
			DocStartLine:        sym.DocStartLine,
			File:                firstNonEmpty(uri, file.Path, sym.File),
			Module:              sym.Module,
			ModuleKind:          file.ModuleKind,
			PredeclaredID:       symbols.IsPredeclaredClass(sym),
			Parent:              sym.Parent,
			Visibility:          sym.Visibility,
			ConditionalBranches: append([]procedureir.ConditionalBranch(nil), sym.ConditionalBranches...),
			Range: Range{
				Start: Position{Line: sym.StartLine - 1, Character: max(0, sym.StartColumn-1)},
				End:   Position{Line: sym.EndLine - 1, Character: max(0, sym.EndColumn-1)},
			},
			Selection: Range{
				Start: Position{Line: sym.StartLine - 1, Character: max(0, sym.StartColumn-1)},
				End:   Position{Line: sym.StartLine - 1, Character: max(0, sym.StartColumn-1+utf16Len(sym.Name))},
			},
		}
		if !rangeContains(converted.Range, converted.Selection) {
			converted.Selection = Range{Start: converted.Range.Start, End: converted.Range.Start}
		}
		out = append(out, converted)
	}
	return out
}

func symbolParameters(params []symbols.Parameter) []Parameter {
	if len(params) == 0 {
		return nil
	}
	out := make([]Parameter, 0, len(params))
	for _, param := range params {
		out = append(out, Parameter{
			Name:       param.Name,
			Type:       firstNonEmpty(param.Type, "Variant"),
			IsArray:    param.IsArray,
			Passing:    firstNonEmpty(param.Passing, "ByRef"),
			Optional:   param.Optional,
			ParamArray: param.ParamArray,
		})
	}
	return out
}

func lineDiagnostic(code, severity string, zeroLine int, msg string) Diagnostic {
	return Diagnostic{
		Code:     code,
		Severity: severity,
		Source:   "xlflow",
		Message:  msg,
		Range: Range{
			Start: Position{Line: zeroLine, Character: 0},
			End:   Position{Line: zeroLine, Character: 1},
		},
	}
}

func issueRange(source string, oneLine int, oneColumn int) Range {
	start := issuePosition(source, oneLine, oneColumn)
	return Range{Start: start, End: Position{Line: start.Line, Character: start.Character + 1}}
}

func issueRangeWithEnd(source string, startLine, startColumn, endLine, endColumn int) Range {
	return Range{
		Start: issuePosition(source, startLine, startColumn),
		End:   issuePosition(source, endLine, endColumn),
	}
}

func issuePosition(source string, oneLine int, oneColumn int) Position {
	line := max(0, oneLine-1)
	lines := normalizedLines(source)
	if len(lines) == 0 {
		return Position{Line: line, Character: 0}
	}
	if line >= len(lines) {
		line = len(lines) - 1
	}
	start := 0
	if oneColumn > 0 {
		start = oneColumn - 1
	}
	text := lines[line]
	if start > len(text) {
		start = len(text)
	}
	for start > 0 && start < len(text) && !utf8.RuneStart(text[start]) {
		start--
	}
	character := utf16Len(text[:start])
	return Position{Line: line, Character: character}
}

func WordAt(source string, pos Position) (string, Range) {
	line := lineAt(source, pos.Line)
	if line == "" {
		return "", Range{Start: pos, End: pos}
	}
	byteCol := byteIndexForUTF16(line, pos.Character)
	if byteCol > len(line) {
		byteCol = len(line)
	}
	start := byteCol
	for start > 0 {
		r, size := lastRune(line[:start])
		if !isIdentRune(r) {
			break
		}
		start -= size
	}
	end := byteCol
	for end < len(line) {
		r, size := firstRune(line[end:])
		if !isIdentRune(r) {
			break
		}
		end += size
	}
	word := line[start:end]
	return word, Range{
		Start: Position{Line: pos.Line, Character: utf16Len(line[:start])},
		End:   Position{Line: pos.Line, Character: utf16Len(line[:end])},
	}
}

func normalizedLines(source string) []string {
	source = strings.ReplaceAll(source, "\r\n", "\n")
	source = strings.ReplaceAll(source, "\r", "\n")
	return strings.Split(source, "\n")
}

func lineAt(source string, zeroLine int) string {
	lines := normalizedLines(source)
	if zeroLine < 0 || zeroLine >= len(lines) {
		return ""
	}
	return lines[zeroLine]
}

func utf16Prefix(line string, character int) string {
	idx := byteIndexForUTF16(line, character)
	if idx > len(line) {
		idx = len(line)
	}
	return line[:idx]
}

func byteOffsetForPosition(source string, pos Position) int {
	if pos.Line < 0 {
		return 0
	}
	lineStart := 0
	for lineNo := 0; ; lineNo++ {
		lineEnd, nextLineStart := rawLineBounds(source, lineStart)
		if lineNo == pos.Line {
			line := source[lineStart:lineEnd]
			idx := byteIndexForUTF16(line, pos.Character)
			if idx > len(line) {
				idx = len(line)
			}
			return lineStart + idx
		}
		if nextLineStart == len(source) {
			break
		}
		lineStart = nextLineStart
	}
	return len(source)
}

func byteOffsetForDocumentPosition(doc Document, pos Position) int {
	if snapshot := analysisSnapshotForDocument(doc); snapshot != nil {
		return snapshot.byteOffset(pos)
	}
	return byteOffsetForPosition(doc.Source, pos)
}

func positionForByteOffset(source string, offset int) Position {
	if offset <= 0 {
		return Position{}
	}
	lineStart := 0
	for lineNo := 0; ; lineNo++ {
		lineEnd, nextLineStart := rawLineBounds(source, lineStart)
		if offset <= lineEnd {
			line := source[lineStart:lineEnd]
			return Position{Line: lineNo, Character: utf16Len(line[:max(0, min(offset-lineStart, len(line)))])}
		}
		if offset < nextLineStart {
			line := source[lineStart:lineEnd]
			return Position{Line: lineNo, Character: utf16Len(line)}
		}
		if nextLineStart == len(source) {
			return Position{Line: lineNo + 1}
		}
		lineStart = nextLineStart
	}
}

func positionForDocumentByteOffset(doc Document, offset int) Position {
	if snapshot := analysisSnapshotForDocument(doc); snapshot != nil {
		return snapshot.position(offset)
	}
	return positionForByteOffset(doc.Source, offset)
}

// rawLineBounds returns the end of the current line's text and the start of
// the following line without normalizing the source. Byte offsets from the
// parser refer to this original representation, including CRLF line endings.
func rawLineBounds(source string, lineStart int) (lineEnd, nextLineStart int) {
	for i := lineStart; i < len(source); i++ {
		switch source[i] {
		case '\n':
			return i, i + 1
		case '\r':
			if i+1 < len(source) && source[i+1] == '\n' {
				return i, i + 2
			}
			return i, i + 1
		}
	}
	return len(source), len(source)
}

// ByteColumnForUTF16Character maps a zero-based editor character offset to a
// one-based UTF-8 byte column using the same conversion as source edits.
func ByteColumnForUTF16Character(line string, character int) int {
	return byteIndexForUTF16(line, character) + 1
}

func byteIndexForUTF16(s string, character int) int {
	if character <= 0 {
		return 0
	}
	units := 0
	for idx, r := range s {
		next := units + len(utf16.Encode([]rune{r}))
		if next > character {
			return idx
		}
		units = next
	}
	return len(s)
}

func utf16Len(s string) int {
	return len(utf16.Encode([]rune(s)))
}

func expressionBefore(prefix string) string {
	prefix = strings.TrimRight(prefix, " \t")
	if prefix == "" {
		return ""
	}
	start := len(prefix)
	depth := 0
	for start > 0 {
		r, size := lastRune(prefix[:start])
		if r == ')' {
			depth++
		} else if r == '(' && depth > 0 {
			depth--
		} else if depth == 0 && !isExprRune(r) {
			break
		}
		start -= size
	}
	return strings.TrimSpace(prefix[start:])
}

func splitMemberExpression(expr string) []string {
	var parts []string
	start := 0
	depth := 0
	inString := false
	for i := 0; i < len(expr); i++ {
		switch expr[i] {
		case '"':
			inString = !inString
		case '(':
			if !inString {
				depth++
			}
		case ')':
			if !inString && depth > 0 {
				depth--
			}
		case '.':
			if !inString && depth == 0 {
				parts = append(parts, strings.TrimSpace(expr[start:i]))
				start = i + 1
			}
		}
	}
	if tail := strings.TrimSpace(expr[start:]); tail != "" {
		parts = append(parts, tail)
	}
	return parts
}

func firstStringArgument(args string) string {
	start := strings.Index(args, `"`)
	if start < 0 {
		return ""
	}
	var b strings.Builder
	for i := start + 1; i < len(args); i++ {
		if args[i] != '"' {
			b.WriteByte(args[i])
			continue
		}
		if i+1 < len(args) && args[i+1] == '"' {
			b.WriteByte('"')
			i++
			continue
		}
		return b.String()
	}
	return ""
}

func typeHover(typ vbadb.TypeInfo, source string) string {
	var b strings.Builder
	b.WriteString("```vb\n")
	b.WriteString(typ.Name)
	if typ.Kind != "" {
		b.WriteString(" As ")
		b.WriteString(typ.Kind)
	}
	b.WriteString("\n```")
	if typ.Summary != "" {
		b.WriteString("\n")
		b.WriteString(typ.Summary)
	}
	if source != "" {
		b.WriteString("\n\nSource: ")
		b.WriteString(source)
	}
	if typ.ElementType != "" {
		b.WriteString("\n\nCollection element: `")
		b.WriteString(typ.ElementType)
		b.WriteString("`")
	}
	return b.String()
}

func variableHover(name, typ, source string) string {
	var b strings.Builder
	b.WriteString("```vb\n")
	b.WriteString(name)
	b.WriteString(" As ")
	b.WriteString(typ)
	b.WriteString("\n```")
	if source != "" {
		b.WriteString("\nSource: ")
		b.WriteString(source)
	}
	return b.String()
}

func symbolHover(signature, source string) string {
	var b strings.Builder
	b.WriteString("```vb\n")
	b.WriteString(signature)
	b.WriteString("\n```")
	if source != "" {
		b.WriteString("\nSource: ")
		b.WriteString(source)
	}
	return b.String()
}

func symbolHoverWithDocumentation(signature, source string, doc doccomments.SymbolDocumentation) string {
	hover := symbolHover(signature, source)
	if md := doccomments.Markdown(doc, ""); md != "" {
		hover += "\n\n" + md
	}
	return hover
}

func memberHover(receiverType string, member vbadb.MemberInfo, kind string) string {
	var b strings.Builder
	b.WriteString("```vb\n")
	b.WriteString(memberSignature(receiverType, member, kind))
	b.WriteString("\n```")
	if member.Summary != "" {
		b.WriteString("\n")
		b.WriteString(member.Summary)
	}
	b.WriteString("\n\nSource: built-in ")
	if library, _, ok := strings.Cut(receiverType, "."); ok && library != "" {
		b.WriteString(library)
		b.WriteString(" object model DB")
	} else {
		b.WriteString("VBA/COM type DB")
	}
	return b.String()
}

func memberSignature(receiverType string, member vbadb.MemberInfo, kind string) string {
	var b strings.Builder
	b.WriteString(receiverType)
	b.WriteString(".")
	b.WriteString(member.Name)
	if len(member.Parameters) > 0 {
		b.WriteString("(")
		for i, param := range member.Parameters {
			if i > 0 {
				b.WriteString(", ")
			}
			if param.ParamArray {
				b.WriteString("ParamArray ")
			} else if param.Optional {
				b.WriteString("Optional ")
			}
			b.WriteString(param.Name)
			if param.Type != "" {
				b.WriteString(" As ")
				b.WriteString(param.Type)
			}
		}
		b.WriteString(")")
	}
	if member.ReturnType != "" {
		b.WriteString(" As ")
		b.WriteString(member.ReturnType)
	} else if kind == "method" {
		b.WriteString(" As void")
	}
	return b.String()
}

func symbolSource(sym Symbol) string {
	if isLocalSymbol(sym) {
		return "declaration"
	}
	switch strings.ToLower(sym.Kind) {
	case "sub", "function", "property", "property_get", "property_let", "property_set", "module_variable", "const", "field", "parameter":
		return "declaration"
	case "module", "class":
		return "project symbol"
	default:
		return ""
	}
}

func parametersWithDocumentation(params []Parameter, doc doccomments.SymbolDocumentation) []Parameter {
	if len(params) == 0 || len(doc.Parameters) == 0 {
		return params
	}
	out := make([]Parameter, len(params))
	copy(out, params)
	for i := range out {
		for name, text := range doc.Parameters {
			if strings.EqualFold(name, out[i].Name) {
				out[i].Documentation = strings.TrimSpace(text)
				break
			}
		}
	}
	return out
}

func procedureFromSymbol(sym Symbol) doccomments.Procedure {
	params := make([]doccomments.Parameter, 0, len(sym.Parameters))
	for _, param := range sym.Parameters {
		params = append(params, doccomments.Parameter{Name: param.Name, Type: param.Type, Optional: param.Optional})
	}
	return doccomments.Procedure{Name: sym.Name, Kind: sym.Kind, Parameters: params, ReturnType: sym.ReturnType}
}

func documentationSnippetSymbol(sym Symbol) bool {
	switch strings.ToLower(sym.Kind) {
	case "sub", "function", "property_get", "property_let", "property_set":
		return true
	default:
		return false
	}
}

func documentationValidSymbol(sym Symbol) bool {
	return documentationSnippetSymbol(sym)
}

func rangeIntersects(a, b Range) bool {
	return comparePosition(a.Start, b.End) <= 0 && comparePosition(b.Start, a.End) <= 0
}

func constantHover(c vbadb.ConstantInfo) string {
	var b strings.Builder
	b.WriteString("```vb\nConst ")
	b.WriteString(c.Name)
	if c.Type != "" {
		b.WriteString(" As ")
		b.WriteString(c.Type)
	}
	if c.Value != "" {
		b.WriteString(" = ")
		b.WriteString(c.Value)
	}
	b.WriteString("\n```")
	if c.EnumGroup != "" {
		b.WriteString("\n")
		b.WriteString(c.EnumGroup)
	}
	if c.Summary != "" {
		b.WriteString("\n")
		b.WriteString(c.Summary)
	}
	return b.String()
}

func isIdentRune(r rune) bool {
	return r == '_' || r == '$' || r == '%' || r == '&' || r == '!' || r == '#' || r == '@' || r == '^' ||
		r >= '0' && r <= '9' || r >= 'A' && r <= 'Z' || r >= 'a' && r <= 'z'
}

func isIdentStartRune(r rune) bool {
	return r == '_' || r >= 'A' && r <= 'Z' || r >= 'a' && r <= 'z'
}

func isExprRune(r rune) bool {
	return isIdentRune(r) || r == '.' || r == '(' || r == ')' || r == '"' || r == ',' || r == ' '
}

func firstRune(s string) (rune, int) {
	return utf8.DecodeRuneInString(s)
}

func lastRune(s string) (rune, int) {
	return utf8.DecodeLastRuneInString(s)
}

func isTestProcedureName(name string) bool {
	name = strings.ToLower(strings.TrimSpace(name))
	return strings.HasPrefix(name, "test") || strings.HasSuffix(name, "_test")
}

func isUserFormEventProcedure(sym Symbol) bool {
	event, kind := procedureir.ClassifyEvent(sym.ModuleKind, sym.Name)
	return event && kind == "userform"
}

func isWorkbookEventProcedure(sym Symbol) bool {
	event, kind := procedureir.ClassifyEvent(sym.ModuleKind, sym.Name)
	return event && (kind == "auto" || kind == "workbook" || kind == "worksheet")
}

func moduleNameForDocument(doc Document) string {
	if strings.TrimSpace(doc.Path) == "" {
		return ""
	}
	return strings.TrimSuffix(filepath.Base(doc.Path), filepath.Ext(doc.Path))
}

func qualifiedName(moduleName, name string) string {
	if strings.TrimSpace(moduleName) == "" {
		return name
	}
	return moduleName + "." + name
}

func firstNonEmpty(values ...string) string {
	for _, value := range values {
		if strings.TrimSpace(value) != "" {
			return value
		}
	}
	return ""
}

func DisplayPath(root, path string) string {
	if root != "" {
		if rel, err := filepath.Rel(root, path); err == nil {
			return filepath.ToSlash(rel)
		}
	}
	return filepath.ToSlash(path)
}
