package lint

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"sort"
	"strings"
	"unicode"
	"unicode/utf8"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/gui"
	staticpreflight "github.com/harumiWeb/xlflow/internal/staticanalysis/preflight"
	"github.com/harumiWeb/xlflow/internal/suppression"
	"github.com/harumiWeb/xlflow/internal/typedb"
	vbaast "github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/callgraph"
	"github.com/harumiWeb/xlflow/internal/vba/calls"
	vbacfg "github.com/harumiWeb/xlflow/internal/vba/cfg"
	"github.com/harumiWeb/xlflow/internal/vba/conditional"
	"github.com/harumiWeb/xlflow/internal/vba/constexpr"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/reachability"
	"github.com/harumiWeb/xlflow/internal/vba/symbols"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
	tree_sitter "github.com/tree-sitter/go-tree-sitter"
)

type Issue struct {
	Code             string `json:"code"`
	Severity         string `json:"severity"`
	File             string `json:"file"`
	Line             int    `json:"line"`
	Column           int    `json:"column,omitempty"`
	EndLine          int    `json:"end_line,omitempty"`
	EndColumn        int    `json:"end_column,omitempty"`
	Message          string `json:"message"`
	Kind             string `json:"kind,omitempty"`
	Symbol           string `json:"symbol,omitempty"`
	Suggestion       string `json:"suggestion,omitempty"`
	ParserNode       string `json:"parser_node,omitempty"`
	ParserToken      string `json:"parser_token,omitempty"`
	Context          string `json:"context,omitempty"`
	BlockKind        string `json:"block_kind,omitempty"`
	ExpectedCloser   string `json:"expected_closer,omitempty"`
	OpeningLine      int    `json:"opening_line,omitempty"`
	OpeningColumn    int    `json:"opening_column,omitempty"`
	parserRecoveryOK bool   `json:"-"`
	// diagnosticRange retains the source range used to create an issue even
	// when the public EndLine/EndColumn fields are intentionally omitted for
	// compatibility.  Parser-recovery precedence needs this internal range to
	// distinguish independent defects on one physical (colon-separated) line.
	diagnosticRange vbaast.Range `json:"-"`
}

type Result struct {
	Issues   []Issue
	Warnings []map[string]any
}

// ArgumentCheck takes ownership of the parsed document for this file.
type ArgumentCheck func(context.Context, string, []byte, *vbaast.ParsedDocument, procedureir.DocumentIR) []Issue

type Linter struct {
	// PrepareArgumentChecks connects standalone batch lint to the intel checker.
	// Other consumers already run compile-equivalent diagnostics separately.
	PrepareArgumentChecks func(string, config.Config, typedb.LoadResult, []symbols.FileResult) ArgumentCheck
	argumentCheck         ArgumentCheck
	RootDir               string
	Config                config.Config
	// ModuleKind overrides path-based classification for a caller-owned
	// document (for example, an editor buffer whose project metadata already
	// identified it as a document module). Batch lint leaves this empty and
	// uses the canonical source-root classification from symbols instead.
	ModuleKind string
	// FormControls is supplied by the configured canonical source producer.
	// Nil preserves source-only lint without any implicit filesystem discovery.
	FormControls func(path, source, kind string) userforms.Form
	// ProcedureBoundaryClassifier optionally overrides the evidence-backed
	// procedure terminator compatibility table.  A nil value selects
	// DefaultProcedureBoundaryClassifier. Keeping this hook at the boundary
	// tracker makes parser structure, compiler validity, and style policy
	// independently testable.
	ProcedureBoundaryClassifier ProcedureBoundaryClassifier
	PathFilter                  func(string) bool
	VisibleDeclarations         map[string]bool
	VisibleConstants            map[string]bool
	// ConstantValues carries the immutable, value-bearing subset of the
	// project constant environment. VisibleConstants remains for legacy
	// name-only callers and constant-assignment diagnostics.
	ConstantValues         map[string]constexpr.Value
	localConstantValues    map[string]constexpr.Value
	TypeDeclarations       map[string]int
	ObjectTypeDeclarations map[string]int
	batchIRCache           map[string]batchIRCacheEntry
	// ValueResolver is a caller-owned coherent project/reference snapshot.
	ValueResolver     procedureir.Resolver
	referenceMetadata *typedb.LoadResult
}

type procedureFrame struct {
	Kind     string
	Accessor string
	Name     string
	LineNo   int
}

var (
	procedureKinds = map[string]bool{
		"sub_declaration":               true,
		"function_declaration":          true,
		"property_declaration":          true,
		"property_get_declaration":      true,
		"property_let_declaration":      true,
		"property_set_declaration":      true,
		"declare_statement":             true,
		"declare_sub_statement":         true,
		"declare_function_statement":    true,
		"event_declaration":             true,
		"event_statement":               true,
		"external_sub_declaration":      true,
		"external_function_declaration": true,
	}
)

const (
	vb007DisableHint                   = "If this project intentionally uses dialogs or UserForms, set [lint].forbid_interactive_input = false in xlflow.toml to suppress VB007 for that project. Do this only for genuinely human-only workflows; for dialogs, prefer XlflowUI wrappers with stable dialog ids."
	maxVBAContinuationLines            = 24
	lineContinuationOverflowSuggestion = "Reduce the number of continuations by making constituent lines longer or splitting the work into separate statements."
	parserRecoveryMessage              = "VBA parser recovery detected; inspect the reported source context before pushing to Excel."
	parserRecoverySuggestion           = "The source may be valid VBA that the parser could not fully understand. Review the reported context; do not rewrite valid VBA solely to satisfy parser recovery."
	maxParserRecoveryTokenRunes        = 80
	maxParserRecoveryContextRunes      = 160
	// VB004 recovery limits bound the forward statement scan and the short
	// reset scope that is accepted without an Err.Number probe. The scope
	// count excludes multiline block structure, so nested guard clauses do
	// not make a small bounded probe look broad; it still permits at most two
	// recovery statements plus the reset itself.
	resumeNextScanLimit    = 16
	resumeNextShortScope   = 5
	resumeNextGuardedScope = 3
)

func (l Linter) Run() ([]Issue, error) {
	return l.RunContext(context.Background())
}

// RunContext runs all project lint rules with cooperative cancellation.
func (l Linter) RunContext(ctx context.Context) ([]Issue, error) {
	result, err := l.RunResultContext(ctx)
	if err != nil {
		return nil, err
	}
	return result.Issues, nil
}

func (l Linter) RunResult() (Result, error) {
	return l.RunResultContext(context.Background())
}

// RunResultContext runs all project lint rules with cooperative cancellation.
func (l Linter) RunResultContext(ctx context.Context) (Result, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return Result{}, err
	}
	files, err := l.filesContext(ctx)
	if err != nil {
		return Result{}, err
	}
	references, err := l.loadReferenceMetadata()
	if err != nil {
		return Result{}, err
	}
	l.referenceMetadata = &references
	l.batchIRCache = nil
	if l.PathFilter == nil {
		l.batchIRCache = make(map[string]batchIRCacheEntry, len(files))
	}
	if l.ConstantValues == nil {
		l.ConstantValues = l.projectConstantValuesContext(ctx, files)
	}
	visibleDeclarations := l.VisibleDeclarations
	visibleConstants := l.VisibleConstants
	typeDeclarations := l.TypeDeclarations
	objectTypeDeclarations := l.ObjectTypeDeclarations
	missing := 0
	if visibleDeclarations == nil {
		missing++
	}
	if typeDeclarations == nil {
		missing++
	}
	if objectTypeDeclarations == nil {
		missing++
	}
	var projectConstants map[string]bool
	// This declaration pass covers the exact lint file set, including test
	// modules outside the configured production roots.
	var declarations []symbols.FileResult
	var collect func(symbols.FileResult)
	if l.PrepareArgumentChecks != nil && l.PathFilter == nil {
		collect = func(file symbols.FileResult) { declarations = append(declarations, file) }
	}
	if missing > 0 || visibleConstants == nil || collect != nil {
		projectVisible, projectTypes, projectObjects, constants := l.projectDeclarationsContext(ctx, files, collect)
		projectConstants = constants
		if visibleDeclarations == nil {
			visibleDeclarations = projectVisible
		}
		if typeDeclarations == nil {
			typeDeclarations = projectTypes
		}
		if objectTypeDeclarations == nil {
			objectTypeDeclarations = projectObjects
		}
	}
	if collect != nil && len(declarations) == len(files) {
		l.argumentCheck = l.PrepareArgumentChecks(l.RootDir, l.Config, references, declarations)
	}
	if visibleConstants == nil {
		visibleConstants = projectConstants
	}
	issues := make([]Issue, 0)
	for _, file := range files {
		if err := ctx.Err(); err != nil {
			return Result{}, err
		}
		fileLinter := l
		fileLinter.VisibleDeclarations = visibleDeclarations
		fileLinter.VisibleConstants = visibleConstants
		fileLinter.TypeDeclarations = typeDeclarations
		fileLinter.ObjectTypeDeclarations = objectTypeDeclarations
		fileIssues, err := fileLinter.lintFileContext(ctx, file)
		if err != nil {
			return Result{}, err
		}
		issues = append(issues, fileIssues...)
	}
	if err := ctx.Err(); err != nil {
		return Result{}, err
	}
	uiIssues, err := l.xlflowUIBareDialogIssuesContext(ctx, files)
	if err != nil {
		return Result{}, err
	}
	issues = append(issues, uiIssues...)
	projectIssues, err := l.projectIssuesContext(ctx, files)
	if err != nil {
		return Result{}, err
	}
	issues = append(issues, projectIssues...)
	referenceIssues, formWarnings, referenceErr := l.projectValueReferenceIssues(ctx, files)
	if referenceErr != nil {
		return Result{}, referenceErr
	}
	issues = append(issues, referenceIssues...)
	if err := ctx.Err(); err != nil {
		return Result{}, err
	}
	sortIssues(issues)
	directives, warnings, err := suppression.DirectivesForFilesContext(ctx, l.RootDir, files)
	if err != nil {
		return Result{}, err
	}
	if err := ctx.Err(); err != nil {
		return Result{}, err
	}
	issues, suppressionWarnings := applyInlineSuppressions(issues, directives)
	warnings = append(warnings, formWarnings...)
	warnings = append(warnings, suppressionWarnings...)
	for _, warning := range references.Warnings {
		warnings = append(warnings, map[string]any{"code": "type_db_load_warning", "message": warning})
	}
	for _, entry := range l.batchIRCache {
		if entry.ir.OptionExplicit && !strings.EqualFold(entry.ir.ModuleKind, "standard") && !strings.EqualFold(entry.ir.ModuleKind, "form") {
			warnings = append(warnings, map[string]any{"code": "analysis_capability_unavailable", "capability": "implicit_value_references", "rules": []string{"VB029"}, "message": "expression-reference VB029 coverage is incomplete for implicit class, document and UserForm members"})
			break
		}
	}
	if err := ctx.Err(); err != nil {
		return Result{}, err
	}
	return Result{Issues: issues, Warnings: warnings}, nil
}

func (l Linter) filesContext(ctx context.Context) ([]string, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	// Preserve cooperative cancellation checkpoints for each configured source
	// root even though discovery itself is delegated to the canonical symbols
	// index. This also keeps cancellation timing stable for callers that use a
	// checkpointing context during project finalization.
	for range 4 { // one cancellation checkpoint per configured source root
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	// Keep lint discovery aligned with inspect, the LSP workspace index, and
	// source preflight. In particular this preserves UserForm sidecar
	// eligibility and configured workbook/document roots instead of inferring
	// them from extensions or a second directory walk.
	discovered, err := symbols.DiscoverSourceFiles(symbols.Options{RootDir: l.RootDir, Config: l.Config})
	if err != nil {
		return nil, err
	}
	// Test modules are intentionally linted as part of the project even when
	// they are outside the configured production source roots. Use the same
	// canonical collector for that explicit tree so extension and sidecar
	// handling do not diverge from normal discovery.
	testFiles, testErr := symbols.DiscoverSourceFiles(symbols.Options{RootDir: l.RootDir, Config: l.Config, Path: "tests"})
	if testErr != nil {
		return nil, testErr
	}
	discovered = append(discovered, testFiles...)
	files := make([]string, 0, len(discovered))
	seen := make(map[string]bool, len(discovered))
	for _, file := range discovered {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if l.shouldIncludeFile(file.Path) {
			key := strings.ToLower(filepath.Clean(file.Path))
			if seen[key] {
				continue
			}
			seen[key] = true
			files = append(files, file.Path)
		}
	}
	return files, nil
}

func (l Linter) shouldIncludeFile(path string) bool {
	if l.PathFilter != nil && !l.PathFilter(path) {
		return false
	}
	if !strings.EqualFold(filepath.Ext(path), ".frm") {
		return true
	}
	if !strings.EqualFold(l.Config.UserForm.CodeSource, "sidecar") {
		return true
	}
	formsRoot := l.formsRoot()
	cleanPath := filepath.Clean(path)
	if !strings.HasPrefix(strings.ToLower(cleanPath), strings.ToLower(formsRoot)+strings.ToLower(string(os.PathSeparator))) &&
		!strings.EqualFold(cleanPath, formsRoot) {
		return true
	}
	sidecarPath := filepath.Join(formsRoot, "code", strings.TrimSuffix(filepath.Base(cleanPath), filepath.Ext(cleanPath))+".bas")
	if _, err := os.Stat(sidecarPath); err == nil {
		return false
	}
	return true
}

func (l Linter) lintFileContext(ctx context.Context, path string) ([]Issue, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	source, err := os.ReadFile(path)
	if err != nil {
		return nil, err
	}
	return l.lintSourceContext(ctx, path, source, true)
}

// LintSource runs file-local lint rules against source content supplied by a
// caller such as the LSP, where the editor buffer may not exist on disk yet.
func (l Linter) LintSource(path string, source []byte) ([]Issue, error) {
	return l.LintSourceContext(context.Background(), path, source)
}

// LintSourceContext runs file-local rules with cooperative cancellation.
func (l Linter) LintSourceContext(ctx context.Context, path string, source []byte) ([]Issue, error) {
	return l.lintSourceContext(ctx, path, source, false)
}

// LintParsed runs file-local lint rules against a caller-owned parsed VBA
// document. It does not close doc or retain tree-sitter nodes beyond each read.
func (l Linter) LintParsed(doc *vbaast.ParsedDocument) ([]Issue, error) {
	return l.LintParsedContext(context.Background(), doc)
}

// LintParsedContext runs file-local rules against a caller-owned parse tree.
func (l Linter) LintParsedContext(ctx context.Context, doc *vbaast.ParsedDocument) ([]Issue, error) {
	return l.lintParsedContext(ctx, doc, false, nil)
}

func (l Linter) lintSourceContext(ctx context.Context, path string, source []byte, includeFilesystemRules bool) ([]Issue, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	projectedSource := conditional.Project(source, l.Config.VBA.ConditionalConstants)
	doc, err := vbaast.ParseDocument(path, projectedSource)
	if err != nil {
		return nil, err
	}
	defer doc.Close()
	return l.lintParsedContext(ctx, doc, includeFilesystemRules, source)
}

func (l Linter) lintParsedContext(ctx context.Context, doc *vbaast.ParsedDocument, includeFilesystemRules bool, rawSource []byte) ([]Issue, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	var path string
	var source []byte
	if err := doc.ReadContext(ctx, func(view vbaast.ParsedView) error {
		if err := ctx.Err(); err != nil {
			return err
		}
		path = view.Path
		source = append([]byte(nil), view.Source...)
		return nil
	}); err != nil {
		return nil, err
	}
	issues, err := l.textSafetyIssuesContext(ctx, path, string(source))
	if err != nil {
		return nil, err
	}
	issues = append(issues, l.standardModuleAttributeIssues(path, string(source))...)
	if err := ctx.Err(); err != nil {
		return nil, err
	}

	var sourceSymbols *symbols.FileResult
	if sourceHasOptionExplicit(string(source)) || l.Config.Lint.DetectUnusedLocalVariables {
		file, inspectErr := symbols.InspectParsedContext(ctx, symbols.SourceOptions{
			RootDir:        l.RootDir,
			Path:           path,
			IncludePrivate: true,
			IncludeLabels:  false,
		}, doc)
		if inspectErr == nil {
			sourceSymbols = &file
		}
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	// The procedure IR is also the source of the shared CFG validation facts
	// (VB055-VB058), so build it for every lint invocation. This keeps control
	// flow legality on the same normalized structure as the existing flow
	// rules, rather than introducing a second parser in the diagnostics layer.
	ir, irErr := procedureir.BuildParsedContext(ctx, procedureir.BuildOptions{Path: path, ModuleKind: l.moduleKindForPath(path)}, doc)
	if irErr != nil {
		return nil, irErr
	}
	l.rememberBatchIR(path, source, ir)
	procedureIR := &ir
	l.localConstantValues = constantValuesFromSource(string(source), procedureIR, nil)
	if l.ConstantValues == nil {
		l.ConstantValues = l.localConstantValues
	} else {
		l.ConstantValues = constantValuesFromSource(string(source), procedureIR, l.ConstantValues)
	}
	var numericLiteralRecovery bool
	if err := doc.ReadContext(ctx, func(view vbaast.ParsedView) error {
		numericLiteralRecovery = vbaast.IsNumericLiteralRecovery(view.Root, view.Source)
		lintCtx := astLintContext{
			ctx:    ctx,
			linter: l,
			path:   path,
			source: source,
		}
		lintCtx.lint(view.Root)
		if lintCtx.err != nil {
			return lintCtx.err
		}
		issues = append(issues, lintCtx.issues...)
		issues = append(issues, l.maintainabilityIssues(path, source, view.Root)...)
		// Module-kind findings are compile-equivalent, so parser recovery is
		// insufficient evidence for them. The generic recovery diagnostic (or
		// a more specific syntax rule) remains the safe fallback in that state.
		if !view.HasError && !view.HasMissing {
			moduleIssues, moduleErr := l.moduleKindIssuesContext(ctx, path, source, view.Root)
			if moduleErr != nil {
				return moduleErr
			}
			issues = append(issues, moduleIssues...)
		}
		// Declaration placement/duplicate findings are compile-equivalent and
		// therefore must fail open when the parser has recovered from an
		// incomplete or malformed source buffer.  In that state declaration
		// identity and ordering are not reliable enough for a high-precision
		// diagnostic; the parser recovery issue remains available below.
		if !view.HasError && !view.HasMissing {
			declarationIssues, declarationErr := l.declarationIssuesContext(ctx, path, source, view.Root)
			if declarationErr != nil {
				return declarationErr
			}
			issues = append(issues, declarationIssues...)
		} else if numericLiteralRecovery {
			index := collectDeclarationIndex(ctx, source, view.Root)
			signatureIssues, signatureErr := l.procedureSignatureIssuesContext(ctx, path, source, view.Root, index)
			if signatureErr != nil {
				return signatureErr
			}
			issues = append(issues, signatureIssues...)
		}
		// VB059 is compile-equivalent. Add it before the generic parser-recovery
		// fallback so its precise syntax evidence suppresses a duplicate VB014.
		callSyntaxIssues, callSyntaxErr := l.callSyntaxIssuesFromAST(ctx, path, string(source), view.Root, procedureIR)
		if callSyntaxErr != nil {
			return callSyntaxErr
		}
		issues = append(issues, callSyntaxIssues...)
		// Conditional branch ordering and missing-Then forms are interpreted
		// from the same conservative statement structure used by the parser
		// recovery scanner.  Add them before the generic fallback so a
		// high-confidence VB062 finding owns the overlapping recovery range.
		issues = append(issues, l.conditionalBranchSyntaxIssues(path, string(source))...)
		issues = append(issues, l.openTypeOfSyntaxIssues(path, string(source), view.Root)...)
		// Select/Case ordering is a source-structure fact when the CST is
		// otherwise complete. Keep the helper ahead of the generic fallback so
		// its actionable diagnostic owns the offending Case statement.
		for _, syntax := range selectCaseSyntaxIssues(string(source), view.Root) {
			issue := l.issueAt(path, syntax.Range, syntax.Code, "error", syntax.Message)
			issue.EndLine = syntax.Range.EndLine
			issue.EndColumn = syntax.Range.EndColumn
			issue.Kind = syntax.Kind
			issue.Suggestion = syntax.Suggestion
			issues = append(issues, issue)
		}
		if (shouldReportParseIssue(view.HasError, view.HasMissing, view.Root, issues) && !numericLiteralRecovery) ||
			shouldReportStructuralParseIssue(string(source)) {
			parseIssues := lintCtx.parseIssues(view.Root)
			// Keep the historical single generic parser-recovery fallback for
			// ambiguous CST recovery, but never collapse the independent,
			// source-anchored unmatched-block findings produced above.  The
			// latter can legitimately contain one VB014 per missing closer.
			parserOwnerPresent := hasParserRecoveryOwner(issues)
			if !parserOwnerPresent && len(parseIssues) > 1 && !hasTargetedParserRecovery(parseIssues) {
				parseIssues = parseIssues[:1]
			}
			filteredParseIssues := make([]Issue, 0, len(parseIssues))
			for _, parseIssue := range parseIssues {
				if parseIssue.Code == "VB014" {
					problem := parseIssue.diagnosticRange
					// Structural recovery can synthesize a location-less VB014
					// at line 1 when the parser tree has no explicit recovery
					// node. A specific recovery diagnostic already owns that
					// malformed statement; do not add this redundant fallback.
					// A targeted unmatched-block recovery has a concrete block
					// range even when no tree-sitter node could be associated with
					// it. Only the truly location-less generic fallback may be
					// discarded here; otherwise a specific branch finding could
					// hide an unrelated missing End If/Next/End Select diagnostic.
					locationlessGenericRecovery := parseIssue.ParserNode == "" && parseIssue.BlockKind == "" && parseIssue.ExpectedCloser == ""
					if (problem.StartLine == 0 || locationlessGenericRecovery) && hasSpecificRecoveryDiagnostic(issues) {
						continue
					}
					if problem.StartLine == 0 {
						problem = vbaast.Range{StartLine: parseIssue.Line, StartColumn: parseIssue.Column, EndLine: parseIssue.EndLine, EndColumn: parseIssue.EndColumn}
					}
					if parserRecoverySuppressed(problem, issues) {
						continue
					}
				}
				filteredParseIssues = append(filteredParseIssues, parseIssue)
			}
			issues = append(issues, filteredParseIssues...)
		}
		flowIssues, flowErr := l.flowIssuesContext(ctx, path, string(source), view.Root, procedureIR)
		if flowErr != nil {
			return flowErr
		}
		issues = append(issues, flowIssues...)
		nameIssues, nameErr := l.procedureNameConstantIssuesContext(ctx, path, view.Root, source)
		if nameErr != nil {
			return nameErr
		}
		issues = append(issues, nameIssues...)
		if sourceSymbols != nil {
			undeclared, undeclaredErr := l.undeclaredVariableIssuesContext(ctx, path, string(source), view.Root, *sourceSymbols)
			if undeclaredErr != nil {
				return undeclaredErr
			}
			issues = append(issues, undeclared...)
			unused, unusedErr := l.unusedLocalVariableIssuesContext(ctx, path, string(source), *sourceSymbols)
			if unusedErr != nil {
				return unusedErr
			}
			issues = append(issues, unused...)
		}
		valueIssues, valueErr := l.valueReferenceIssues(ctx, path, ir, l.ValueResolver)
		if valueErr != nil {
			return valueErr
		}
		issues = append(issues, valueIssues...)
		return nil
	}); err != nil {
		return nil, err
	}

	if includeFilesystemRules && l.Config.Lint.ForbidInteractiveInput {
		boundaries, err := gui.Analyzer{RootDir: l.RootDir, Config: l.Config}.AnalyzeFile(path)
		if err != nil {
			return nil, err
		}
		for _, boundary := range boundaries {
			issues = append(issues, Issue{
				Code:       "VB007",
				Severity:   "warning",
				File:       boundary.File,
				Line:       boundary.Line,
				Message:    boundary.Message + " " + boundary.Suggestion + " " + vb007DisableHint,
				Kind:       boundary.Kind,
				Symbol:     boundary.Symbol,
				Suggestion: boundary.Suggestion,
			})
		}
	}
	// A recognized numeric default can be safe for diagnostics even though
	// its recovered IR must never enter the reusable batch cache.
	if includeFilesystemRules && l.argumentCheck != nil && (numericLiteralRecovery || (!ir.Parse.HasError && !ir.Parse.HasMissing)) {
		issues = append(issues, l.argumentCheck(ctx, path, rawSource, doc, ir)...)
	}
	if !includeFilesystemRules {
		directives, _ := suppression.DirectivesForSource(l.RootDir, path, string(source))
		issues, _ = applyInlineSuppressions(issues, directives)
	}
	return issues, nil
}

func hasSpecificRecoveryDiagnostic(issues []Issue) bool {
	for _, issue := range issues {
		if policy, ok := parserRecoveryPolicies[issue.Code]; ok && policy.suppressLocationless {
			return true
		}
	}
	return false
}

func hasParserRecoveryOwner(issues []Issue) bool {
	for _, issue := range issues {
		if ownsParserRecovery(issue) {
			return true
		}
	}
	return false
}

type parserRecoveryPolicy struct {
	overlapsRecovery     bool
	suppressLocationless bool
}

// parserRecoveryPolicies is the single source of truth for syntax findings
// that can own a parser-recovery range.  The issue594 families and the
// evidence-backed VB066 accepted-form style warning suppress a location-less
// structural fallback; older rules already have concrete ranges and must not
// hide an unrelated unmatched-block finding.
var parserRecoveryPolicies = map[string]parserRecoveryPolicy{
	"VB008": {overlapsRecovery: true},
	"VB009": {overlapsRecovery: true},
	"VB010": {overlapsRecovery: true},
	"VB011": {overlapsRecovery: true},
	"VB012": {overlapsRecovery: true},
	"VB013": {overlapsRecovery: true},
	"VB015": {overlapsRecovery: true},
	"VB032": {overlapsRecovery: true},
	"VB059": {overlapsRecovery: true},
	"VB062": {overlapsRecovery: true, suppressLocationless: true},
	"VB063": {overlapsRecovery: true, suppressLocationless: true},
	"VB064": {overlapsRecovery: true, suppressLocationless: true},
	"VB065": {overlapsRecovery: true, suppressLocationless: true},
	// VBE accepts Property Get with End Sub/End Function even though the
	// tree-sitter grammar may recover around the noncanonical closer. VB066
	// owns only that confirmed style range so an accepted source is not made
	// preflight-blocking by a duplicate generic VB014.
	"VB066": {overlapsRecovery: true, suppressLocationless: true},
}

func ownsParserRecovery(issue Issue) bool {
	if issue.Code == "VB005" {
		return issue.parserRecoveryOK
	}
	policy, ok := parserRecoveryPolicies[issue.Code]
	return ok && policy.overlapsRecovery
}

func hasTargetedParserRecovery(issues []Issue) bool {
	for _, issue := range issues {
		if issue.BlockKind != "" || issue.ExpectedCloser != "" {
			return true
		}
	}
	return false
}

func uniqueVisibleConstants(counts map[string]int) map[string]bool {
	constants := make(map[string]bool)
	for name, count := range counts {
		if count == 1 {
			constants[name] = true
		}
	}
	return constants
}

// Keep a recovered declaration visible for shadowing, but do not infer
// arity from a partial parameter list. A recovery elsewhere in this file
// says nothing about this declaration. Use the same projected CST and byte
// ranges as the symbol extractor, before the declaration pass closes it.
func filterRecoveredArgumentSignatures(ctx context.Context, parsed *vbaast.ParsedDocument, file symbols.FileResult) error {
	return parsed.ReadContext(ctx, func(view vbaast.ParsedView) error {
		for i := range file.Symbols {
			sym := &file.Symbols[i]
			if len(sym.Parameters) == 0 {
				continue
			}
			node := view.Root.DescendantForByteRange(uint(sym.StartByte), uint(sym.EndByte))
			if node == nil || int(node.StartByte()) != sym.StartByte || int(node.EndByte()) != sym.EndByte {
				sym.Parameters = nil
				continue
			}
			list := node.ChildByFieldName("parameters")
			if list == nil {
				list = firstNamedChildKind(node, "parameter_list")
			}
			if list == nil || ((list.HasError() || vbaast.HasMissing(list)) && !vbaast.IsNumericLiteralRecovery(list, view.Source)) {
				sym.Parameters = nil
			}
		}
		return ctx.Err()
	})
}

// projectDeclarationsContext parses each project file once and collects all
// declaration maps needed by project-aware lint rules. Keeping these scans
// together avoids reparsing the same tree three times during a normal lint run.
func (l Linter) projectDeclarationsContext(ctx context.Context, files []string, collect func(symbols.FileResult)) (map[string]bool, map[string]int, map[string]int, map[string]bool) {
	visible := make(map[string]bool)
	types := make(map[string]int)
	objects := make(map[string]int)
	constantCounts := make(map[string]int)
	addConstant := func(name string, standard bool) {
		key := canonicalDeclarationKey(name)
		if key != "" && standard {
			constantCounts[key]++
		}
	}
	addQualifiedConstant := func(qualifier, name string) {
		qualifier, name = canonicalDeclarationKey(qualifier), canonicalDeclarationKey(name)
		if qualifier != "" && name != "" {
			constantCounts[qualifier+"."+name]++
		}
	}
	for _, path := range files {
		if err := ctx.Err(); err != nil {
			return visible, types, objects, uniqueVisibleConstants(constantCounts)
		}
		source, err := os.ReadFile(path)
		if err != nil {
			continue
		}
		projectedSource := conditional.Project(source, l.Config.VBA.ConditionalConstants)
		parsed, err := vbaast.ParseDocumentContext(ctx, path, projectedSource)
		if err != nil {
			continue
		}
		file, err := symbols.InspectParsedContext(ctx, symbols.SourceOptions{
			RootDir: l.RootDir, Path: path, ModuleKind: l.moduleKindForPath(path), IncludePrivate: true,
		}, parsed)
		if err == nil && collect != nil && (file.Parse.HasError || file.Parse.HasMissing) {
			err = filterRecoveredArgumentSignatures(ctx, parsed, file)
		}
		parsed.Close()
		if err != nil {
			continue
		}
		if collect != nil {
			collect(file)
		}
		moduleName := file.ModuleName
		if moduleName == "" {
			moduleName = strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
		}
		standardModule := strings.EqualFold(l.moduleKindForPath(path), "standard") || strings.EqualFold(file.ModuleKind, "standard")
		inEnum, enumVisible, enumName := false, false, ""
		for _, line := range strings.Split(strings.ReplaceAll(string(projectedSource), "\r\n", "\n"), "\n") {
			trim := strings.TrimSpace(strings.SplitN(line, "'", 2)[0])
			lower := strings.ToLower(trim)
			if strings.HasPrefix(lower, "enum ") || strings.HasPrefix(lower, "public enum ") || strings.HasPrefix(lower, "friend enum ") || strings.HasPrefix(lower, "private enum ") {
				inEnum = true
				enumVisible = strings.HasPrefix(lower, "enum ") || strings.HasPrefix(lower, "public enum ") || strings.HasPrefix(lower, "friend enum ")
				fields := strings.Fields(trim)
				enumName = ""
				for i, field := range fields {
					if strings.EqualFold(field, "enum") && i+1 < len(fields) {
						enumName = fields[i+1]
						break
					}
				}
				continue
			}
			if inEnum && strings.HasPrefix(lower, "end enum") {
				inEnum, enumVisible, enumName = false, false, ""
				continue
			}
			if inEnum {
				if enumVisible && len(strings.Fields(trim)) > 0 {
					name := strings.Fields(strings.SplitN(trim, "=", 2)[0])[0]
					addConstant(name, standardModule)
					addQualifiedConstant(enumName, name)
				}
				continue
			}
			if name, _, ok := arrayShapeConstLine(trim); ok && (strings.HasPrefix(lower, "public const ") || strings.HasPrefix(lower, "friend const ")) {
				// Public/Friend module constants are project-visible; standard-module
				// filtering is enforced by the symbol resolver for other declarations.
				addConstant(name, true)
				addQualifiedConstant(moduleName, name)
			}
		}
		for _, sym := range file.Symbols {
			if projectVisibleDeclaration(sym, file.ModuleKind) {
				visible[canonicalDeclarationKey(sym.Name)] = true
			}
			if sym.Parent == "" && strings.EqualFold(sym.Kind, "type") {
				types[canonicalDeclarationKey(sym.Name)]++
			}
		}
		if strings.EqualFold(file.ModuleKind, "class") {
			if name := canonicalDeclarationKey(file.ModuleName); name != "" {
				objects[name]++
			}
		}
	}
	if result, err := l.loadReferenceMetadata(); err == nil && result.DB != nil {
		constants := result.DB.AllConstantsList()
		counts := make(map[string]int)
		for _, constant := range constants {
			counts[canonicalDeclarationKey(constant.Name)]++
		}
		for _, constant := range constants {
			name := canonicalDeclarationKey(constant.Name)
			if name != "" && counts[name] == 1 {
				constantCounts[name]++
			}
			if group := canonicalDeclarationKey(constant.EnumGroup); group != "" && name != "" {
				constantCounts[group+"."+name]++
			}
			if library := canonicalDeclarationKey(constant.Library); library != "" && name != "" {
				constantCounts[library+"."+name]++
			}
		}
	}
	return visible, types, objects, uniqueVisibleConstants(constantCounts)
}

func (l Linter) moduleKindForPath(path string) string {
	if kind := strings.ToLower(strings.TrimSpace(l.ModuleKind)); kind != "" {
		return kind
	}
	if file, included, err := symbols.SourceFileForPath(l.RootDir, l.Config, path); err == nil && included && strings.TrimSpace(file.ModuleKind) != "" {
		return file.ModuleKind
	}
	cleanPath := filepath.Clean(path)
	if pathInside(cleanPath, filepath.Join(l.RootDir, l.Config.Src.Workbook)) {
		return "document"
	}
	if pathInside(cleanPath, filepath.Join(l.formsRoot(), "code")) {
		return "form"
	}
	if pathInside(cleanPath, filepath.Join(l.RootDir, l.Config.Src.Classes)) || strings.EqualFold(filepath.Ext(cleanPath), ".cls") {
		return "class"
	}
	if strings.EqualFold(filepath.Ext(cleanPath), ".frm") {
		return "form"
	}
	return "standard"
}

func pathInside(path, root string) bool {
	path = filepath.Clean(path)
	root = filepath.Clean(root)
	if strings.EqualFold(path, root) {
		return true
	}
	separator := string(os.PathSeparator)
	return strings.HasPrefix(strings.ToLower(path), strings.ToLower(root)+separator)
}

func projectVisibleDeclaration(sym symbols.Symbol, moduleKind string) bool {
	if symbols.IsPredeclaredClass(sym) {
		return true
	}
	if sym.Parent != "" || !strings.EqualFold(sym.Visibility, "Public") {
		return false
	}
	if !strings.EqualFold(moduleKind, "standard") && !strings.EqualFold(sym.ModuleKind, "standard") {
		return false
	}
	switch strings.ToLower(sym.Kind) {
	case "module_variable", "const", "type", "enum":
		return true
	default:
		return false
	}
}

func (l Linter) standardModuleAttributeIssues(path string, source string) []Issue {
	if !l.isStandardModulePath(path) || hasVBNameAttribute(source) {
		return nil
	}
	issue := l.issue(path, 1, "VB031", "error", `Standard modules must include Attribute VB_Name = "<ModuleName>". Pull/export the module from Excel or add the exported module attribute before push.`)
	issue.Kind = "missing_module_attribute"
	issue.Symbol = "VB_Name"
	issue.Suggestion = `Add Attribute VB_Name = "` + strings.TrimSuffix(filepath.Base(path), filepath.Ext(path)) + `".`
	return []Issue{issue}
}

func (l Linter) formsRoot() string {
	root := l.Config.Src.Forms
	if !filepath.IsAbs(root) {
		root = filepath.Join(l.RootDir, root)
	}
	return filepath.Clean(root)
}

func (l Linter) isStandardModulePath(path string) bool {
	if !strings.EqualFold(filepath.Ext(path), ".bas") {
		return false
	}
	if strings.TrimSpace(path) == "" || strings.TrimSpace(l.RootDir) == "" {
		return true
	}
	codeRoot := strings.ToLower(filepath.Join(l.formsRoot(), "code"))
	cleanPath := strings.ToLower(filepath.Clean(path))
	if cleanPath == codeRoot || strings.HasPrefix(cleanPath, codeRoot+strings.ToLower(string(os.PathSeparator))) {
		return false
	}
	workbookRoot := strings.ToLower(filepath.Clean(filepath.Join(l.RootDir, l.Config.Src.Workbook)))
	if cleanPath == workbookRoot || strings.HasPrefix(cleanPath, workbookRoot+strings.ToLower(string(os.PathSeparator))) {
		return false
	}
	return true
}

func hasVBNameAttribute(source string) bool {
	for _, line := range normalizedSourceLines(source) {
		code := strings.TrimSpace(gui.StripComment(line))
		if code == "" {
			continue
		}
		if !strings.HasPrefix(strings.ToLower(code), "attribute") {
			continue
		}
		rest := strings.TrimSpace(code[len("Attribute"):])
		if len(rest) < len("VB_Name") || !strings.EqualFold(rest[:len("VB_Name")], "VB_Name") {
			continue
		}
		rest = strings.TrimSpace(rest[len("VB_Name"):])
		if !strings.HasPrefix(rest, "=") {
			continue
		}
		value := strings.TrimSpace(rest[1:])
		if len(value) < 2 || value[0] != '"' {
			continue
		}
		return strings.Index(value[1:], `"`) > 0
	}
	return false
}

func (l Linter) textSafetyIssuesContext(ctx context.Context, path string, source string) ([]Issue, error) {
	var issues []Issue
	procedureBoundaries := newProcedureBoundaryTracker(l, path)
	inTypeBlock := false
	var logicalLine strings.Builder
	logicalStartLine := 0
	continuationCount := 0
	lines := strings.Split(strings.ReplaceAll(source, "\r\n", "\n"), "\n")
	for i, line := range lines {
		if i&0xff == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		lineNo := i + 1
		code := gui.StripComment(line)
		detectionCode := maskStringLiterals(code)
		trimmed := strings.TrimSpace(code)
		lower := strings.ToLower(trimmed)
		if logicalLine.Len() == 0 && isConditionalCompilationDirective(lower) {
			procedureBoundaries.processDirective(lineNo, lower)
			continue
		}
		if isTypeEndLine(lower) {
			inTypeBlock = false
		}
		if l.Config.Lint.DetectImplicitVariant && inTypeBlock && looksImplicitTypeField(trimmed) {
			issue := l.issue(path, lineNo, "VB005", "warning", "Declare an explicit type with As <Type>.")
			issue.parserRecoveryOK = true
			issues = append(issues, issue)
		}
		if isTypeStartLine(lower) {
			inTypeBlock = true
		}
		if missingLineContinuationWhitespace(detectionCode) {
			issue := l.issue(path, lineNo, "VB013", "error", "Line-continuation underscore must be preceded by whitespace.")
			if column := missingLineContinuationWhitespaceColumn(detectionCode); column > 0 {
				issue.diagnosticRange = vbaast.Range{StartLine: lineNo, StartColumn: column, EndLine: lineNo, EndColumn: column + 1}
			}
			issues = append(issues, issue)
		}
		if containsTypographicQuote(code) {
			issue := l.issue(path, lineNo, "VB008", "error", "Typographic quote found in VBA source. Use straight double quotes for string delimiters before pushing to Excel.")
			if column, width := firstTypographicQuotePosition(code); column > 0 {
				issue.diagnosticRange = vbaast.Range{StartLine: lineNo, StartColumn: column, EndLine: lineNo, EndColumn: column + width}
			}
			issues = append(issues, issue)
		}
		if containsLikelyCStyleQuoteEscape(code) {
			issue := l.issue(path, lineNo, "VB009", "error", "Likely C-style quote escape found in VBA source. Use doubled quotes, for example \"\"\"\", to represent a quote character.")
			if column := likelyCStyleQuoteEscapePosition(code); column > 0 {
				issue.diagnosticRange = vbaast.Range{StartLine: lineNo, StartColumn: column, EndLine: lineNo, EndColumn: column + 1}
			}
			issues = append(issues, issue)
		}
		if logicalLine.Len() == 0 {
			for _, column := range repeatedQuestionShorthandColumns(detectionCode) {
				issues = append(issues, l.issueAt(path, vbaast.Range{StartLine: lineNo, StartColumn: column}, "VB032", "error", "Repeated ? shorthand is invalid. Use a single ? or Debug.Print."))
			}
		}
		lineForProcedure := detectionCode
		if logicalStartLine == 0 {
			logicalStartLine = lineNo
		}
		if hasValidLineContinuation(detectionCode) {
			continuationCount++
			logicalLine.WriteString(strings.TrimRight(removeLineContinuationMarker(lineForProcedure), " \t"))
			logicalLine.WriteByte(' ')
			continue
		}
		if logicalLine.Len() > 0 {
			logicalLine.WriteString(lineForProcedure)
			lineForProcedure = logicalLine.String()
		}
		if continuationCount > maxVBAContinuationLines {
			issues = append(issues, l.lineContinuationOverflowIssue(path, logicalStartLine, lineForProcedure, continuationCount))
		}
		for _, statement := range splitStatements(lineForProcedure) {
			procedureBoundaries.processStatement(logicalStartLine, statement)
		}
		logicalLine.Reset()
		logicalStartLine = 0
		continuationCount = 0
	}
	if logicalLine.Len() > 0 {
		if continuationCount > maxVBAContinuationLines {
			issues = append(issues, l.lineContinuationOverflowIssue(path, logicalStartLine, logicalLine.String(), continuationCount))
		}
		for _, statement := range splitStatements(logicalLine.String()) {
			procedureBoundaries.processStatement(logicalStartLine, statement)
		}
	}
	issues = append(issues, procedureBoundaries.finish()...)
	return issues, nil
}

func (l Linter) lineContinuationOverflowIssue(path string, lineNo int, logicalLine string, continuationCount int) Issue {
	issue := l.issue(path, lineNo, "VB015", "error", fmt.Sprintf("VBA logical line exceeds the line-continuation limit: uses %d continuation lines; VBA allows at most %d.", continuationCount, maxVBAContinuationLines))
	issue.Kind = "logical_line"
	issue.Suggestion = lineContinuationOverflowSuggestion
	if procedure, ok := procedureStart(logicalLine, lineNo); ok {
		issue.Kind = "procedure_declaration"
		issue.Symbol = procedure.Name
		issue.Message = fmt.Sprintf("Procedure declaration exceeds VBA's line-continuation limit: uses %d continuation lines; VBA allows at most %d.", continuationCount, maxVBAContinuationLines)
		return issue
	}
	if target, ok := procedureCallTarget(logicalLine); ok {
		issue.Kind = "procedure_call"
		issue.Symbol = target
		issue.Message = fmt.Sprintf("Procedure call exceeds VBA's line-continuation limit: uses %d continuation lines; VBA allows at most %d.", continuationCount, maxVBAContinuationLines)
	}
	return issue
}

type astLintContext struct {
	ctx               context.Context
	err               error
	visited           uint64
	linter            Linter
	path              string
	source            []byte
	issues            []Issue
	hasOptionExplicit bool
	withDepth         int
}

func (c *astLintContext) lint(root *tree_sitter.Node) {
	c.visit(root, false, false)
	if c.linter.Config.Lint.RequireOptionExplicit && !c.hasOptionExplicit {
		c.issues = append([]Issue{c.linter.issue(c.path, 1, "VB001", "warning", "Missing Option Explicit.")}, c.issues...)
	}
}

func (c *astLintContext) visit(node *tree_sitter.Node, inProcedure bool, inType bool) {
	if node == nil || c.err != nil {
		return
	}
	c.visited++
	if c.visited&0xff == 0 {
		if err := c.ctx.Err(); err != nil {
			c.err = err
			return
		}
	}
	kind := node.Kind()
	switch kind {
	case "preprocessor_if", "type_preprocessor_if":
		c.visitConditional(node, inProcedure, inType)
		return
	case "preprocessor_else", "preprocessor_elseif", "type_preprocessor_else", "type_preprocessor_elseif":
		if body := node.ChildByFieldName("body"); body != nil {
			c.visit(body, inProcedure, inType)
		}
		return
	case "option_statement":
		if optionExplicitStatement(node, c.source) {
			c.hasOptionExplicit = true
		}
	case "type_declaration":
		inType = true
	case "qualified_member_expression", "implicit_member_expression":
		c.memberAccessIssue(node)
	case "variable_declaration":
		c.variableDeclarationIssues(node, inProcedure, inType)
	}
	if procedureKinds[kind] {
		inProcedure = true
	}
	if kind == "with_statement" {
		c.withDepth++
		defer func() { c.withDepth-- }()
	}
	for i := uint(0); i < node.NamedChildCount(); i++ {
		if c.err != nil {
			return
		}
		c.visit(node.NamedChild(i), inProcedure, inType)
	}
}

func (c *astLintContext) visitConditional(node *tree_sitter.Node, inProcedure bool, inType bool) {
	if known, value := conditionalConstant(node, c.source); known {
		if value {
			if body := node.ChildByFieldName("body"); body != nil {
				c.visit(body, inProcedure, inType)
			}
			return
		}
		c.visitConditionalAlternatives(node, inProcedure, inType)
		return
	}
	if body := node.ChildByFieldName("body"); body != nil {
		c.visit(body, inProcedure, inType)
	}
	c.visitConditionalAlternatives(node, inProcedure, inType)
}

func (c *astLintContext) visitConditionalAlternatives(node *tree_sitter.Node, inProcedure bool, inType bool) {
	for i := uint(0); i < node.NamedChildCount(); i++ {
		child := node.NamedChild(i)
		if child == nil {
			continue
		}
		kind := child.Kind()
		if strings.Contains(kind, "elseif") {
			if known, value := conditionalConstant(child, c.source); known {
				if !value {
					continue
				}
				if body := child.ChildByFieldName("body"); body != nil {
					c.visit(body, inProcedure, inType)
				}
				return
			}
		} else if !strings.Contains(kind, "else") {
			continue
		}
		if body := child.ChildByFieldName("body"); body != nil {
			c.visit(body, inProcedure, inType)
		}
	}
}

func (c *astLintContext) memberAccessIssue(node *tree_sitter.Node) {
	member := childByFieldNameAny(node, "member", "property")
	if member == nil {
		return
	}
	name := cleanIdentifier(member.Utf8Text(c.source))
	switch {
	case c.linter.Config.Lint.ForbidSelect && strings.EqualFold(name, "Select"):
		c.issues = append(c.issues, c.linter.issueAt(c.path, vbaast.NodeRange(member), "VB002", "warning", "Avoid Select. Use direct object references instead."))
	case c.linter.Config.Lint.ForbidActivate && strings.EqualFold(name, "Activate"):
		c.issues = append(c.issues, c.linter.issueAt(c.path, vbaast.NodeRange(member), "VB003", "warning", "Avoid Activate. Use direct object references instead."))
	}
	if c.linter.Config.Lint.DetectNestedWithAmbiguity && node.Kind() == "implicit_member_expression" && c.withDepth >= 2 && isExcelObjectAccessName(name) {
		issue := c.linter.issueAt(c.path, vbaast.NodeRange(member), "VB027", "warning", "Avoid implicit Excel members inside nested With blocks; qualify the target explicitly.")
		issue.Symbol = "." + name
		c.issues = append(c.issues, issue)
	}
}

func (c *astLintContext) variableDeclarationIssues(node *tree_sitter.Node, inProcedure bool, inType bool) {
	if node.HasError() || node.IsError() || node.IsMissing() {
		return
	}
	if c.linter.Config.Lint.ForbidPublicModuleFields && !inProcedure && !inType && strings.EqualFold(visibilityText(node, c.source), "Public") {
		c.issues = append(c.issues, c.linter.issueAt(c.path, vbaast.NodeRange(node), "VB006", "warning", "Avoid Public module variables; pass state explicitly."))
	}
	if c.linter.Config.Lint.DetectMultipleDeclaratorClarity {
		declarators, typed := 0, 0
		for i := uint(0); i < node.NamedChildCount(); i++ {
			child := node.NamedChild(i)
			if child == nil || child.Kind() != "variable_declarator" {
				continue
			}
			declarators++
			if typeText(child, c.source) != "" {
				typed++
			}
		}
		if declarators > 1 && typed > 0 && typed < declarators {
			c.issues = append(c.issues, c.linter.issueAt(c.path, vbaast.NodeRange(node), "VB019", "warning", "In VBA, each declarator needs its own As <Type>; only explicitly typed names receive that type."))
		}
	}
	if !c.linter.Config.Lint.DetectImplicitVariant {
		return
	}
	for i := uint(0); i < node.NamedChildCount(); i++ {
		child := node.NamedChild(i)
		if child == nil || child.Kind() != "variable_declarator" || typeText(child, c.source) != "" {
			continue
		}
		c.issues = append(c.issues, c.linter.issueAt(c.path, vbaast.NodeRange(child), "VB005", "warning", "Declare an explicit type with As <Type>."))
	}
}

func (c *astLintContext) parseIssues(root *tree_sitter.Node) []Issue {
	if blocks, reliable := unmatchedBlockCandidates(string(c.source)); reliable && len(blocks) > 0 {
		blockDetails := parserRecoveryDetailsForBlocks(parserRecoveryDetailsFor(root, c.source), blocks)
		issues := make([]Issue, 0, len(blocks))
		for index, block := range blocks {
			issue := c.linter.issueAt(c.path, vbaast.Range{StartLine: block.expectedLine, StartColumn: block.expectedColumn}, "VB014", "error", fmt.Sprintf("Possible missing '%s' for %s block opened at line %d.", block.expectedCloser, block.label, block.openingLine))
			issue.Kind = "parser_recovery"
			issue.Suggestion = fmt.Sprintf("Insert '%s' before line %d, then run xlflow lint again.", block.expectedCloser, block.expectedLine)
			if blockDetail := blockDetails[index]; blockDetail.node != "" {
				issue.ParserNode = blockDetail.node
				issue.ParserToken = blockDetail.token
				issue.Context = blockDetail.context
			}
			issue.BlockKind = block.kind
			issue.ExpectedCloser = block.expectedCloser
			issue.OpeningLine = block.openingLine
			issue.OpeningColumn = block.openingColumn
			issues = append(issues, issue)
		}
		return issues
	}
	details := parserRecoveryDetailsFor(root, c.source)
	if len(details) == 0 {
		return []Issue{c.genericParseIssue(parserRecoveryDetail{})}
	}
	issues := make([]Issue, 0, len(details))
	for _, detail := range details {
		issues = append(issues, c.genericParseIssue(detail))
	}
	return issues
}

func (c *astLintContext) genericParseIssue(detail parserRecoveryDetail) Issue {
	issue := c.linter.issueAt(c.path, detail.rangeAt(), "VB014", "error", parserRecoveryMessage)
	issue.Kind = "parser_recovery"
	issue.Suggestion = parserRecoverySuggestion
	issue.ParserNode = detail.node
	issue.ParserToken = detail.token
	issue.Context = detail.context
	return issue
}

func (l Linter) flowIssuesContext(ctx context.Context, path string, source string, root *tree_sitter.Node, ir *procedureir.DocumentIR) ([]Issue, error) {
	cfg := l.Config.Lint
	if !cfg.DetectConfusingCallSyntax &&
		!cfg.DetectForEachControlType &&
		!cfg.DetectDangerousResume &&
		!cfg.ForbidOnErrorResumeNext && ir == nil {
		return nil, nil
	}
	var issues []Issue
	if ir != nil {
		controlFlow, err := vbacfg.BuildDocumentContext(ctx, *ir)
		if err != nil {
			return nil, err
		}
		for _, diagnostic := range vbacfg.ValidationDiagnostics(controlFlow) {
			issue := l.issueAt(path, diagnostic.Range, diagnostic.Code, diagnostic.Severity, diagnostic.Message)
			issue.EndLine = diagnostic.Range.EndLine
			issue.EndColumn = diagnostic.Range.EndColumn
			issues = append(issues, issue)
		}
	}
	if cfg.ForbidOnErrorResumeNext {
		if ir == nil {
			return nil, fmt.Errorf("VB004 requires procedure IR")
		}
		onErrorIssues, err := l.onErrorIssuesFromProcedureIR(ctx, path, *ir)
		if err != nil {
			return nil, err
		}
		issues = append(issues, onErrorIssues...)
	}
	if cfg.DetectDangerousResume {
		dangerousResumeIssues, err := l.dangerousResumeIssuesFromAST(ctx, path, source, root)
		if err != nil {
			return nil, err
		}
		issues = append(issues, dangerousResumeIssues...)
	}
	if cfg.DetectConfusingCallSyntax {
		confusingCallIssues, err := l.confusingCallIssuesFromAST(ctx, path, source, root)
		if err != nil {
			return nil, err
		}
		issues = append(issues, confusingCallIssues...)
	}
	if cfg.DetectForEachControlType {
		if ir == nil {
			return nil, fmt.Errorf("VB023 requires procedure IR")
		}
		forEachIssues, err := l.forEachIssuesFromProcedureIR(ctx, path, *ir)
		if err != nil {
			return nil, err
		}
		issues = append(issues, forEachIssues...)
	}
	issues = append(issues, l.arrayShapeIssues(path, source, ir)...)
	return issues, ctx.Err()
}

func (l Linter) undeclaredVariableIssuesContext(ctx context.Context, path string, source string, root *tree_sitter.Node, file symbols.FileResult) ([]Issue, error) {
	if !sourceHasOptionExplicit(source) {
		return nil, nil
	}
	scope := declarationScopeFromSymbols(file.Symbols)
	lines := normalizedSourceLines(source)
	scope.addTextDeclarations(lines, sourceProceduresFromAST(root, []byte(source)))
	return l.undeclaredVariableIssuesFromScopeContext(ctx, path, lines, scope)
}

func (l Linter) undeclaredVariableIssuesFromScopeContext(ctx context.Context, path string, lines []string, scope declarationScope) ([]Issue, error) {
	var issues []Issue
	visible := make(map[string]bool, len(l.VisibleDeclarations))
	for name := range l.VisibleDeclarations {
		visible[canonicalDeclarationKey(name)] = true
	}
	for procIndex, proc := range scope.procedures {
		if procIndex&0x1f == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		procKey := canonicalDeclarationKey(proc.Name)
		local := scope.local[procKey]
		for i := proc.StartLine - 1; i < proc.EndLine && i < len(lines); i++ {
			if i&0xff == 0 {
				if err := ctx.Err(); err != nil {
					return nil, err
				}
			}
			lineNo := i + 1
			code := maskStringLiterals(gui.StripComment(lines[i]))
			for _, statement := range splitStatements(code) {
				name, hadParens, ok := undeclaredAssignmentTarget(statement)
				if !ok {
					continue
				}
				key := canonicalDeclarationKey(name)
				if isBuiltinAssignmentTarget(key) {
					continue
				}
				declared := scope.module[key] || local[key] || visible[key] || key == procKey
				if hadParens && !declared {
					continue
				}
				if declared {
					continue
				}
				if l.ValueResolver != nil {
					resolve := l.ValueResolver.ResolveSymbol
					if targets, ok := l.ValueResolver.(interface {
						ResolveAssignmentTarget(procedureir.SymbolReference) procedureir.SymbolResolution
					}); ok {
						resolve = targets.ResolveAssignmentTarget
					}
					resolved := resolve(procedureir.SymbolReference{Name: name, Module: proc.Module, Caller: procedureir.ProcedureRef{Name: proc.Name, QualifiedName: proc.Module + "." + proc.Name}})
					if resolved.Status == procedureir.ResolutionMatched || resolved.Status == procedureir.ResolutionExternal || resolved.Status == procedureir.ResolutionBuiltinLike {
						continue
					}
				}
				issue := l.issue(path, lineNo, "VB029", "error", "Variable "+name+" is not declared. Add a Dim/Private/Public declaration or correct the identifier.")
				issue.Symbol = name
				issue.Kind = "undeclared_variable"
				issue.Column = sourceColumnForName(lines[i], name)
				issue.EndLine = lineNo
				issue.EndColumn = issue.Column + len(name)
				issues = append(issues, issue)
			}
		}
	}
	return issues, ctx.Err()
}

type declarationScope struct {
	procedures []symbols.Symbol
	module     map[string]bool
	local      map[string]map[string]bool
}

func declarationScopeFromSymbols(syms []symbols.Symbol) declarationScope {
	scope := declarationScope{
		module: map[string]bool{},
		local:  map[string]map[string]bool{},
	}
	for _, sym := range syms {
		key := canonicalDeclarationKey(sym.Name)
		if key == "" {
			continue
		}
		if procedureSymbolKind(sym.Kind) {
			scope.procedures = append(scope.procedures, sym)
			scope.module[key] = true
			for _, param := range sym.Parameters {
				paramKey := canonicalDeclarationKey(param.Name)
				if paramKey == "" {
					continue
				}
				if scope.local[key] == nil {
					scope.local[key] = map[string]bool{}
				}
				scope.local[key][paramKey] = true
			}
			continue
		}
		if sym.Parent != "" {
			parentKey := canonicalDeclarationKey(sym.Parent)
			if scope.local[parentKey] == nil {
				scope.local[parentKey] = map[string]bool{}
			}
			scope.local[parentKey][key] = true
			continue
		}
		switch sym.Kind {
		case "module", "module_variable", "field", "withevents_field", "const", "type", "enum", "declare", "declare_sub", "declare_function", "implements":
			scope.module[key] = true
		}
	}
	sort.SliceStable(scope.procedures, func(i, j int) bool {
		return scope.procedures[i].StartLine < scope.procedures[j].StartLine
	})
	return scope
}

func (s declarationScope) addTextDeclarations(lines []string, procedures []sourceProcedure) {
	for _, proc := range procedures {
		procKey := canonicalDeclarationKey(proc.Name)
		if procKey == "" {
			continue
		}
		if s.local[procKey] == nil {
			s.local[procKey] = map[string]bool{}
		}
		for name := range procedureDeclarations(lines, proc) {
			s.local[procKey][name] = true
		}
	}
}

func sourceHasOptionExplicit(source string) bool {
	return procedureir.HasOptionExplicit(source)
}

func undeclaredAssignmentTarget(statement string) (string, bool, bool) {
	stmt := strings.TrimSpace(statement)
	if stmt == "" {
		return "", false, false
	}
	lower := strings.ToLower(stmt)
	if skipUndeclaredAssignmentStatement(lower) {
		return "", false, false
	}
	if strings.HasPrefix(lower, "for each ") {
		rest := strings.TrimSpace(stmt[len("for each "):])
		fields := strings.Fields(rest)
		if len(fields) == 0 {
			return "", false, false
		}
		return cleanUndeclaredTarget(fields[0])
	}
	if strings.HasPrefix(lower, "for ") {
		rest := strings.TrimSpace(stmt[len("for "):])
		if before, ok := splitAssignmentLeft(rest); ok {
			return cleanUndeclaredTarget(before)
		}
		return "", false, false
	}
	left, ok := splitAssignmentLeft(stmt)
	if !ok {
		return "", false, false
	}
	left = stripAssignmentModifier(left, "Set")
	left = stripAssignmentModifier(left, "Let")
	if bang := strings.IndexByte(left, '!'); bang >= 0 {
		return cleanUndeclaredTarget(left[:bang])
	}
	if strings.Contains(left, ".") {
		return "", false, false
	}
	return cleanUndeclaredTarget(left)
}

func skipUndeclaredAssignmentStatement(lower string) bool {
	for _, prefix := range []string{
		"if ", "elseif ", "while ", "do ", "loop ", "select ", "case ", "with ",
		"dim ", "static ", "const ", "public ", "private ", "friend ", "sub ",
		"function ", "property ", "end ",
	} {
		if strings.HasPrefix(lower, prefix) {
			return true
		}
	}
	return lower == "else" || strings.HasPrefix(lower, "#")
}

func splitAssignmentLeft(statement string) (string, bool) {
	inString := false
	for i := 0; i < len(statement); i++ {
		switch statement[i] {
		case '"':
			inString = !inString
		case '=':
			if inString || isComparisonEqual(statement, i) {
				continue
			}
			return strings.TrimSpace(statement[:i]), true
		}
	}
	return "", false
}

func isComparisonEqual(statement string, index int) bool {
	prev := byte(0)
	next := byte(0)
	if index > 0 {
		prev = statement[index-1]
	}
	if index+1 < len(statement) {
		next = statement[index+1]
	}
	return prev == '<' || prev == '>' || prev == '=' || next == '='
}

func stripAssignmentModifier(text string, modifier string) string {
	text = strings.TrimSpace(text)
	if len(text) <= len(modifier) || !strings.EqualFold(text[:len(modifier)], modifier) {
		return text
	}
	if text[len(modifier)] != ' ' && text[len(modifier)] != '\t' {
		return text
	}
	return strings.TrimSpace(text[len(modifier):])
}

func cleanUndeclaredTarget(text string) (string, bool, bool) {
	text = strings.TrimSpace(text)
	hadParens := false
	if idx := strings.Index(text, "("); idx >= 0 {
		hadParens = true
		text = strings.TrimSpace(text[:idx])
	}
	if strings.ContainsAny(text, " \t") {
		return "", false, false
	}
	name := cleanIdentifier(text)
	if name == "" || !isBareVBAIdentifier(name) || isStatementKeyword(name) {
		return "", false, false
	}
	return name, hadParens, true
}

func canonicalDeclarationKey(name string) string {
	return strings.ToLower(cleanIdentifier(name))
}

func isBuiltinAssignmentTarget(key string) bool {
	switch key {
	case "err", "me":
		return true
	default:
		return false
	}
}

func isBareVBAIdentifier(name string) bool {
	for index, r := range name {
		if !isVBAIdentifierRune(r) || (index == 0 && unicode.IsDigit(r)) {
			return false
		}
	}
	return name != ""
}

func sourceColumnForName(line string, name string) int {
	idx := strings.Index(strings.ToLower(line), strings.ToLower(name))
	if idx < 0 {
		return 0
	}
	return idx + 1
}

type sourceProcedure struct {
	Kind      string
	Name      string
	StartLine int
	EndLine   int
}

type sourceDeclaration struct {
	Name string
	Type string
	Line int
}

func sourceProceduresFromAST(root *tree_sitter.Node, source []byte) []sourceProcedure {
	var procedures []sourceProcedure
	collectSourceProcedures(root, source, &procedures)
	sort.SliceStable(procedures, func(i, j int) bool {
		return procedures[i].StartLine < procedures[j].StartLine
	})
	return procedures
}

func collectSourceProcedures(node *tree_sitter.Node, source []byte, procedures *[]sourceProcedure) {
	if node == nil {
		return
	}
	switch node.Kind() {
	case "sub_declaration", "function_declaration", "property_declaration", "property_get_declaration", "property_let_declaration", "property_set_declaration":
		r := vbaast.NodeRange(node)
		kind := "Sub"
		if strings.Contains(node.Kind(), "function") {
			kind = "Function"
		} else if strings.Contains(node.Kind(), "property") {
			kind = "Property"
		}
		*procedures = append(*procedures, sourceProcedure{
			Kind:      kind,
			Name:      nodeProcedureName(node, source),
			StartLine: r.StartLine,
			EndLine:   r.EndLine,
		})
		return
	}
	for i := uint(0); i < node.NamedChildCount(); i++ {
		collectSourceProcedures(node.NamedChild(i), source, procedures)
	}
}

func nodeProcedureName(node *tree_sitter.Node, source []byte) string {
	if name := node.ChildByFieldName("name"); name != nil {
		return cleanIdentifier(name.Utf8Text(source))
	}
	if name := firstNamedChildKind(node, "identifier"); name != nil {
		return cleanIdentifier(name.Utf8Text(source))
	}
	return ""
}

func procedureDeclarations(lines []string, proc sourceProcedure) map[string]sourceDeclaration {
	decls := map[string]sourceDeclaration{}
	for i := proc.StartLine - 1; i < proc.EndLine && i < len(lines); i++ {
		lineNo := i + 1
		stmt := normalizedCodeLine(lines[i])
		lower := strings.ToLower(stmt)
		if strings.HasPrefix(lower, "dim ") || strings.HasPrefix(lower, "static ") {
			declText := strings.TrimSpace(stmt)
			if strings.HasPrefix(lower, "static ") {
				declText = strings.TrimSpace(declText[len("static "):])
			}
			if strings.HasPrefix(strings.ToLower(declText), "dim ") {
				declText = strings.TrimSpace(declText[len("dim "):])
			}
			for _, part := range strings.Split(declText, ",") {
				name, typ := declarationNameAndType(part)
				if name != "" {
					decls[strings.ToLower(name)] = sourceDeclaration{Name: name, Type: typ, Line: lineNo}
				}
			}
		}
	}
	return decls
}

func declarationNameAndType(text string) (string, string) {
	text = strings.TrimSpace(text)
	if text == "" {
		return "", ""
	}
	lower := strings.ToLower(text)
	namePart := text
	typ := ""
	if idx := strings.Index(lower, " as "); idx >= 0 {
		namePart = strings.TrimSpace(text[:idx])
		typ = strings.TrimSpace(text[idx+4:])
	}
	namePart = strings.TrimSpace(strings.TrimLeft(namePart, "()"))
	nameFields := strings.FieldsFunc(namePart, func(r rune) bool {
		return !isVBAIdentifierRune(r)
	})
	if len(nameFields) == 0 {
		return "", typ
	}
	return cleanIdentifier(nameFields[0]), typ
}

func (l Linter) confusingCallIssuesFromAST(ctx context.Context, path, source string, root *tree_sitter.Node) ([]Issue, error) {
	var issues []Issue
	sourceBytes := []byte(source)
	var visit func(*tree_sitter.Node, bool) error
	visit = func(node *tree_sitter.Node, inProcedure bool) error {
		if node == nil {
			return nil
		}
		if err := ctx.Err(); err != nil {
			return err
		}
		inProcedure = inProcedure || isProcedureDeclarationKind(node.Kind())
		if inProcedure && node.Kind() == "call_statement" && !node.IsError() && !node.IsMissing() {
			name, ok := confusingParenthesizedCall(normalizedCodeLine(node.Utf8Text(sourceBytes)))
			if ok {
				rng := vbaast.NodeRange(node)
				issue := l.issue(path, rng.StartLine, "VB022", "warning", "Avoid ambiguous parenthesized call syntax; use Call "+name+"(...) or pass arguments without parentheses.")
				issue.Symbol = name
				issues = append(issues, issue)
			}
		}
		for i := uint(0); i < node.NamedChildCount(); i++ {
			if err := visit(node.NamedChild(i), inProcedure); err != nil {
				return err
			}
		}
		return nil
	}
	if err := visit(root, false); err != nil {
		return nil, err
	}
	return issues, nil
}

func confusingParenthesizedCall(stmt string) (string, bool) {
	fields := strings.Fields(stmt)
	if len(fields) < 2 || !strings.HasPrefix(fields[1], "(") {
		return "", false
	}
	if strings.Contains(fields[0], "(") {
		// A token such as Mid$(text, is already a function call. The next
		// parenthesized expression is an argument, not VBA's ambiguous
		// whitespace-separated call syntax.
		return "", false
	}
	name := cleanIdentifier(fields[0])
	if name == "" || !isBareVBAIdentifier(name) || isStatementKeyword(name) || strings.Contains(stmt, "=") || strings.Contains(name, ".") {
		return "", false
	}
	return name, true
}

func (l Linter) onErrorIssuesFromProcedureIR(ctx context.Context, path string, ir procedureir.DocumentIR) ([]Issue, error) {
	var issues []Issue
	for _, proc := range ir.Procedures {
		for index, statement := range proc.Statements {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
			if statement.Recovered || statement.Kind != procedureir.StatementOnError || statement.Control == nil || statement.Control.Transfer != procedureir.TransferOnErrorResumeNext {
				continue
			}
			if hasNarrowResumeNextRecovery(proc.Statements, index) {
				continue
			}
			issues = append(issues, l.issueAt(path, statement.Range, "VB004", "warning", "Avoid On Error Resume Next without a narrow recovery block."))
		}
	}
	return issues, nil
}

func hasNarrowResumeNextRecovery(statements []procedureir.Statement, start int) bool {
	scanned := 0
	scopeStatements := 0
	sawErrNumberCheck := false
	sawLoop := false
	for i := start + 1; i < len(statements) && scanned < resumeNextScanLimit; i++ {
		statement := statements[i]
		if statement.Recovered || strings.TrimSpace(statement.Text) == "" {
			continue
		}
		scanned++
		switch statement.Kind {
		case procedureir.StatementFor, procedureir.StatementForEach, procedureir.StatementDo, procedureir.StatementWhile:
			sawLoop = true
		}
		if !isResumeNextStructuralStatement(statement) {
			scopeStatements++
		}
		if statement.Kind == procedureir.StatementOnError && statement.Control != nil {
			switch statement.Control.Transfer {
			case procedureir.TransferOnErrorDisable, procedureir.TransferOnErrorGoto:
				// Both forms replace Resume Next with an explicit error mode.
				// Keep the existing short-scope and Err.Number probe allowances.
				return sawErrNumberCheck || (!sawLoop && (scanned <= resumeNextShortScope || scopeStatements <= resumeNextGuardedScope))
			}
		}
		if strings.Contains(strings.ToLower(normalizedCodeLine(statement.Text)), "err.number") {
			sawErrNumberCheck = true
		}
	}
	return false
}

func isResumeNextStructuralStatement(statement procedureir.Statement) bool {
	switch statement.Kind {
	case procedureir.StatementIf:
		// A single-line If can contain executable statements in its own Text;
		// only multiline block headers are structural here.
		return statement.SyntaxKind != "single_line_if_statement"
	case procedureir.StatementElseIf, procedureir.StatementElse,
		procedureir.StatementSelect, procedureir.StatementCase, procedureir.StatementWith:
		return true
	default:
		return false
	}
}

func (l Linter) forEachIssuesFromProcedureIR(ctx context.Context, path string, ir procedureir.DocumentIR) ([]Issue, error) {
	var issues []Issue
	for _, proc := range ir.Procedures {
		for _, statement := range proc.Statements {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
			if statement.Kind != procedureir.StatementForEach || statement.Recovered || statement.Target == nil || statement.Target.Recovered {
				continue
			}
			// VBA permits an array element or member expression as the For Each
			// control variable. Only a bare identifier can be checked against a
			// declaration here; unresolved composite targets must remain fail-open.
			if statement.Target.Kind != procedureir.ExpressionIdentifier {
				continue
			}
			name := cleanIdentifier(statement.Target.Text)
			if name == "" {
				continue
			}
			decl, ok := forEachDeclaration(ir, proc, name)
			if !ok {
				issue := l.issue(path, statement.Range.StartLine, "VB023", "warning", "Declare the For Each control variable explicitly as Variant or an object type.")
				issue.Symbol = name
				issues = append(issues, issue)
				continue
			}
			if isObviouslyScalarType(decl.Type) {
				issue := l.issue(path, statement.Range.StartLine, "VB023", "warning", "For Each control variables should be Variant or object-compatible, not "+decl.Type+".")
				issue.Symbol = name
				issues = append(issues, issue)
			}
		}
	}
	return issues, nil
}

func forEachDeclaration(ir procedureir.DocumentIR, proc procedureir.ProcedureIR, name string) (procedureir.Declaration, bool) {
	for _, declaration := range proc.Declarations {
		if strings.EqualFold(cleanIdentifier(declaration.Name), name) {
			return declaration, true
		}
	}
	for _, declaration := range ir.Declarations {
		if strings.EqualFold(cleanIdentifier(declaration.Name), name) {
			return declaration, true
		}
	}
	return procedureir.Declaration{}, false
}

type dangerousResumeEvent struct {
	kind   string
	target string
	rng    vbaast.Range
}

func (l Linter) dangerousResumeIssuesFromAST(ctx context.Context, path, source string, root *tree_sitter.Node) ([]Issue, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	sourceBytes := []byte(source)
	handlerResumeRanges, err := dangerousResumeHandlerResumeRanges(ctx, path, sourceBytes)
	if err != nil {
		if ctxErr := ctx.Err(); ctxErr != nil {
			return nil, ctxErr
		}
		handlerResumeRanges = nil
	}
	var issues []Issue
	err = collectDangerousResumeProcedures(ctx, root, func(proc *tree_sitter.Node) error {
		procedureIssues, err := l.dangerousResumeProcedureIssues(ctx, path, sourceBytes, proc, handlerResumeRanges)
		if err != nil {
			return err
		}
		issues = append(issues, procedureIssues...)
		return nil
	})
	if err != nil {
		return nil, err
	}
	return issues, nil
}

func collectDangerousResumeProcedures(ctx context.Context, node *tree_sitter.Node, visit func(*tree_sitter.Node) error) error {
	var visited uint
	var walk func(*tree_sitter.Node) error
	walk = func(node *tree_sitter.Node) error {
		if node == nil {
			return nil
		}
		visited++
		if visited&0x1f == 0 {
			if err := ctx.Err(); err != nil {
				return err
			}
		}
		if isDangerousResumeProcedure(node.Kind()) {
			return visit(node)
		}
		for i := uint(0); i < node.NamedChildCount(); i++ {
			if err := walk(node.NamedChild(i)); err != nil {
				return err
			}
		}
		return nil
	}
	return walk(node)
}

func isDangerousResumeProcedure(kind string) bool {
	switch kind {
	case "sub_declaration", "function_declaration", "property_declaration",
		"property_get_declaration", "property_let_declaration", "property_set_declaration",
		"conditional_sub_declaration", "conditional_function_declaration", "conditional_property_declaration":
		return true
	default:
		return false
	}
}

func (l Linter) dangerousResumeProcedureIssues(ctx context.Context, path string, source []byte, proc *tree_sitter.Node, handlerResumeRanges map[int]bool) ([]Issue, error) {
	events := make([]dangerousResumeEvent, 0)
	var visited uint
	var walkErr error
	vbaast.Walk(proc, func(node *tree_sitter.Node) bool {
		visited++
		if visited&0x1f == 0 {
			if err := ctx.Err(); err != nil {
				walkErr = err
				return false
			}
		}
		if node == nil || node.IsError() || node.IsMissing() {
			return false
		}
		var event dangerousResumeEvent
		switch node.Kind() {
		case "on_error_statement":
			event = dangerousResumeEvent{kind: "on_error", target: controlTarget(node, source), rng: vbaast.NodeRange(node)}
		case "label_statement":
			event = dangerousResumeEvent{kind: "label", target: labelTarget(node, source), rng: vbaast.NodeRange(node)}
		case "resume_statement":
			event = dangerousResumeEvent{kind: "resume", rng: vbaast.NodeRange(node)}
		case "exit_statement":
			if !isProcedureExitStatement(node, source) {
				return true
			}
			event = dangerousResumeEvent{kind: "exit", rng: vbaast.NodeRange(node)}
		default:
			return true
		}
		events = append(events, event)
		return true
	})
	if walkErr != nil {
		return nil, walkErr
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	sort.SliceStable(events, func(i, j int) bool {
		return events[i].rng.StartByte < events[j].rng.StartByte
	})
	activeHandlerTarget := ""
	deferredHandlerTarget := ""
	deferredHandlerEligible := false
	seenLabel := false
	inHandler := false
	var issues []Issue
	for i, event := range events {
		if i&0x1f == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		switch event.kind {
		case "on_error":
			if event.target == "" || event.target == "0" {
				// Keep the prior target available for an exceptional path that
				// jumps past this reset to a later handler label. A procedure exit
				// or an earlier label marks the cleanup boundary; a direct reset
				// before the first label remains effective.
				if activeHandlerTarget != "" {
					deferredHandlerTarget = activeHandlerTarget
					deferredHandlerEligible = seenLabel
				}
				activeHandlerTarget = ""
			} else {
				activeHandlerTarget = event.target
				deferredHandlerTarget = ""
			}
		case "exit":
			if activeHandlerTarget == "" && deferredHandlerTarget != "" {
				activeHandlerTarget = deferredHandlerTarget
				deferredHandlerTarget = ""
				deferredHandlerEligible = false
			}
		case "label":
			if activeHandlerTarget == "" && deferredHandlerEligible {
				activeHandlerTarget = deferredHandlerTarget
				deferredHandlerTarget = ""
				deferredHandlerEligible = false
			}
			if activeHandlerTarget != "" && strings.EqualFold(event.target, activeHandlerTarget) {
				inHandler = true
			}
			seenLabel = true
		case "resume":
			if !inHandler && !handlerResumeRanges[event.rng.StartByte] {
				issues = append(issues, l.issue(path, event.rng.StartLine, "VB026", "warning", "Use Resume only inside a clear error-handler block."))
			}
		}
	}
	return issues, nil
}

func controlTarget(node *tree_sitter.Node, source []byte) string {
	target := node.ChildByFieldName("target")
	if target == nil {
		return ""
	}
	return cleanIdentifier(strings.TrimSuffix(strings.TrimSpace(target.Utf8Text(source)), ":"))
}

func isProcedureExitStatement(node *tree_sitter.Node, source []byte) bool {
	fields := strings.Fields(node.Utf8Text(source))
	if len(fields) != 2 || !strings.EqualFold(fields[0], "Exit") {
		return false
	}
	switch strings.ToLower(fields[1]) {
	case "sub", "function", "property":
		return true
	default:
		return false
	}
}

func dangerousResumeHandlerResumeRanges(ctx context.Context, path string, source []byte) (map[int]bool, error) {
	ir, err := procedureir.BuildSourceContext(ctx, procedureir.BuildOptions{Path: path}, source)
	if err != nil {
		return nil, err
	}
	graphs, err := vbacfg.BuildDocumentContext(ctx, ir)
	if err != nil {
		return nil, err
	}
	handlerResumes := make(map[int]bool)
	for _, graph := range graphs.Graphs {
		normalSuccessors := make(map[vbacfg.BlockID][]vbacfg.BlockID)
		for _, edge := range graph.Edges {
			if edge.Class == vbacfg.EdgeNormal {
				normalSuccessors[edge.From] = append(normalSuccessors[edge.From], edge.To)
			}
		}
		for _, edge := range graph.Edges {
			if edge.Kind != vbacfg.EdgeError {
				continue
			}
			var addErr error
			handlerResumes, addErr = addHandlerResumeRanges(ctx, graph, edge.To, normalSuccessors, handlerResumes)
			if addErr != nil {
				return nil, addErr
			}
		}
	}
	return handlerResumes, nil
}

func addHandlerResumeRanges(ctx context.Context, graph vbacfg.Graph, handler vbacfg.BlockID, normalSuccessors map[vbacfg.BlockID][]vbacfg.BlockID, out map[int]bool) (map[int]bool, error) {
	seen := map[vbacfg.BlockID]bool{handler: true}
	queue := []vbacfg.BlockID{handler}
	visited := 0
	for len(queue) > 0 {
		visited++
		if visited&0x1f == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		current := queue[0]
		queue = queue[1:]
		block, ok := graphBlockByID(graph, current)
		if ok && block.Statement != nil && block.Statement.Kind == procedureir.StatementResume {
			out[block.Range.StartByte] = true
		}
		for _, next := range normalSuccessors[current] {
			if seen[next] {
				continue
			}
			seen[next] = true
			queue = append(queue, next)
		}
	}
	return out, nil
}

func graphBlockByID(graph vbacfg.Graph, id vbacfg.BlockID) (vbacfg.Block, bool) {
	for _, block := range graph.Blocks {
		if block.ID == id {
			return block, true
		}
	}
	return vbacfg.Block{}, false
}

func labelTarget(node *tree_sitter.Node, source []byte) string {
	label := node.ChildByFieldName("name")
	text := ""
	if label != nil {
		text = label.Utf8Text(source)
	} else {
		text = node.Utf8Text(source)
	}
	return cleanIdentifier(strings.TrimSuffix(strings.TrimSpace(text), ":"))
}

func normalizedSourceLines(source string) []string {
	source = strings.ReplaceAll(source, "\r\n", "\n")
	source = strings.ReplaceAll(source, "\r", "\n")
	return strings.Split(source, "\n")
}

func normalizedCodeLine(line string) string {
	return strings.Join(strings.Fields(maskStringLiterals(gui.StripComment(line))), " ")
}

func isStatementKeyword(name string) bool {
	switch strings.ToLower(name) {
	case "if", "for", "do", "loop", "while", "wend", "select", "case", "with", "set", "let", "call", "return", "resume", "on", "dim", "redim":
		return true
	default:
		return false
	}
}

func isObviouslyScalarType(typ string) bool {
	switch strings.ToLower(cleanIdentifier(typ)) {
	case "byte", "boolean", "integer", "long", "longlong", "longptr", "single", "double", "currency", "decimal", "date", "string":
		return true
	default:
		return false
	}
}

func isExcelObjectAccessName(name string) bool {
	switch strings.ToLower(cleanIdentifier(name)) {
	case "range", "cells", "rows", "columns":
		return true
	default:
		return false
	}
}

type parserRecoveryDetail struct {
	range_  vbaast.Range
	node    string
	token   string
	context string
}

func (d parserRecoveryDetail) rangeAt() vbaast.Range {
	if d.range_.StartLine == 0 {
		return vbaast.Range{StartLine: 1, StartColumn: 1}
	}
	return d.range_
}

func parserRecoveryDetailsFor(root *tree_sitter.Node, source []byte) []parserRecoveryDetail {
	details := make([]parserRecoveryDetail, 0)
	collectParserRecoveryDetails(root, source, &details)
	return details
}

func collectParserRecoveryDetails(node *tree_sitter.Node, source []byte, details *[]parserRecoveryDetail) {
	if node == nil {
		return
	}
	if node.IsError() || node.IsMissing() {
		*details = append(*details, parserRecoveryDetailForNode(node, source))
		return
	}
	for i := uint(0); i < node.ChildCount(); i++ {
		collectParserRecoveryDetails(node.Child(i), source, details)
	}
}

func parserRecoveryDetailForNode(node *tree_sitter.Node, source []byte) parserRecoveryDetail {
	detail := parserRecoveryDetail{range_: vbaast.NodeRange(node)}
	if node.IsMissing() {
		detail.node = "MISSING"
	} else {
		detail.node = "ERROR"
	}
	detail.token = truncateParserRecoveryText(normalizedNodeText(node, source), maxParserRecoveryTokenRunes)
	if detail.token == "" {
		detail.token = node.Kind()
	}
	detail.context = parserRecoveryContext(source, detail.range_.StartLine)
	return detail
}

func parserRecoveryDetailsForBlocks(details []parserRecoveryDetail, blocks []unclosedBlockCandidate) []parserRecoveryDetail {
	associated := make([]parserRecoveryDetail, len(blocks))
	for _, detail := range details {
		line := detail.range_.StartLine
		if line <= 0 {
			continue
		}
		best, bestSpan := -1, 0
		for index, block := range blocks {
			if associated[index].node != "" || line < block.openingLine || line > block.expectedLine {
				continue
			}
			span := block.expectedLine - block.openingLine
			if best < 0 || span < bestSpan {
				best, bestSpan = index, span
			}
		}
		if best >= 0 {
			associated[best] = detail
		}
	}
	return associated
}

func parserRecoveryContext(source []byte, lineNo int) string {
	lines := normalizedSourceLines(string(source))
	if lineNo < 1 || lineNo > len(lines) {
		return ""
	}
	return truncateParserRecoveryText(strings.TrimSpace(lines[lineNo-1]), maxParserRecoveryContextRunes)
}

func truncateParserRecoveryText(text string, maxRunes int) string {
	text = strings.TrimSpace(text)
	if maxRunes <= 0 {
		return ""
	}
	if utf8.RuneCountInString(text) <= maxRunes {
		return text
	}
	if maxRunes == 1 {
		return "…"
	}
	runes := []rune(text)
	return string(runes[:maxRunes-1]) + "…"
}

func PushBlockingIssues(issues []Issue) []Issue {
	blocking, _ := PartitionPreflightIssues(issues, staticpreflight.NewPolicy(nil))
	return blocking
}

func PartitionPreflightIssues(issues []Issue, policy staticpreflight.Policy) (blocking []Issue, allowed []Issue) {
	return staticpreflight.Partition(issues, func(issue Issue) string { return issue.Code }, policy)
}

func (l Linter) xlflowUIBareDialogIssuesContext(ctx context.Context, files []string) ([]Issue, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if !hasXlflowUIModule(files) {
		return nil, nil
	}
	var issues []Issue
	for fileIndex, path := range files {
		if fileIndex&0x1f == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		if strings.EqualFold(filepath.Base(path), "XlflowUI.bas") {
			continue
		}
		source, err := os.ReadFile(path)
		if err != nil {
			continue
		}
		lines := strings.Split(strings.ReplaceAll(string(source), "\r\n", "\n"), "\n")
		for i, line := range lines {
			if i&0xff == 0 {
				if err := ctx.Err(); err != nil {
					return nil, err
				}
			}
			code := maskStringLiterals(gui.StripComment(line))
			for _, statement := range splitStatements(code) {
				for _, symbol := range bareDialogCalls(statement) {
					issue := l.issue(path, i+1, "VB028", "error", "Bare "+symbol+" is not allowed when XlflowUI.bas is present because VBA can bind it to XlflowUI."+symbol+" instead of the built-in dialog. Use XlflowUI."+symbol+" with a stable dialog id, or explicitly call VBA.Interaction."+symbol+" for intentional human-only dialogs.")
					issue.Kind = "xlflowui_name_collision"
					issue.Symbol = symbol
					issue.Suggestion = "Use XlflowUI." + symbol + "(...) for xlflow-managed dialogs, or VBA.Interaction." + symbol + "(...) for intentional native dialogs."
					issues = append(issues, issue)
				}
			}
		}
	}
	return issues, ctx.Err()
}

func hasXlflowUIModule(files []string) bool {
	for _, path := range files {
		if strings.EqualFold(filepath.Base(path), "XlflowUI.bas") {
			return true
		}
	}
	return false
}

func bareDialogCalls(code string) []string {
	var symbols []string
	for _, symbol := range []string{"MsgBox", "InputBox"} {
		if containsBareIdentifierUse(code, symbol) {
			symbols = append(symbols, symbol)
		}
	}
	return symbols
}

func containsBareIdentifierUse(code, symbol string) bool {
	if isDeclarationStatement(code) {
		return false
	}
	lowerCode := strings.ToLower(code)
	lowerSymbol := strings.ToLower(symbol)
	for offset := 0; ; {
		index := strings.Index(lowerCode[offset:], lowerSymbol)
		if index < 0 {
			return false
		}
		index += offset
		end := index + len(symbol)
		if isIdentifierBoundary(code, index-1) && isIdentifierBoundary(code, end) && !isQualifiedIdentifier(code, index) && isCallSiteUse(code, end) {
			return true
		}
		offset = end
	}
}

func isIdentifierBoundary(code string, index int) bool {
	if index < 0 || index >= len(code) {
		return true
	}
	return !isIdentifierChar(code[index])
}

func isQualifiedIdentifier(code string, index int) bool {
	for i := index - 1; i >= 0; i-- {
		switch code[i] {
		case ' ', '\t':
			continue
		case '.':
			return true
		default:
			return false
		}
	}
	return false
}

func isCallSiteUse(code string, end int) bool {
	if isAssignmentTarget(code, end) {
		return false
	}
	for i := end; i < len(code); i++ {
		switch code[i] {
		case ' ', '\t':
			continue
		case '=':
			return false
		default:
			return true
		}
	}
	return false
}

func isAssignmentTarget(code string, end int) bool {
	for i := end; i < len(code); i++ {
		switch code[i] {
		case ' ', '\t':
			continue
		case '=':
			return true
		default:
			return false
		}
	}
	return false
}

func isDeclarationStatement(code string) bool {
	fields := lowerFields(code)
	if len(fields) == 0 {
		return false
	}
	index := 0
	for index < len(fields) {
		switch fields[index] {
		case "public", "private", "friend", "static":
			index++
		default:
			goto afterVisibility
		}
	}
afterVisibility:
	if index >= len(fields) {
		return false
	}
	switch fields[index] {
	case "sub", "function", "property", "declare", "dim", "const", "type", "enum", "event":
		return true
	default:
		return false
	}
}

func (l Linter) projectIssuesContext(ctx context.Context, files []string) ([]Issue, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	var (
		issues []Issue
		result *symbols.Result
		err    error
	)
	if l.PathFilter == nil {
		// Resolution and scope rules consume the same canonical symbol index.
		// Keep one extraction per project run so module identity and parse
		// completeness cannot diverge between the two surfaces.
		result, err = symbols.Inspect(symbols.Options{RootDir: l.RootDir, Config: l.Config, IncludePrivate: true, IncludeLabels: false})
		if err != nil {
			return nil, err
		}
		issues, err = l.resolutionIssuesContextWithResult(ctx, files, result)
		if err != nil {
			return nil, err
		}
	} else {
		issues, err = l.resolutionIssuesContext(ctx, files)
		if err != nil {
			return nil, err
		}
	}
	cfg := l.Config.Lint
	if !cfg.DetectScopeShadowing && !cfg.DetectUnusedPrivateProcedures {
		return issues, nil
	}
	if result == nil {
		result, err = symbols.Inspect(symbols.Options{
			RootDir:        l.RootDir,
			Config:         l.Config,
			IncludePrivate: true,
			IncludeLabels:  false,
		})
		if err != nil {
			return nil, err
		}
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if cfg.DetectScopeShadowing {
		issues = append(issues, l.symbolScopeIssues(result)...)
	}
	if cfg.DetectUnusedPrivateProcedures {
		callResult, err := calls.Inspect(calls.Options{RootDir: l.RootDir, Config: l.Config})
		if err != nil {
			return nil, err
		}
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		unusedIssues, err := l.unusedPrivateProcedureIssues(result, callResult)
		if err != nil {
			return nil, err
		}
		issues = append(issues, unusedIssues...)
	}
	return issues, ctx.Err()
}

// resolutionIssuesContext projects the canonical procedureir resolution
// policy into lint issues.  A filtered lint run cannot prove project-wide
// negatives, so PathFilter deliberately makes this phase fail open.
func (l Linter) resolutionIssuesContext(ctx context.Context, files []string) ([]Issue, error) {
	if l.PathFilter != nil {
		return nil, nil
	}
	result, err := symbols.Inspect(symbols.Options{RootDir: l.RootDir, Config: l.Config, IncludePrivate: true, IncludeLabels: false})
	if err != nil {
		return nil, err
	}
	return l.resolutionIssuesContextWithResult(ctx, files, result)
}

func (l Linter) resolutionIssuesContextWithResult(ctx context.Context, files []string, result *symbols.Result) ([]Issue, error) {
	if result == nil {
		return nil, nil
	}
	// Project-local procedure/event proofs do not require the optional TypeLib
	// database. Keep the project snapshot completeness separate, while marking
	// Enum candidates uncertain when TypeLib coverage is incomplete so VB053 and
	// Enum non-callable claims still fail open.
	complete := result.Summary.ParseErrors == 0 && result.Summary.MissingNodes == 0
	typeDBResult, typeDBErr := l.loadReferenceMetadata()
	typeDBComplete := typeDBErr == nil && typeDBResult.Complete
	resolverSymbols := make([]procedureir.ResolverSymbol, 0)
	for _, file := range result.Files {
		for _, sym := range file.Symbols {
			resolverSymbols = append(resolverSymbols, procedureir.ResolverSymbol{
				Name: sym.Name, Type: sym.ReturnType, Module: sym.Module, ModuleKind: sym.ModuleKind, Kind: sym.Kind,
				Visibility: sym.Visibility, File: sym.File, Line: sym.StartLine, Parent: sym.Parent, IsArray: sym.IsArray,
				IsConst:             procedureir.IsConstKind(sym.Kind),
				ConditionalBranches: append([]procedureir.ConditionalBranch(nil), sym.ConditionalBranches...),
				Recovered:           strings.EqualFold(sym.Kind, "enum_member") && !typeDBComplete,
			})
		}
	}
	if typeDBErr == nil && typeDBResult.DB != nil {
		for _, constant := range typeDBResult.DB.AllConstantsList() {
			if strings.TrimSpace(constant.EnumGroup) == "" {
				continue
			}
			resolverSymbols = append(resolverSymbols, procedureir.ResolverSymbol{
				Name: constant.Name, Parent: constant.EnumGroup, Module: constant.Library,
				ModuleKind: "external", Kind: "enum_member", Visibility: "Public",
				File: "<typelib>" + constant.Library, Recovered: !typeDBComplete,
				IsConst: true, ValueShape: procedureir.ValueShapeScalar,
			})
		}
	}
	type resolutionDocument struct {
		path string
		ir   procedureir.DocumentIR
	}
	documents := make([]resolutionDocument, 0, len(files))
	for _, path := range files {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		source, err := os.ReadFile(path)
		if err != nil {
			return nil, err
		}
		module, kind := moduleForSymbols(result, l.RootDir, path)
		ir, reused := l.reuseBatchIR(path, source, module, kind)
		if !reused {
			ir, err = procedureir.BuildSource(procedureir.BuildOptions{RootDir: l.RootDir, Path: path, ModuleName: module, ModuleKind: kind}, source)
		}
		if err != nil {
			// Any source that cannot be represented in procedure IR makes the
			// project snapshot incomplete. Fail open for every file rather than
			// emitting a partial set of cross-file resolution negatives.
			complete = false
			continue
		}
		if ir.Parse.HasError || ir.Parse.HasMissing {
			complete = false
		}
		documents = append(documents, resolutionDocument{path: path, ir: ir})
	}
	resolver := procedureir.NewResolverWithCompleteness(resolverSymbols, complete)
	issues := make([]Issue, 0)
	for _, document := range documents {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		resolved := procedureir.Resolve(document.ir, resolver)
		for _, diagnostic := range procedureir.Diagnostics(resolved, complete) {
			// procedureir ranges are already one-based (unlike LSP positions).
			issues = append(issues, Issue{Code: diagnostic.Code, Severity: "error", File: displayResolutionPath(l.RootDir, document.path),
				Line: diagnostic.Range.StartLine, Column: diagnostic.Range.StartColumn,
				EndLine: diagnostic.Range.EndLine, EndColumn: diagnostic.Range.EndColumn,
				Message: diagnostic.Message, Suggestion: resolutionSuggestion(diagnostic.Code)})
		}
	}
	return issues, nil
}

// displayResolutionPath keeps project-resolution diagnostics consistent with
// the file-relative paths emitted by the rest of the linter and by corpus
// source mappings. The resolver itself still consumes absolute paths so that
// symbol identity and source loading remain unambiguous.
func displayResolutionPath(root, path string) string {
	rel, err := filepath.Rel(root, path)
	if err != nil {
		return filepath.ToSlash(path)
	}
	return filepath.ToSlash(rel)
}

func moduleForSymbols(result *symbols.Result, root, path string) (string, string) {
	if result == nil {
		return "", ""
	}
	rootAbs, _ := filepath.Abs(root)
	pathAbs := path
	if !filepath.IsAbs(pathAbs) {
		pathAbs = filepath.Join(rootAbs, pathAbs)
	}
	pathAbs, _ = filepath.Abs(pathAbs)
	pathAbs = filepath.Clean(pathAbs)
	rel, _ := filepath.Rel(rootAbs, pathAbs)
	rel = filepath.ToSlash(rel)
	base := strings.ToLower(filepath.Base(pathAbs))
	var baseMatch *symbols.FileResult
	baseAmbiguous := false
	for _, file := range result.Files {
		filePath := file.Path
		if !filepath.IsAbs(filePath) {
			filePath = filepath.Join(rootAbs, filePath)
		}
		filePath, _ = filepath.Abs(filePath)
		filePath = filepath.Clean(filePath)
		fileRel, _ := filepath.Rel(rootAbs, filePath)
		if strings.EqualFold(filepath.ToSlash(fileRel), rel) || strings.EqualFold(filePath, pathAbs) {
			return file.ModuleName, file.ModuleKind
		}
		if strings.ToLower(filepath.Base(filePath)) == base {
			if baseMatch != nil || baseAmbiguous {
				baseMatch = nil // Ambiguous basename; do not guess a module.
				baseAmbiguous = true
			} else {
				candidate := file
				baseMatch = &candidate
			}
		}
	}
	if baseMatch != nil {
		return baseMatch.ModuleName, baseMatch.ModuleKind
	}
	return "", ""
}

func resolutionSuggestion(code string) string {
	if suggestion := procedureir.ResolutionSuggestion(code); suggestion != "" {
		return suggestion
	}
	return "Correct the deterministic compile-time resolution error."
}

func (l Linter) symbolScopeIssues(result *symbols.Result) []Issue {
	if result == nil {
		return nil
	}
	var issues []Issue
	for _, file := range result.Files {
		moduleNames := map[string]symbols.Symbol{}
		procedureNames := map[string]symbols.Symbol{}
		for _, sym := range file.Symbols {
			key := scopeNameKey(sym.Name)
			switch sym.Kind {
			case "module_variable", "field", "withevents_field", "const":
				if sym.Parent == "" && sym.Name != "" {
					moduleNames[key] = sym
				}
			case "sub", "function", "property", "property_get", "property_let", "property_set":
				if sym.Name != "" {
					procedureNames[key] = sym
				}
			}
		}
		sameScope := map[string]map[string]symbols.Symbol{}
		for _, sym := range file.Symbols {
			if sym.Kind != "local_variable" && (sym.Kind != "const" || sym.Parent == "") {
				continue
			}
			if l.Config.Lint.DetectScopeShadowing {
				key := scopeNameKey(sym.Name)
				if shadow, ok := moduleNames[key]; ok {
					issue := l.issueForSymbol(sym, "VB018", "warning", "Local declaration shadows module-level declaration "+shadow.Name+".")
					issue.Symbol = sym.Name
					issues = append(issues, issue)
				} else if shadow, ok := procedureNames[key]; ok {
					issue := l.issueForSymbol(sym, "VB018", "warning", "Local declaration shadows procedure "+shadow.Name+".")
					issue.Symbol = sym.Name
					issues = append(issues, issue)
				}
				scopeKey := sym.File + ":" + sym.Parent
				if sameScope[scopeKey] == nil {
					sameScope[scopeKey] = map[string]symbols.Symbol{}
				}
				if prior, ok := sameScope[scopeKey][key]; ok {
					issue := l.issueForSymbol(sym, "VB018", "warning", "Declaration shadows another declaration in the same procedure at line "+intString(prior.StartLine)+".")
					issue.Symbol = sym.Name
					issues = append(issues, issue)
				} else {
					sameScope[scopeKey][key] = sym
				}
			}
		}
		if l.Config.Lint.DetectScopeShadowing {
			issues = append(issues, l.parameterShadowingIssues(file, moduleNames, procedureNames)...)
		}
	}
	return issues
}

func (l Linter) unusedLocalVariableIssuesContext(ctx context.Context, path, source string, file symbols.FileResult) ([]Issue, error) {
	if !l.Config.Lint.DetectUnusedLocalVariables {
		return nil, nil
	}
	references, err := buildProcedureLocalReferenceIndexContext(ctx, source, file.Symbols, nil)
	if err != nil {
		return nil, err
	}
	var issues []Issue
	for i, sym := range file.Symbols {
		if i&0x3f == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		if sym.Kind != "local_variable" && (sym.Kind != "const" || sym.Parent == "") {
			continue
		}
		if isIgnoredLocalName(sym.Name) {
			continue
		}
		if references[i] {
			continue
		}
		issue := l.issueForSymbol(sym, "VB020", "warning", "Procedure-local variable is declared but never referenced.")
		issue.Symbol = sym.Name
		issues = append(issues, issue)
	}
	return issues, ctx.Err()
}

func (l Linter) parameterShadowingIssues(file symbols.FileResult, moduleNames, procedureNames map[string]symbols.Symbol) []Issue {
	var issues []Issue
	for _, proc := range file.Symbols {
		if !procedureSymbolKind(proc.Kind) {
			continue
		}
		seen := map[string]symbols.Parameter{}
		for _, param := range proc.Parameters {
			key := scopeNameKey(param.Name)
			if key == "" {
				continue
			}
			if shadow, ok := moduleNames[key]; ok {
				issue := l.issueForRel(file.Path, proc.StartLine, proc.StartColumn, "VB018", "warning", "Parameter shadows module-level declaration "+shadow.Name+".")
				issue.Symbol = param.Name
				issues = append(issues, issue)
			} else if shadow, ok := procedureNames[key]; ok && scopeNameKey(shadow.Name) != scopeNameKey(proc.Name) {
				issue := l.issueForRel(file.Path, proc.StartLine, proc.StartColumn, "VB018", "warning", "Parameter shadows procedure "+shadow.Name+".")
				issue.Symbol = param.Name
				issues = append(issues, issue)
			}
			if _, ok := seen[key]; ok {
				issue := l.issueForRel(file.Path, proc.StartLine, proc.StartColumn, "VB018", "warning", "Parameter shadows another parameter in the same procedure.")
				issue.Symbol = param.Name
				issues = append(issues, issue)
			}
			seen[key] = param
		}
	}
	return issues
}

func scopeNameKey(name string) string {
	name = strings.TrimSpace(strings.Trim(name, "[]"))
	return strings.ToLower(strings.TrimRight(name, "$%&#@^!"))
}

func (l Linter) unusedPrivateProcedureIssues(symbolResult *symbols.Result, callResult *calls.Result) ([]Issue, error) {
	if symbolResult == nil {
		return nil, nil
	}
	analysis, err := reachability.Analyze(reachability.Options{
		RootDir: l.RootDir,
		Config:  l.Config,
		Symbols: symbolResult,
		Calls:   callResult,
	})
	if err != nil {
		return nil, err
	}
	unreachable := map[string]bool{}
	for _, node := range analysis.Unreachable {
		unreachable[node.ID.String()] = true
	}
	clusterByNode := map[string]string{}
	for _, cluster := range analysis.Clusters {
		if len(cluster) < 2 {
			continue
		}
		names := make([]string, 0, len(cluster))
		for _, node := range cluster {
			names = append(names, node.ID.QualifiedName)
		}
		context := "Unreachable private call cluster: " + strings.Join(names, ", ")
		clusterByNode[cluster[0].ID.String()] = context
	}
	var issues []Issue
	for _, file := range symbolResult.Files {
		for _, sym := range file.Symbols {
			if !procedureSymbolKind(sym.Kind) || strings.TrimSpace(sym.Name) == "" {
				continue
			}
			key := callgraph.ID{
				Module: sym.Module, QualifiedName: sym.Module + "." + sym.Name,
				Kind: sym.Kind, File: sym.File, Line: sym.StartLine, Column: sym.StartColumn,
			}.String()
			if !unreachable[key] || !analysis.Reportable[key] {
				continue
			}
			issue := l.issueForSymbol(sym, "VB021", "warning", "Procedure is not reachable from any known project root.")
			issue.Symbol = sym.Name
			if context := clusterByNode[key]; context != "" {
				issue.Context = context
			}
			issues = append(issues, issue)
		}
	}
	return issues, nil
}

func (l Linter) issueForSymbol(sym symbols.Symbol, code, severity, message string) Issue {
	return l.issueForRel(sym.File, sym.StartLine, sym.StartColumn, code, severity, message)
}

func (l Linter) issueForRel(file string, line, column int, code, severity, message string) Issue {
	if line == 0 {
		line = 1
	}
	return Issue{
		Code:     code,
		Severity: severity,
		File:     filepath.ToSlash(file),
		Line:     line,
		Column:   column,
		Message:  message,
	}
}

func sortIssues(issues []Issue) {
	sort.SliceStable(issues, func(i, j int) bool {
		a, b := issues[i], issues[j]
		if a.File != b.File {
			return a.File < b.File
		}
		if a.Line != b.Line {
			return a.Line < b.Line
		}
		if a.Column != b.Column {
			return a.Column < b.Column
		}
		return a.Code < b.Code
	})
}

func applyInlineSuppressions(issues []Issue, directives []suppression.Directive) ([]Issue, []map[string]any) {
	diagnostics := make([]suppression.Diagnostic, 0, len(issues))
	for _, issue := range issues {
		diagnostics = append(diagnostics, suppression.Diagnostic{
			Code: issue.Code,
			File: issue.File,
			Line: issue.Line,
		})
	}
	suppressed, warnings := suppression.Apply(diagnostics, directives, suppression.FamilyLint)
	if len(suppressed) == 0 {
		return issues, warnings
	}
	filtered := make([]Issue, 0, len(issues))
	for i, issue := range issues {
		if suppressed[i] {
			continue
		}
		filtered = append(filtered, issue)
	}
	return filtered, warnings
}

func procedureSymbolKind(kind string) bool {
	switch kind {
	case "sub", "function", "property", "property_get", "property_let", "property_set":
		return true
	default:
		return false
	}
}

func isIgnoredLocalName(name string) bool {
	name = strings.ToLower(strings.TrimSpace(name))
	return name == "" || name == "_" || strings.HasPrefix(name, "unused") || strings.HasPrefix(name, "ignore")
}

func isLocalDeclarationStatement(statement string) bool {
	fields := lowerFields(statement)
	if len(fields) == 0 {
		return false
	}
	switch fields[0] {
	case "dim", "static", "const":
		return true
	default:
		return false
	}
}

func isLocalAssignmentTargetOccurrence(code string, index, end int) bool {
	if !isAssignmentTarget(code, end) {
		return false
	}
	prefix := strings.TrimSpace(code[:index])
	if prefix == "" {
		return true
	}
	fields := strings.Fields(prefix)
	if len(fields) == 0 {
		return true
	}
	switch strings.ToLower(fields[len(fields)-1]) {
	case "set", "let", "then", "else":
		return true
	default:
		return false
	}
}

func intString(value int) string {
	if value == 0 {
		return "0"
	}
	digits := []byte{}
	for value > 0 {
		digits = append([]byte{byte('0' + value%10)}, digits...)
		value /= 10
	}
	return string(digits)
}

func shouldReportParseIssue(hasError, hasMissing bool, root *tree_sitter.Node, issues []Issue) bool {
	if !hasError && !hasMissing {
		return false
	}
	problemRanges := parseProblemRanges(root)
	if len(problemRanges) == 0 {
		return true
	}
	for _, problem := range problemRanges {
		if !parserRecoverySuppressed(problem, issues) {
			return true
		}
	}
	return false
}

func parserRecoverySuppressed(problem vbaast.Range, issues []Issue) bool {
	for _, issue := range issues {
		if !ownsParserRecovery(issue) {
			continue
		}
		if issueOverlapsParserRecovery(issue, problem) {
			return true
		}
	}
	return false
}

func parseProblemRanges(root *tree_sitter.Node) []vbaast.Range {
	if root == nil {
		return nil
	}
	ranges := make([]vbaast.Range, 0)
	collectParseProblemRanges(root, &ranges)
	return ranges
}

// collectParseProblemRanges mirrors parserRecoveryDetailsFor's outermost
// recovery-node walk.  A parent ERROR node owns its nested recovery tokens;
// reporting both would make precedence depend on tree-sitter's recovery
// shape rather than on source ranges.
func collectParseProblemRanges(node *tree_sitter.Node, ranges *[]vbaast.Range) {
	if node == nil {
		return
	}
	if node.IsError() || node.IsMissing() {
		*ranges = append(*ranges, vbaast.NodeRange(node))
		return
	}
	for i := uint(0); i < node.ChildCount(); i++ {
		collectParseProblemRanges(node.Child(i), ranges)
	}
}

func issueOverlapsParserRecovery(issue Issue, problem vbaast.Range) bool {
	range_, precise := issueDiagnosticRange(issue)
	if !precise {
		// Preserve the historical line-based behavior for diagnostics that do
		// not expose a source span.  This fallback is intentionally narrow: a
		// finding on a different line cannot suppress this recovery node.
		return issue.Line >= problem.StartLine && issue.Line <= problem.EndLine
	}
	return sourceRangesOverlap(range_, problem)
}

func issueDiagnosticRange(issue Issue) (vbaast.Range, bool) {
	range_ := issue.diagnosticRange
	if range_.StartLine == 0 {
		range_ = vbaast.Range{
			StartLine:   issue.Line,
			StartColumn: issue.Column,
			EndLine:     issue.EndLine,
			EndColumn:   issue.EndColumn,
		}
	} else {
		// A few legacy producers fill EndLine/EndColumn after issueAt.  Merge
		// those public fields when the internal range was initially line-only.
		if range_.StartColumn == 0 && issue.Column > 0 {
			range_.StartColumn = issue.Column
		}
		if range_.EndLine == 0 && issue.EndLine > 0 {
			range_.EndLine = issue.EndLine
		}
		if range_.EndColumn == 0 && issue.EndColumn > 0 {
			range_.EndColumn = issue.EndColumn
		}
	}
	if range_.StartLine == 0 {
		return vbaast.Range{}, false
	}
	// A line-only Issue has no useful span.  Keep the explicit column form as
	// a point range so unrelated colon-separated findings on that line remain
	// distinguishable from the parser recovery location.
	if range_.StartColumn == 0 {
		return range_, false
	}
	if range_.EndLine == 0 {
		range_.EndLine = range_.StartLine
	}
	if range_.EndColumn == 0 {
		range_.EndColumn = range_.StartColumn
	}
	return range_, true
}

func sourceRangesOverlap(a, b vbaast.Range) bool {
	aStart, aEnd := sourceRangeEndpoints(a)
	bStart, bEnd := sourceRangeEndpoints(b)
	aPoint := sourcePositionEqual(aStart, aEnd)
	bPoint := sourcePositionEqual(bStart, bEnd)
	if aPoint && bPoint {
		return sourcePositionEqual(aStart, bStart)
	}
	if aPoint {
		// Issue ranges are source spans and therefore half-open.  A point at
		// the parser span's end is the first position after that syntax and
		// must remain independent from it.
		return (sourcePositionEqual(aStart, bStart) || sourcePositionBefore(bStart, aStart)) && sourcePositionBefore(aStart, bEnd)
	}
	if bPoint {
		return sourcePositionBetweenInclusive(bStart, aStart, aEnd)
	}
	return sourcePositionBefore(aStart, bEnd) && sourcePositionBefore(bStart, aEnd)
}

func sourceRangeEndpoints(r vbaast.Range) (start, end sourcePosition) {
	start = sourcePosition{line: r.StartLine, column: r.StartColumn}
	end = sourcePosition{line: r.EndLine, column: r.EndColumn}
	if end.line == 0 {
		end.line = start.line
	}
	if end.column == 0 {
		end.column = start.column
	}
	return start, end
}

type sourcePosition struct {
	line   int
	column int
}

func sourcePositionBefore(a, b sourcePosition) bool {
	if a.line != b.line {
		return a.line < b.line
	}
	return a.column < b.column
}

func sourcePositionEqual(a, b sourcePosition) bool {
	return a.line == b.line && a.column == b.column
}

func sourcePositionBetweenInclusive(value, start, end sourcePosition) bool {
	return (sourcePositionEqual(value, start) || sourcePositionBefore(start, value)) &&
		(sourcePositionEqual(value, end) || sourcePositionBefore(value, end))
}

func (l Linter) issue(path string, line int, code, severity, message string) Issue {
	return l.issueAt(path, vbaast.Range{StartLine: line}, code, severity, message)
}

func (l Linter) issueAt(path string, r vbaast.Range, code, severity, message string) Issue {
	file, err := filepath.Rel(l.RootDir, path)
	if err != nil {
		file = path
	}
	if r.StartLine == 0 {
		r.StartLine = 1
	}
	return Issue{
		Code:            code,
		Severity:        severity,
		File:            filepath.ToSlash(file),
		Line:            r.StartLine,
		Column:          r.StartColumn,
		Message:         message,
		diagnosticRange: r,
	}
}

func containsTypographicQuote(line string) bool {
	return strings.ContainsAny(line, "“”‘’")
}

func firstTypographicQuotePosition(line string) (column, width int) {
	for index, r := range line {
		if !strings.ContainsRune("“”‘’", r) {
			continue
		}
		return index + 1, utf8.RuneLen(r)
	}
	return 0, 0
}

func containsLikelyCStyleQuoteEscape(line string) bool {
	return likelyCStyleQuoteEscapePosition(line) > 0
}

func likelyCStyleQuoteEscapePosition(line string) int {
	inString := false
	sawLikelyCStyleEscape := false
	escapePosition := 0
	for i := 0; i < len(line); {
		if line[i] != '"' {
			i++
			continue
		}
		runStart := i
		for i < len(line) && line[i] == '"' {
			i++
		}
		runLength := i - runStart
		if !inString {
			inString = runLength%2 == 1
			if inString {
				sawLikelyCStyleEscape = false
				escapePosition = 0
			}
			continue
		}
		if runLength%2 == 0 {
			if runStart > 0 && line[runStart-1] == '\\' {
				// A doubled quote after a backslash is valid VBA when the line
				// closes its literals. It is C-style-like only when it leaves an
				// unterminated string somewhere on the same physical line.
				sawLikelyCStyleEscape = true
				escapePosition = runStart
			}
			continue
		}
		inString = false
		sawLikelyCStyleEscape = false
		escapePosition = 0
	}
	if inString && sawLikelyCStyleEscape {
		return escapePosition + 1
	}
	return 0
}

func repeatedQuestionShorthandColumns(line string) []int {
	var columns []int
	for _, statement := range splitStatementsWithColumns(line) {
		start := statement.start
		text := statement.text
		trimmed := strings.TrimLeft(text, " \t")
		start += len(text) - len(trimmed)
		text = trimmed
		lineNumber := leadingLineNumberLength(text)
		if lineNumber > 0 {
			start += lineNumber
			text = strings.TrimLeft(text[lineNumber:], " \t")
			start += len(trimmed[lineNumber:]) - len(text)
		}
		if strings.HasPrefix(text, "??") {
			columns = append(columns, start+1)
		}
	}
	return columns
}

func leadingLineNumberLength(text string) int {
	i := 0
	for i < len(text) && text[i] >= '0' && text[i] <= '9' {
		i++
	}
	if i == 0 {
		return 0
	}
	if i == len(text) || text[i] == ' ' || text[i] == '\t' {
		return i
	}
	return 0
}

func isTypeStartLine(lower string) bool {
	fields := strings.Fields(lower)
	if len(fields) == 0 {
		return false
	}
	if fields[0] == "type" {
		return true
	}
	return len(fields) > 1 && (fields[0] == "private" || fields[0] == "public") && fields[1] == "type"
}

func isTypeEndLine(lower string) bool {
	fields := strings.Fields(lower)
	return len(fields) == 2 && fields[0] == "end" && fields[1] == "type"
}

func looksImplicitTypeField(line string) bool {
	lower := strings.ToLower(strings.TrimSpace(line))
	if lower == "" || strings.Contains(lower, " as ") || isConditionalCompilationDirective(lower) {
		return false
	}
	return !isTypeStartLine(lower) && !isTypeEndLine(lower)
}

func isConditionalCompilationDirective(line string) bool {
	return strings.HasPrefix(line, "#if ") ||
		strings.HasPrefix(line, "#elseif ") ||
		line == "#else" ||
		line == "#end if"
}

func normalizedNodeText(node *tree_sitter.Node, source []byte) string {
	return strings.Join(strings.Fields(node.Utf8Text(source)), " ")
}

func visibilityText(node *tree_sitter.Node, source []byte) string {
	if visibility := node.ChildByFieldName("visibility"); visibility != nil {
		return normalizeKeyword(visibility.Utf8Text(source))
	}
	for i := uint(0); i < node.NamedChildCount(); i++ {
		child := node.NamedChild(i)
		if child != nil && child.Kind() == "visibility" {
			return normalizeKeyword(child.Utf8Text(source))
		}
	}
	text := node.Utf8Text(source)
	for _, word := range []string{"Public", "Private", "Friend"} {
		if hasWord(text, word) {
			return word
		}
	}
	return ""
}

func typeText(node *tree_sitter.Node, source []byte) string {
	if node == nil {
		return ""
	}
	asType := node.ChildByFieldName("type")
	if asType == nil {
		asType = firstNamedChildKind(node, "as_type_clause")
	}
	if asType != nil {
		if typeExpr := asType.ChildByFieldName("type"); typeExpr != nil {
			return strings.TrimSpace(typeExpr.Utf8Text(source))
		}
		text := strings.TrimSpace(asType.Utf8Text(source))
		if strings.HasPrefix(strings.ToLower(text), "as ") {
			return strings.TrimSpace(text[3:])
		}
		return text
	}
	name := node.ChildByFieldName("name")
	if name == nil {
		name = firstNamedChildKind(node, "identifier")
	}
	return identifierTypeCharacter(name, source)
}

func identifierTypeCharacter(name *tree_sitter.Node, source []byte) string {
	if name == nil {
		return ""
	}
	text := strings.TrimSpace(name.Utf8Text(source))
	if text == "" {
		return ""
	}
	runes := []rune(text)
	last := runes[len(runes)-1]
	if last != '!' {
		end := int(name.EndByte())
		if end >= 0 && end < len(source) && source[end] == '!' {
			last = '!'
		}
	}
	switch last {
	case '$':
		return "String"
	case '%':
		return "Integer"
	case '&':
		return "Long"
	case '!':
		return "Single"
	case '#':
		return "Double"
	case '@':
		return "Currency"
	case '^':
		return "LongLong"
	default:
		return ""
	}
}

func firstNamedChildKind(node *tree_sitter.Node, kind string) *tree_sitter.Node {
	for i := uint(0); i < node.NamedChildCount(); i++ {
		child := node.NamedChild(i)
		if child != nil && (child.Kind() == kind || kind == "identifier" && child.Kind() == "bang_identifier") {
			return child
		}
	}
	return nil
}

func childByFieldNameAny(node *tree_sitter.Node, names ...string) *tree_sitter.Node {
	if node == nil {
		return nil
	}
	for _, name := range names {
		if child := node.ChildByFieldName(name); child != nil {
			return child
		}
	}
	return nil
}

func cleanIdentifier(text string) string {
	text = strings.TrimSpace(text)
	text = strings.Trim(text, "[]")
	text = strings.TrimRight(text, "$%&#@^!")
	return text
}

func normalizeKeyword(text string) string {
	text = strings.TrimSpace(text)
	if text == "" {
		return ""
	}
	lower := strings.ToLower(text)
	return strings.ToUpper(lower[:1]) + lower[1:]
}

func hasWord(text, word string) bool {
	fields := strings.FieldsFunc(text, func(r rune) bool {
		return !isVBAIdentifierRune(r)
	})
	for _, field := range fields {
		if strings.EqualFold(field, word) {
			return true
		}
	}
	return false
}

func isVBAIdentifierRune(r rune) bool {
	switch r {
	case '_', '$', '%', '&', '!', '#', '@', '^':
		return true
	}
	return unicode.IsLetter(r) || unicode.IsDigit(r)
}

func procedureEndKind(line string) (string, bool) {
	fields := lowerFields(line)
	if len(fields) < 2 || fields[0] != "end" {
		return "", false
	}
	switch fields[1] {
	case "sub":
		return "Sub", true
	case "function":
		return "Function", true
	case "property":
		return "Property", true
	default:
		return "", false
	}
}

func procedureStart(line string, lineNo int) (procedureFrame, bool) {
	fields := lowerFields(line)
	names := cleanedFields(line)
	if len(fields) == 0 || fields[0] == "rem" || strings.HasPrefix(fields[0], "#") {
		return procedureFrame{}, false
	}
	index := 0
	for index < len(fields) {
		switch fields[index] {
		case "public", "private", "friend", "static":
			index++
		default:
			goto afterModifiers
		}
	}
afterModifiers:
	if index >= len(fields) || fields[index] == "declare" {
		return procedureFrame{}, false
	}
	switch fields[index] {
	case "sub":
		return procedureFrame{Kind: "Sub", Name: procedureName(names, index+1), LineNo: lineNo}, true
	case "function":
		return procedureFrame{Kind: "Function", Name: procedureName(names, index+1), LineNo: lineNo}, true
	case "property":
		if index+1 >= len(fields) {
			return procedureFrame{}, false
		}
		switch fields[index+1] {
		case "get", "let", "set":
			return procedureFrame{Kind: "Property", Accessor: normalizeProcedureAccessor(fields[index+1]), Name: procedureName(names, index+2), LineNo: lineNo}, true
		default:
			return procedureFrame{}, false
		}
	default:
		return procedureFrame{}, false
	}
}

func normalizeProcedureAccessor(accessor string) string {
	switch strings.ToLower(strings.TrimSpace(accessor)) {
	case "get":
		return "Get"
	case "let":
		return "Let"
	case "set":
		return "Set"
	default:
		return ""
	}
}

func procedureCallTarget(line string) (string, bool) {
	trimmed := strings.TrimSpace(line)
	if len(trimmed) >= len("Call") && strings.EqualFold(trimmed[:len("Call")], "Call") &&
		(len(trimmed) == len("Call") || trimmed[len("Call")] == ' ' || trimmed[len("Call")] == '\t') {
		return vbaCallTarget(strings.TrimSpace(trimmed[len("Call"):]))
	}
	if strings.Contains(trimmed, "=") {
		return "", false
	}
	target, rest, ok := splitVBACallTarget(trimmed)
	if !ok || !strings.HasPrefix(rest, "(") || isVBAControlStatement(target) {
		return "", false
	}
	return target, true
}

func vbaCallTarget(line string) (string, bool) {
	target, _, ok := splitVBACallTarget(line)
	return target, ok
}

func splitVBACallTarget(line string) (string, string, bool) {
	line = strings.TrimSpace(line)
	if line == "" {
		return "", "", false
	}
	end := 0
	for end < len(line) {
		r, size := utf8.DecodeRuneInString(line[end:])
		if !isVBAIdentifierRune(r) && r != '.' {
			break
		}
		end += size
	}
	if end == 0 || line[end-1] == '.' {
		return "", "", false
	}
	return line[:end], strings.TrimSpace(line[end:]), true
}

func isVBAControlStatement(target string) bool {
	switch strings.ToLower(target) {
	case "if", "elseif", "for", "for each", "while", "do", "loop", "select", "with", "end", "debug", "set", "let":
		return true
	default:
		return false
	}
}

func procedureName(fields []string, index int) string {
	if index >= len(fields) {
		return ""
	}
	name, _, _ := strings.Cut(fields[index], "(")
	return name
}

func lowerFields(line string) []string {
	fields := cleanedFields(line)
	for i, field := range fields {
		fields[i] = strings.ToLower(field)
	}
	return fields
}

func cleanedFields(line string) []string {
	fields := strings.Fields(line)
	for i, field := range fields {
		fields[i] = strings.Trim(field, "(),")
	}
	return fields
}

func maskStringLiterals(line string) string {
	var b strings.Builder
	b.Grow(len(line))
	inString := false
	for i := 0; i < len(line); i++ {
		if line[i] != '"' {
			if inString {
				b.WriteByte(' ')
			} else {
				b.WriteByte(line[i])
			}
			continue
		}
		b.WriteByte('"')
		if inString && i+1 < len(line) && line[i+1] == '"' {
			b.WriteByte('"')
			i++
			continue
		}
		inString = !inString
	}
	return b.String()
}

func missingLineContinuationWhitespace(line string) bool {
	return missingLineContinuationWhitespaceColumn(line) > 0
}

func missingLineContinuationWhitespaceColumn(line string) int {
	trimmed := strings.TrimRight(line, " \t")
	if !strings.HasSuffix(trimmed, "_") || len(trimmed) < 2 {
		return 0
	}
	if endsWithIdentifierUnderscore(trimmed) {
		return 0
	}
	if trimmed[len(trimmed)-2] == ' ' || trimmed[len(trimmed)-2] == '\t' {
		return 0
	}
	return len(trimmed)
}

func hasValidLineContinuation(line string) bool {
	trimmed := strings.TrimRight(line, " \t")
	if !strings.HasSuffix(trimmed, "_") || len(trimmed) < 2 {
		return false
	}
	return trimmed[len(trimmed)-2] == ' ' || trimmed[len(trimmed)-2] == '\t'
}

func removeLineContinuationMarker(line string) string {
	trimmed := strings.TrimRight(line, " \t")
	if !strings.HasSuffix(trimmed, "_") {
		return line
	}
	return trimmed[:len(trimmed)-1]
}

func splitStatements(line string) []string {
	parts := splitStatementsWithColumns(line)
	statements := make([]string, 0, len(parts))
	for _, part := range parts {
		statements = append(statements, part.text)
	}
	return statements
}

type statementPart struct {
	text  string
	start int
}

func splitStatementsWithColumns(line string) []statementPart {
	parts := make([]statementPart, 0, 1)
	start := 0
	inString := false
	inDateLiteral := false
	for i := 0; i < len(line); i++ {
		switch line[i] {
		case '"':
			if inDateLiteral {
				continue
			}
			if inString && i+1 < len(line) && line[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '#':
			if inString {
				continue
			}
			if inDateLiteral {
				inDateLiteral = false
			} else if startsDateLiteral(line, i) {
				inDateLiteral = true
			}
		case ':':
			if inString || inDateLiteral || (i+1 < len(line) && line[i+1] == '=') {
				continue
			}
			statement := strings.TrimSpace(line[start:i])
			if statement != "" {
				parts = append(parts, statementPart{text: statement, start: start + leadingWhitespaceLength(line[start:i])})
			}
			start = i + 1
		}
	}
	statement := strings.TrimSpace(line[start:])
	if statement != "" {
		parts = append(parts, statementPart{text: statement, start: start + leadingWhitespaceLength(line[start:])})
	}
	return parts
}

func startsDateLiteral(line string, index int) bool {
	if index+1 >= len(line) {
		return false
	}
	if previous := index - 1; previous >= 0 && (isIdentifierChar(line[previous]) || strings.ContainsRune("$%&!@^", rune(line[previous]))) {
		return false
	}
	closing := strings.IndexByte(line[index+1:], '#')
	if closing < 0 {
		return false
	}
	closing += index + 1
	return looksLikeVBADateLiteral(line[index+1 : closing])
}

func looksLikeVBADateLiteral(body string) bool {
	body = strings.TrimSpace(body)
	if body == "" {
		return false
	}
	fields := strings.Fields(body)
	if isVBATimeLiteral(fields) {
		return true
	}
	if len(fields) > 0 && isVBANumericDate(fields[0]) {
		return len(fields) == 1 || isVBATimeLiteral(fields[1:])
	}
	return isVBAEnglishDate(fields)
}

func isVBATimeLiteral(fields []string) bool {
	if len(fields) < 1 || len(fields) > 2 {
		return false
	}
	clock := strings.Split(fields[0], ":")
	if len(clock) < 2 || len(clock) > 3 {
		return false
	}
	for _, part := range clock {
		if !isASCIIDigits(part) {
			return false
		}
	}
	return len(fields) == 1 || strings.EqualFold(fields[1], "am") || strings.EqualFold(fields[1], "pm")
}

func isVBANumericDate(text string) bool {
	separator := ""
	for _, candidate := range []string{"/", "-", "."} {
		if strings.Contains(text, candidate) {
			if separator != "" {
				return false
			}
			separator = candidate
		}
	}
	if separator == "" {
		return false
	}
	parts := strings.Split(text, separator)
	if len(parts) < 2 || len(parts) > 3 {
		return false
	}
	for _, part := range parts {
		if !isASCIIDigits(part) {
			return false
		}
	}
	return true
}

func isVBAEnglishDate(fields []string) bool {
	if len(fields) < 2 {
		return false
	}
	months := map[string]bool{
		"january": true, "february": true, "march": true, "april": true,
		"may": true, "june": true, "july": true, "august": true,
		"september": true, "october": true, "november": true, "december": true,
		"jan": true, "feb": true, "mar": true, "apr": true, "jun": true,
		"jul": true, "aug": true, "sep": true, "oct": true, "nov": true, "dec": true,
	}
	if !months[strings.ToLower(strings.Trim(fields[0], ","))] {
		return false
	}
	for _, field := range fields[1:] {
		if isASCIIDigits(strings.Trim(field, ",")) {
			return true
		}
	}
	return false
}

func isASCIIDigits(text string) bool {
	if text == "" {
		return false
	}
	for _, r := range text {
		if r < '0' || r > '9' {
			return false
		}
	}
	return true
}

func leadingWhitespaceLength(text string) int {
	return len(text) - len(strings.TrimLeft(text, " \t"))
}

func endsWithIdentifierUnderscore(line string) bool {
	end := len(line) - 1
	if end < 0 || line[end] != '_' {
		return false
	}
	start := end
	for start >= 0 && isIdentifierChar(line[start]) {
		start--
	}
	return start < end-1
}

func isIdentifierChar(b byte) bool {
	return b == '_' || (b >= 'a' && b <= 'z') || (b >= 'A' && b <= 'Z') || (b >= '0' && b <= '9')
}
