package lint

import (
	"context"
	"crypto/sha256"
	"fmt"
	"os"
	"sort"
	"strings"

	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/symbols"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
)

func (l Linter) loadReferenceMetadata() (typedb.LoadResult, error) {
	if l.referenceMetadata != nil {
		return *l.referenceMetadata, nil
	}
	dir, err := typedb.ResolveDir("")
	if err != nil {
		// Catalog evidence is optional for project-local lint. In particular,
		// an unset home must not turn every local rule into an environment error.
		return typedb.LoadResult{Warnings: []string{fmt.Sprintf("TypeLib directory is unavailable; local lint continues with incomplete external coverage: %v", err)}}, nil
	}
	return semanticrefs.Load(dir, l.Config.Semantic)
}

// UndeclaredVariablesFromIRContext reuses the historical assignment/loop
// contract and the shared expression resolver without reparsing a batch or
// editor document. Callers supply the same immutable project resolver.
func (l Linter) UndeclaredVariablesFromIRContext(ctx context.Context, path, source string, doc procedureir.DocumentIR) ([]Issue, error) {
	if !doc.OptionExplicit {
		return nil, nil
	}
	scope := declarationScope{module: map[string]bool{}, local: map[string]map[string]bool{}}
	if procedureir.HasDefaultInstance(doc) {
		scope.module[canonicalDeclarationKey(doc.ModuleName)] = true
	}
	for _, decl := range doc.Declarations {
		scope.module[canonicalDeclarationKey(decl.Name)] = true
	}
	var procedures []sourceProcedure
	for _, proc := range doc.Procedures {
		key := canonicalDeclarationKey(proc.Symbol.Name)
		scope.module[key] = true
		scope.procedures = append(scope.procedures, symbols.Symbol{Name: proc.Symbol.Name, Module: doc.ModuleName, StartLine: proc.Symbol.DeclarationRange.StartLine, EndLine: proc.Symbol.DeclarationRange.EndLine})
		if scope.local[key] == nil {
			scope.local[key] = map[string]bool{}
		}
		for _, decl := range proc.Declarations {
			scope.local[key][canonicalDeclarationKey(decl.Name)] = true
		}
		for _, param := range proc.Symbol.Parameters {
			scope.local[key][canonicalDeclarationKey(param.Name)] = true
		}
		procedures = append(procedures, sourceProcedure{Name: proc.Symbol.Name, StartLine: proc.Symbol.DeclarationRange.StartLine, EndLine: proc.Symbol.DeclarationRange.EndLine})
	}
	lines := normalizedSourceLines(source)
	scope.addTextDeclarations(lines, procedures)
	issues, err := l.undeclaredVariableIssuesFromScopeContext(ctx, path, lines, scope)
	if err != nil {
		return nil, err
	}
	values, err := l.valueReferenceIssues(ctx, path, doc, l.ValueResolver)
	if err != nil {
		return nil, err
	}
	return append(issues, values...), nil
}

func (l Linter) projectValueReferenceIssues(ctx context.Context, files []string) ([]Issue, []map[string]any, error) {
	var valueSymbols *typedb.SymbolResolver
	if l.referenceMetadata != nil {
		valueSymbols = l.referenceMetadata.Symbols
	}
	documents := make([]procedureir.DocumentIR, 0, len(l.batchIRCache))
	for _, entry := range l.batchIRCache {
		documents = append(documents, entry.ir)
	}
	sort.Slice(documents, func(i, j int) bool { return documents[i].Path < documents[j].Path })
	project := procedureir.BuildProjectResolver(documents, nil, len(documents) == len(files) && l.PathFilter == nil)
	forms := map[string]userforms.Form{}
	for path, entry := range l.batchIRCache {
		doc := entry.ir
		if l.FormControls == nil || !strings.EqualFold(doc.ModuleKind, "form") {
			continue
		}
		body, err := os.ReadFile(path)
		if err == nil && sha256.Sum256(body) == entry.sourceSHA256 {
			form := l.FormControls(path, string(body), doc.ModuleKind)
			if form.Name != "" {
				forms[strings.ToLower(doc.ModuleName)] = form
			}
		}
	}
	resolver := semanticrefs.FormValueResolver{ValueResolver: semanticrefs.Resolver(project, valueSymbols), Forms: forms}
	if l.referenceMetadata != nil {
		resolver.DB = l.referenceMetadata.DB
	}
	var out []Issue
	var warnings []map[string]any
	for _, doc := range documents {
		if strings.EqualFold(doc.ModuleKind, "form") && doc.OptionExplicit {
			warnings = append(warnings, semanticrefs.FormResolutionWarning(l.RootDir, doc, resolver))
		}
		issues, err := l.valueReferenceIssues(ctx, doc.Path, doc, resolver)
		if err != nil {
			return nil, nil, err
		}
		out = append(out, issues...)
		out = append(out, l.formEnumIssues(ctx, doc.Path, doc, resolver)...)
	}
	return out, warnings, ctx.Err()
}

func (l Linter) formEnumIssues(ctx context.Context, path string, doc procedureir.DocumentIR, resolver procedureir.Resolver) []Issue {
	forms, ok := resolver.(semanticrefs.FormValueResolver)
	if !ok {
		return nil
	}
	var out []Issue
	for _, hint := range forms.EnumSuggestions(ctx, doc) {
		issue := l.issueAt(path, hint.Range, "VB093", "warning", hint.Message())
		issue.EndLine, issue.EndColumn = hint.Range.EndLine, hint.Range.EndColumn
		issue.Kind, issue.Symbol, issue.Suggestion = "possible_enum_typo", hint.Name, hint.Replacement
		out = append(out, issue)
	}
	return out
}

func (l Linter) valueReferenceIssues(ctx context.Context, path string, doc procedureir.DocumentIR, resolver procedureir.Resolver) ([]Issue, error) {
	if resolver == nil || !doc.OptionExplicit {
		return nil, nil
	}
	if values, ok := resolver.(procedureir.ValueResolver); ok && values.External == nil {
		return nil, nil
	}
	// Implicit host/control/default-instance member sets have not been proved
	// exhaustive. Their unresolved reads remain incomplete in this first slice.
	if !strings.EqualFold(doc.ModuleKind, "standard") {
		return nil, nil
	}
	diagnostics, err := procedureir.ValueReferenceDiagnosticsContext(ctx, procedureir.ResolveView(doc, resolver))
	if err != nil {
		return nil, err
	}
	out := make([]Issue, 0, len(diagnostics))
	for _, diag := range diagnostics {
		issue := l.issueAt(path, diag.Range, diag.Code, "error", diag.Message)
		issue.EndLine, issue.EndColumn = diag.Range.EndLine, diag.Range.EndColumn
		issue.Kind = "undeclared_variable"
		issue.Symbol = diag.Symbol
		out = append(out, issue)
	}
	return out, nil
}
