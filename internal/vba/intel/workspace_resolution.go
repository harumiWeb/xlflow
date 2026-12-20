package intel

import (
	"context"
	"sort"
	"strings"

	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/vba/analysisstats"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

// WorkspaceResolutionView indexes an immutable request-scoped symbol snapshot.
// Query results are copied so callers retain the historical ownership contract.
type WorkspaceResolutionView struct {
	all       []Symbol
	exact     map[string][]int
	qualified map[string][]int
	module    map[string][]int
	kind      map[string][]int
	exactKeys []string
}

func NewWorkspaceResolutionView(symbols []Symbol) *WorkspaceResolutionView {
	view := &WorkspaceResolutionView{
		all:       cloneAnalysisSymbols(symbols),
		exact:     make(map[string][]int),
		qualified: make(map[string][]int),
		module:    make(map[string][]int),
		kind:      make(map[string][]int),
	}
	for i, symbol := range view.all {
		view.exact[normalizeWorkspaceResolutionKey(symbol.Name)] = append(view.exact[normalizeWorkspaceResolutionKey(symbol.Name)], i)
		qualified := qualifiedName(symbol.Module, symbol.Name)
		view.qualified[normalizeWorkspaceResolutionKey(qualified)] = append(view.qualified[normalizeWorkspaceResolutionKey(qualified)], i)
		view.module[normalizeWorkspaceResolutionKey(symbol.Module)] = append(view.module[normalizeWorkspaceResolutionKey(symbol.Module)], i)
		view.kind[normalizeWorkspaceResolutionKey(symbol.Kind)] = append(view.kind[normalizeWorkspaceResolutionKey(symbol.Kind)], i)
	}
	view.exactKeys = make([]string, 0, len(view.exact))
	for key := range view.exact {
		view.exactKeys = append(view.exactKeys, key)
	}
	sort.Strings(view.exactKeys)
	return view
}

func (v *WorkspaceResolutionView) Query(query WorkspaceSymbolQuery) []Symbol {
	if v == nil {
		return nil
	}
	key := normalizeWorkspaceResolutionKey(query.Text)
	var indexes []int
	switch query.Mode {
	case WorkspaceSymbolQueryExact:
		indexes = v.exact[key]
	case WorkspaceSymbolQueryQualified:
		indexes = v.qualified[key]
	case WorkspaceSymbolQueryModule:
		indexes = v.module[key]
	case WorkspaceSymbolQueryKind:
		indexes = v.kind[key]
	case WorkspaceSymbolQueryPrefix:
		if key == "" {
			return cloneAnalysisSymbols(v.all)
		}
		start := sort.SearchStrings(v.exactKeys, key)
		for i := start; i < len(v.exactKeys) && strings.HasPrefix(v.exactKeys[i], key); i++ {
			indexes = append(indexes, v.exact[v.exactKeys[i]]...)
		}
	default:
		if key == "" {
			return cloneAnalysisSymbols(v.all)
		}
		for i, symbol := range v.all {
			if strings.Contains(strings.ToLower(symbol.Name), key) || strings.Contains(strings.ToLower(qualifiedName(symbol.Module, symbol.Name)), key) {
				indexes = append(indexes, i)
			}
		}
	}
	result := make([]Symbol, 0, len(indexes))
	for _, index := range indexes {
		result = append(result, v.all[index])
	}
	sort.SliceStable(result, func(i, j int) bool {
		if result[i].File != result[j].File {
			return result[i].File < result[j].File
		}
		if result[i].Range.Start.Line != result[j].Range.Start.Line {
			return result[i].Range.Start.Line < result[j].Range.Start.Line
		}
		if result[i].Range.Start.Character != result[j].Range.Start.Character {
			return result[i].Range.Start.Character < result[j].Range.Start.Character
		}
		return result[i].Name < result[j].Name
	})
	return cloneAnalysisSymbols(result)
}

func (a Analyzer) withRequestWorkspaceResolution(ctx context.Context, open []Document) Analyzer {
	if ctx.Err() != nil {
		return a
	}
	var symbols []Symbol
	var err error
	var complete bool
	if a.WorkspaceSymbolsSnapshotFunc != nil {
		symbols, err = a.WorkspaceSymbolsSnapshotFunc(open)
		// A symbol-only callback has no project completeness attestation. Full
		// production requests inject a canonical resolver with that information.
		complete = false
	} else if a.ValueSymbols != nil {
		symbols, complete, err = a.workspaceSymbolsContextWithCompleteness(ctx, open, "")
	} else {
		return a
	}
	if err != nil || ctx.Err() != nil {
		return a
	}
	a.visibleDeclarations = visibleAssignmentDeclarations(symbols)
	a.typeDeclarations = workspaceTypeDeclarations(symbols)
	a.objectTypeDeclarations = workspaceObjectTypeDeclarations(symbols)
	if a.ValueSymbols != nil && a.ValueResolver == nil {
		entries := make([]procedureir.ResolverSymbol, 0, len(symbols))
		for _, sym := range symbols {
			if sym.Parent != "" && !strings.EqualFold(sym.Kind, "enum_member") {
				// Procedure parameters and locals belong to their own syntax IR,
				// never to project lookup. Enum members keep their enum ownership.
				continue
			}
			entries = append(entries, procedureir.ResolverSymbol{Name: sym.Name, Type: sym.ReturnType, Module: sym.Module, ModuleKind: sym.ModuleKind, Kind: sym.Kind, Visibility: sym.Visibility, File: sym.File, Line: sym.Range.Start.Line + 1, Parent: sym.Parent, ConditionalBranches: sym.ConditionalBranches, IsArray: sym.IsArray, DefaultInstance: strings.EqualFold(sym.Kind, "module") && (sym.PredeclaredID || strings.EqualFold(sym.ModuleKind, "document") || strings.EqualFold(sym.ModuleKind, "form"))})
		}
		a.valueProjectResolver = procedureir.NewResolverWithCompleteness(entries, complete)
	}
	a.WorkspaceUserDefinedTypes = NewWorkspaceUserDefinedTypeIndexForProject(symbols, a.Config.Project.Name)
	a.WorkspaceUserDefinedTypesComplete = true
	view := NewWorkspaceResolutionView(symbols)
	if recorder := analysisstats.FromContext(ctx); recorder != nil {
		recorder.Add("workspace_resolution_views", 1)
	}
	a.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
		return view.Query(query), nil
	}
	a.WorkspaceSymbolsFunc = nil
	return a
}

// valueDocumentSymbolsContext borrows the existing parse once, keeping open
// document recovery visible to value-reference completeness without an IR
// rebuild or a separate parse.
func (a Analyzer) valueDocumentSymbolsContext(ctx context.Context, doc Document) ([]Symbol, bool, error) {
	doc = a.configureConditionalDocument(doc)
	parsed, closeParsed, err := parsedDocumentForDocumentContext(ctx, doc)
	if err != nil {
		return nil, false, err
	}
	defer closeParsed()
	complete := false
	if err := parsed.ReadContext(ctx, func(view ast.ParsedView) error {
		complete = !view.HasError && !view.HasMissing
		return nil
	}); err != nil {
		return nil, false, err
	}
	symbols, err := a.documentSymbolsParsedContext(ctx, doc, parsed)
	return symbols, complete && err == nil, err
}

func (a Analyzer) valueReferenceResolver() procedureir.Resolver {
	if a.ValueResolver != nil {
		return a.ValueResolver
	}
	if a.ValueSymbols == nil || a.valueProjectResolver == nil {
		return nil
	}
	return semanticrefs.Resolver(a.valueProjectResolver, a.ValueSymbols)
}

func workspaceTypeDeclarations(symbols []Symbol) map[string]int {
	types := make(map[string]int)
	for _, symbol := range symbols {
		if symbol.Parent == "" && strings.EqualFold(symbol.Kind, "type") {
			types[strings.ToLower(strings.TrimSpace(symbol.Name))]++
		}
	}
	if len(types) == 0 {
		return nil
	}
	return types
}

func workspaceObjectTypeDeclarations(symbols []Symbol) map[string]int {
	objects := make(map[string]int)
	for _, symbol := range symbols {
		if symbol.Parent == "" && strings.EqualFold(symbol.Kind, "module") && strings.EqualFold(symbol.ModuleKind, "class") {
			objects[strings.ToLower(strings.TrimSpace(symbol.Name))]++
		}
	}
	if len(objects) == 0 {
		return nil
	}
	return objects
}

func visibleAssignmentDeclarations(symbols []Symbol) map[string]bool {
	visible := make(map[string]bool)
	for _, symbol := range symbols {
		if symbol.Parent == "" && strings.EqualFold(symbol.Kind, "module") && strings.EqualFold(symbol.ModuleKind, "class") && symbol.PredeclaredID {
			visible[symbol.Name] = true
			continue
		}
		if symbol.Parent != "" || !strings.EqualFold(symbol.Visibility, "Public") || !strings.EqualFold(symbol.ModuleKind, "standard") {
			continue
		}
		switch strings.ToLower(symbol.Kind) {
		case "module_variable", "const", "type", "enum":
			visible[symbol.Name] = true
		}
	}
	return visible
}

func normalizeWorkspaceResolutionKey(value string) string {
	return strings.ToLower(strings.TrimSpace(value))
}
