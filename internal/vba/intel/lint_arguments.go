package intel

import (
	"context"
	"path/filepath"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/lint"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/symbols"
)

// PrepareLintArgumentChecks reuses batch lint's references, workspace index,
// projected parse and procedure IR. Only VB045 belongs to this projection.
func PrepareLintArgumentChecks(root string, cfg config.Config, refs typedb.LoadResult, files []symbols.FileResult) lint.ArgumentCheck {
	var workspace, tests []Symbol
	testFiles := make(map[string]bool)
	for _, file := range files {
		// Configured roots remain production sources even when they overlap tests/.
		_, production, err := symbols.SourceFileForPath(root, cfg, file.Path)
		if err != nil {
			return nil
		}
		if !production {
			testFiles[file.Path] = true
			extra := symbolsFromFile(file, "")
			// A recovered test declaration can shadow a built-in without
			// proving its own parameter list. Preserve the name and visibility.
			if file.Parse.HasError || file.Parse.HasMissing {
				for i := range extra {
					extra[i].Parameters = nil
				}
			}
			tests = append(tests, extra...)
			continue
		}
		workspace = append(workspace, symbolsFromFile(file, "")...)
	}
	view := NewWorkspaceResolutionView(workspace)
	var testView *WorkspaceResolutionView
	if len(tests) > 0 {
		testView = NewWorkspaceResolutionView(tests)
	}
	a := Analyzer{
		RootDir:                    root,
		Config:                     cfg,
		DB:                         refs.DB,
		TypeDBResolutionIncomplete: !refs.Complete,
	}
	return func(ctx context.Context, path string, source []byte, parsed *ast.ParsedDocument, ir procedureir.DocumentIR) []lint.Issue {
		doc := Document{Path: path, Source: string(source), ModuleKind: ir.ModuleKind}.WithConditionalProjection(cfg.VBA.ConditionalConstants)
		doc.Snapshot = NewAnalysisSnapshotWithParsedDocument(doc, parsed)
		defer doc.Snapshot.RetireAndWait()
		file, err := filepath.Rel(root, path)
		if err != nil {
			file = path
		}
		file = filepath.ToSlash(file)
		checker := a
		checker.WorkspaceSymbolQueryFunc = func(_ []Document, q WorkspaceSymbolQuery) ([]Symbol, error) {
			matches := view.Query(q)
			if testFiles[file] {
				matches = append(matches, testView.Query(q)...)
			}
			return matches, nil
		}
		var issues []lint.Issue
		for _, d := range checker.argumentDiagnosticsContext(ctx, doc, ir) {
			if d.Code != "VB045" {
				continue
			}
			issues = append(issues, lint.Issue{
				File:      file,
				Code:      d.Code,
				Severity:  d.Severity,
				Message:   d.Message,
				Line:      d.Range.Start.Line + 1,
				Column:    d.Range.Start.Character + 1,
				EndLine:   d.Range.End.Line + 1,
				EndColumn: d.Range.End.Character + 1,
			})
		}
		return issues
	}
}
