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
	var workspace []Symbol
	for _, file := range files {
		workspace = append(workspace, symbolsFromFile(file, "")...)
	}
	view := NewWorkspaceResolutionView(workspace)
	a := Analyzer{
		RootDir:                    root,
		Config:                     cfg,
		DB:                         refs.DB,
		TypeDBResolutionIncomplete: !refs.Complete,
		WorkspaceSymbolQueryFunc:   func(_ []Document, q WorkspaceSymbolQuery) ([]Symbol, error) { return view.Query(q), nil },
	}
	return func(ctx context.Context, path string, source []byte, parsed *ast.ParsedDocument, ir procedureir.DocumentIR) []lint.Issue {
		doc := Document{Path: path, Source: string(source), ModuleKind: ir.ModuleKind}.WithConditionalProjection(cfg.VBA.ConditionalConstants)
		doc.Snapshot = NewAnalysisSnapshotWithParsedDocument(doc, parsed)
		defer doc.Snapshot.RetireAndWait()
		file, err := filepath.Rel(root, path)
		if err != nil {
			file = path
		}
		var issues []lint.Issue
		for _, d := range a.argumentDiagnosticsContext(ctx, doc, ir) {
			if d.Code != "VB045" {
				continue
			}
			issues = append(issues, lint.Issue{
				File:      filepath.ToSlash(file),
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
