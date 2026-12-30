package lspserver

import (
	"os"
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/semanticforms"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
	"github.com/tliron/glsp"
)

// formSourceAnalyzer captures editor revisions once for this request. A closed
// Designer reverts to its saved source; invalid open bytes never fall back to
// disk. No view survives into a later request or close/reopen lifecycle.
func (s *Server) formSourceAnalyzer() intel.Analyzer {
	a := s.analyzer
	s.docs.mu.RLock()
	overlay := make(map[string]string, len(s.docs.docs))
	for _, entry := range s.docs.docs {
		if entry.open {
			doc := entry.currentDocument()
			overlay[normalizePathKey(doc.Path)] = doc.Source
		}
	}
	s.docs.mu.RUnlock()
	a.ReadFormSource = func(path string) ([]byte, error) {
		if source, ok := overlay[normalizePathKey(path)]; ok {
			return []byte(source), nil
		}
		return os.ReadFile(path)
	}
	return a
}

func (s *Server) refreshFormDependents(ctx *glsp.Context, path string) {
	formsRoot := s.opts.Config.Src.Forms
	if !filepath.IsAbs(formsRoot) {
		formsRoot = filepath.Join(s.opts.RootDir, formsRoot)
	}
	designerSource := strings.EqualFold(filepath.Ext(path), ".frm") && normalizePathKey(filepath.Dir(path)) == normalizePathKey(formsRoot)
	if !isUserFormSpecPath(s.opts.RootDir, s.opts.Config.Src.Forms, path) && !designerSource {
		return
	}
	name := strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
	code := normalizePathKey(filepath.Join(formsRoot, "code", name+".bas"))
	for _, doc := range s.docs.openDocuments() {
		if normalizePathKey(doc.Path) == code {
			s.scheduleDiagnosticsOnly(ctx, doc)
		}
	}
}

func (s *Server) formValueResolver(a intel.Analyzer, project procedureir.SymbolResolver, symbols *typedb.SymbolResolver, documents []intel.ProjectAnalysisDocument) semanticrefs.FormValueResolver {
	forms := map[string]userforms.Form{}
	for _, doc := range documents {
		path := doc.IR.Path
		if !filepath.IsAbs(path) {
			path = filepath.Join(s.opts.RootDir, path)
		}
		form := semanticforms.Controls(s.opts.RootDir, s.opts.Config, path, doc.Source, doc.IR.ModuleKind, a.ReadFormSource)
		if form.Name != "" {
			forms[strings.ToLower(doc.IR.ModuleName)] = form
		}
	}
	return semanticrefs.FormValueResolver{ValueResolver: semanticrefs.Resolver(project, symbols), Forms: forms, DB: a.DB}
}
