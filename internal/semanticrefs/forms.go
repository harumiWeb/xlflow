package semanticrefs

import (
	"fmt"
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

// FormValueResolver supplies only existing control-name positives after source
// declarations. Misses preserve the original resolver result, including the
// implicit-form Incomplete boundary. Calls and assignment targets stay on the
// original resolver. This adapter cannot manufacture external absence.
type FormValueResolver struct {
	procedureir.ValueResolver
	Forms map[string]userforms.Form
	DB    *vbadb.DB
}

func (r FormValueResolver) ResolveSymbol(ref procedureir.SymbolReference) procedureir.SymbolResolution {
	result := r.ValueResolver.ResolveSymbol(ref)
	if result.Status != procedureir.ResolutionIncomplete && result.Status != procedureir.ResolutionUnresolved {
		return result
	}
	if len(result.Candidates) != 0 {
		return result
	}
	module := ref.Module
	if before, _, ok := strings.Cut(ref.Caller.QualifiedName, "."); ok {
		module = before
	}
	form, ok := r.Forms[strings.ToLower(module)]
	if !ok {
		return result
	}
	if ref.Receiver && strings.EqualFold(ref.Name, "Me") {
		return procedureir.SymbolResolution{Status: procedureir.ResolutionMatched, Scope: procedureir.ScopeModule}
	}
	for _, control := range form.Controls {
		if strings.EqualFold(control.Name, ref.Name) {
			return procedureir.SymbolResolution{Status: procedureir.ResolutionMatched, Scope: procedureir.ScopeModule}
		}
	}
	return result
}

// FormResolutionWarning makes the positive/incomplete distinction visible in
// ordinary JSON command warnings without granting any new diagnostic authority.
func FormResolutionWarning(root string, doc procedureir.DocumentIR, resolver FormValueResolver) map[string]any {
	file := doc.Path
	if filepath.IsAbs(file) && root != "" {
		if rel, err := filepath.Rel(root, file); err == nil {
			file = rel
		}
	}
	file = filepath.ToSlash(file)
	count := 0
	view := procedureir.ResolveView(doc, resolver)
	for pi, proc := range doc.Procedures {
		for _, access := range proc.Accesses {
			if access.Scope != procedureir.ScopeUnresolved || access.Mode != procedureir.AccessRead {
				continue
			}
			resolved, ok := view.ResolvedAccess(pi, access.ID)
			if ok && resolved.Resolution.Status == procedureir.ResolutionMatched && resolved.Resolution.Scope == procedureir.ScopeModule {
				count++
			}
		}
	}
	return map[string]any{"file": file, "code": "analysis_capability_unavailable", "capability": "implicit_value_references", "rules": []string{"VB029"}, "message": fmt.Sprintf("UserForm %s: %d instance/control reference(s) resolved from current source metadata; expression-reference VB029 coverage remains incomplete because implicit member and external absence are unproven.", doc.ModuleName, count)}
}
