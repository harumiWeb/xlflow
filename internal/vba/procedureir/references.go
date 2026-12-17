package procedureir

import (
	"context"
	"strings"
)

func HasOptionExplicit(source string) bool {
	for _, line := range strings.Split(strings.ReplaceAll(source, "\r\n", "\n"), "\n") {
		code, _, _ := strings.Cut(line, "'")
		if strings.EqualFold(strings.TrimSpace(code), "Option Explicit") {
			return true
		}
	}
	return false
}

func accessIsReceiver(procedure ProcedureIR, access VariableAccess) bool {
	if access.ExpressionID <= 0 || access.ExpressionID > len(procedure.Expressions) {
		return false
	}
	expression := procedure.Expressions[access.ExpressionID-1]
	if expression.ParentID <= 0 || expression.ParentID > len(procedure.Expressions) {
		return false
	}
	parent := procedure.Expressions[expression.ParentID-1]
	return parent.Kind == ExpressionMember && len(parent.Children) > 0 && parent.Children[0] == expression.ID
}

// ValueResolver composes project bindings and an external value namespace.
// The external resolver must return ResolutionUnresolved only for a confirmed
// absence from all applicable references. Missing/partial metadata must return
// ResolutionIncomplete. Project completeness never proves external absence.
type ValueResolver struct {
	Project  Resolver
	External func(SymbolReference) SymbolResolution
}

func (r ValueResolver) ResolveCall(call CallSite) CallResolution {
	if r.Project == nil {
		return CallResolution{Status: ResolutionIncomplete}
	}
	return r.Project.ResolveCall(call)
}

func (r ValueResolver) ResolveEvent(ref SymbolReference) SymbolResolution {
	if events, ok := r.Project.(interface {
		ResolveEvent(SymbolReference) SymbolResolution
	}); ok {
		return events.ResolveEvent(ref)
	}
	return SymbolResolution{Status: ResolutionIncomplete, Scope: ScopeUnresolved}
}

func (r ValueResolver) ResolveSymbol(ref SymbolReference) SymbolResolution {
	result := SymbolResolution{Status: ResolutionIncomplete, Scope: ScopeUnresolved}
	if r.Project != nil {
		if values, ok := r.Project.(interface {
			ResolveValue(SymbolReference) SymbolResolution
		}); ok {
			result = values.ResolveValue(ref)
		} else {
			result = r.Project.ResolveSymbol(ref)
		}
	}
	if result.Status != ResolutionUnresolved {
		return result
	}
	if r.External == nil {
		return SymbolResolution{Status: ResolutionIncomplete, Scope: ScopeUnresolved}
	}
	return r.External(ref)
}

// ResolveValue accepts procedure and namespace references in addition to
// variables. ResolveSymbol intentionally retains its variable-only contract
// for existing data-flow consumers. A bare Function/Property Get can be an
// implicit invocation; lack of parentheses does not make it undeclared.
func (r SymbolResolver) ResolveValue(ref SymbolReference) SymbolResolution {
	result := r.ResolveSymbol(ref)
	if result.Status != ResolutionUnresolved && result.Status != ResolutionIncomplete {
		return result
	}
	caller := callerModule(ref.Caller)
	if caller == "" {
		caller = strings.TrimSpace(ref.Module)
	}
	entries := r.visibleForCaller(r.entriesByName(strings.ToLower(cleanIdentifier(ref.Name))), caller, callerProcedureName(ref.Caller))
	var candidates []Candidate
	for _, entry := range entries {
		if isProcedureSymbolKind(entry.Kind) || strings.EqualFold(entry.Kind, "module") {
			candidates = append(candidates, entry.Candidate)
		}
	}
	if len(candidates) == 0 {
		return result
	}
	status := ResolutionMatched
	if hasUncertainEntries(entries) {
		status = ResolutionIncomplete
	}
	return SymbolResolution{Status: status, Scope: ScopeProject, Candidates: candidates}
}

// ValueReferenceDiagnosticsContext projects confirmed undeclared value reads
// from the shared syntax IR and resolution overlay. Option Explicit gating is
// owned by the caller. Calls themselves remain the call resolver's contract;
// member suffixes, declaration names and labels are not value accesses.
func ValueReferenceDiagnosticsContext(ctx context.Context, view ResolvedDocumentView) ([]ResolutionDiagnostic, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if !view.document.OptionExplicit || documentResolutionIncomplete(view.document) {
		return nil, nil
	}
	var out []ResolutionDiagnostic
	for pi, proc := range view.document.Procedures {
		for ai, access := range proc.Accesses {
			if ai&255 == 0 {
				if err := ctx.Err(); err != nil {
					return nil, err
				}
			}
			if access.Mode != AccessRead || access.Scope != ScopeUnresolved {
				continue
			}
			resolution, ok := view.resolvedAccessAt(pi, ai)
			if !ok || resolution.Resolution.Status != ResolutionUnresolved {
				continue
			}
			out = append(out, ResolutionDiagnostic{Code: "VB029", Message: "Variable " + access.Name + " is not declared. Add a Dim/Private/Public declaration or correct the identifier.", Range: access.Range})
		}
	}
	return out, ctx.Err()
}
