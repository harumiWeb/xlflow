package procedureir

import (
	"context"
	"strings"
)

func HasOptionExplicit(source string) bool {
	source = strings.ReplaceAll(strings.ReplaceAll(source, "\r\n", "\n"), "\r", "\n")
	var continued string
	for _, line := range strings.Split(source, "\n") {
		code, _, comment := strings.Cut(line, "'")
		fields := strings.Fields(code)
		// A comment cannot continue an Option statement. Keep the marker
		// separate from identifiers and do not join across a trailing comment.
		if len(fields) > 0 && strings.EqualFold(fields[0], "Rem") {
			continued = ""
			continue
		}
		if !comment && len(fields) > 0 && fields[len(fields)-1] == "_" {
			continued += " " + strings.Join(fields[:len(fields)-1], " ")
			continue
		}
		logical := continued + " " + strings.Join(fields, " ")
		continued = ""
		if strings.EqualFold(strings.TrimSpace(logical), "Option Explicit") {
			return true
		}
	}
	return false
}

// HasDefaultInstance identifies the source-declared default object binding.
func HasDefaultInstance(doc DocumentIR) bool {
	switch strings.ToLower(strings.TrimSpace(doc.ModuleKind)) {
	case "document", "form":
		return true
	case "class":
		for _, attribute := range doc.ModuleAttributes {
			if strings.EqualFold(attribute.Name, "VB_PredeclaredId") {
				value := strings.Trim(strings.TrimSpace(attribute.Value), "\"")
				return strings.EqualFold(value, "true") || value == "1" || value == "-1"
			}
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
// Only ResolutionUndeclared confirms absence from all applicable references.
// Plain misses and missing/partial metadata remain ResolutionIncomplete.
// Project completeness never proves external absence.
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
	external := r.External(ref)
	if external.Status == ResolutionUnresolved {
		external.Status = ResolutionIncomplete
	}
	return external
}

// ResolveAssignmentTarget preserves the project resolver's variable lookup.
// A visible procedure may satisfy an expression read, but does not declare an
// assignment/loop target. Other historical target semantics remain unchanged.
func (r ValueResolver) ResolveAssignmentTarget(ref SymbolReference) SymbolResolution {
	if r.Project == nil {
		return SymbolResolution{Status: ResolutionIncomplete, Scope: ScopeUnresolved}
	}
	resolve := r.Project.ResolveSymbol
	if targets, ok := r.Project.(interface {
		ResolveAssignmentTarget(SymbolReference) SymbolResolution
	}); ok {
		resolve = targets.ResolveAssignmentTarget
	}
	result := resolve(ref)
	if result.Status != ResolutionUnresolved {
		return result
	}
	if r.External == nil {
		return SymbolResolution{Status: ResolutionIncomplete, Scope: ScopeUnresolved}
	}
	result = r.External(ref)
	if result.Status == ResolutionUnresolved {
		result.Status = ResolutionIncomplete
	}
	return result
}

// ResolveAssignmentTarget includes source-declared default instances, which
// support Set assignment, while retaining variable-only procedure filtering.
func (r SymbolResolver) ResolveAssignmentTarget(ref SymbolReference) SymbolResolution {
	// Keep the expression resolver's project-module visibility boundary.
	r.valueReference = true
	if r.defaultInstances[strings.ToLower(cleanIdentifier(ref.Name))] {
		return SymbolResolution{Status: ResolutionMatched, Scope: ScopeProject}
	}
	return r.ResolveSymbol(ref)
}

// ResolveValue accepts procedure and namespace references in addition to
// variables. ResolveSymbol intentionally retains its variable-only contract
// for existing data-flow consumers. A bare Function/Property Get can be an
// implicit invocation; lack of parentheses does not make it undeclared.
func (r SymbolResolver) ResolveValue(ref SymbolReference) SymbolResolution {
	r.valueReference = true
	if r.defaultInstances[strings.ToLower(cleanIdentifier(ref.Name))] {
		return SymbolResolution{Status: ResolutionMatched, Scope: ScopeProject}
	}
	result := r.ResolveSymbol(ref)
	if result.Status != ResolutionUnresolved && result.Status != ResolutionIncomplete {
		return result
	}
	if ref.Receiver {
		if _, exists := r.modules[strings.ToLower(cleanIdentifier(ref.Name))]; exists {
			return SymbolResolution{Status: ResolutionMatched, Scope: ScopeProject}
		}
	}
	caller := callerModule(ref.Caller)
	if caller == "" {
		caller = strings.TrimSpace(ref.Module)
	}
	entries := r.visibleForCaller(r.entriesByName(strings.ToLower(cleanIdentifier(ref.Name))), caller, callerProcedureName(ref.Caller))
	var candidates []Candidate
	for _, entry := range entries {
		if isProcedureSymbolKind(entry.Kind) || (ref.Receiver && strings.EqualFold(entry.Kind, "module") && strings.EqualFold(entry.moduleKind, "standard")) {
			candidates = append(candidates, entry.Candidate)
		}
	}
	if len(candidates) == 0 {
		kind := strings.ToLower(r.moduleKinds[strings.ToLower(caller)])
		if kind == "class" || kind == "form" || kind == "document" {
			result.Status = ResolutionIncomplete
		}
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
			if statement := statementByID(&proc, access.StatementID); statement != nil && statement.Control != nil {
				closer := false
				for _, target := range statement.Control.NextVariableRanges {
					closer = closer || target == access.Range
				}
				if closer {
					continue
				}
			}
			resolution, ok := view.resolvedAccessAt(pi, ai)
			if !ok || resolution.Resolution.Status != ResolutionUndeclared {
				continue
			}
			out = append(out, ResolutionDiagnostic{Code: "VB029", Symbol: access.Name, Message: "Variable " + access.Name + " is not declared. Add a Dim/Private/Public declaration or correct the identifier.", Range: access.Range})
		}
	}
	return out, ctx.Err()
}
