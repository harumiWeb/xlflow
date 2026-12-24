package intel

import "strings"

type sourceMemberBinding uint8

const (
	sourceMemberDefault sourceMemberBinding = iota
	sourceMemberValue
	sourceMemberCall
	sourceMemberType
	sourceMemberSet
	sourceMemberNew
)

// Classify the expression before the qualifier, not the identifier after its
// dot. A UDT is meaningful after As, while a Sub cannot produce an RHS value.
func sourceMemberContext(prefix, receiver, member string, pos Position) sourceMemberBinding {
	before := strings.TrimSuffix(prefix, member)
	before = strings.TrimSuffix(strings.TrimRight(before, " \t"), ".")
	before = strings.TrimSuffix(before, receiver)
	if endsWithTypeIntro(strings.TrimRight(before, " \t")) {
		fields := strings.Fields(before)
		if strings.EqualFold(fields[len(fields)-1], "New") {
			return sourceMemberNew
		}
		return sourceMemberType
	}
	if _, _, ok := callCompletionContext(before, pos); ok {
		return sourceMemberCall
	}
	if _, _, ok := setRHSCompletionContext(before, pos); ok {
		return sourceMemberSet
	}
	if _, _, ok := valueRHSCompletionContext(before, pos); ok {
		return sourceMemberValue
	}
	if _, _, ok := conditionCompletionContext(before, pos); ok {
		return sourceMemberValue
	}
	if _, _, ok := forEachInCompletionContext(before, pos); ok {
		return sourceMemberValue
	}
	statements := splitRecoveryStatements(before)
	statement := strings.ToLower(strings.TrimSpace(statements[len(statements)-1]))
	if statement == "" || strings.HasSuffix(statement, " then") || statement == "else" || strings.HasSuffix(statement, " else") {
		return sourceMemberDefault
	}
	if strings.HasSuffix(statement, " then call") || strings.HasSuffix(statement, " else call") {
		return sourceMemberCall
	}
	// Operators and call arguments still require values even when the module
	// is not the first expression on an assignment's RHS.
	return sourceMemberValue
}

func standardModuleQualifier(sym Symbol) bool {
	return strings.EqualFold(sym.Kind, "module") && strings.EqualFold(sym.ModuleKind, "standard")
}

func sourceValueQualifier(sym Symbol) bool {
	return standardModuleQualifier(sym) || (strings.EqualFold(sym.Kind, "module") &&
		(strings.EqualFold(sym.ModuleKind, "document") || strings.EqualFold(sym.ModuleKind, "form") || sym.PredeclaredID))
}

// Qualifiers share the value namespace. Locals/parameters and declarations in
// the requesting module take precedence over foreign module or Enum names.
// This filter belongs to completion: it does not change diagnostic binding.
func (a Analyzer) completionScopeSymbols(doc Document, procedure string, syms []Symbol) []Symbol {
	shadowed := make(map[string]bool)
	localValues := make(map[string]bool)
	enums := make(map[string]bool)
	for _, sym := range syms {
		if isLocalSymbol(sym) && a.sameDocumentSymbol(doc, sym) && a.visibleCompletionSymbol(doc, procedure, sym) {
			localValues[strings.ToLower(sym.Name)] = true
		}
		if strings.EqualFold(sym.Kind, "enum") && a.sameDocumentSymbol(doc, sym) {
			enums[strings.ToLower(sym.Name)] = true
		}
		if !strings.EqualFold(sym.Kind, "module") && !strings.EqualFold(sym.Kind, "enum") && !strings.EqualFold(sym.Kind, "type") &&
			a.sameDocumentSymbol(doc, sym) && a.visibleCompletionSymbol(doc, procedure, sym) {
			shadowed[strings.ToLower(sym.Name)] = true
		}
	}
	out := make([]Symbol, 0, len(syms))
	for _, sym := range syms {
		// Typed Designer projections must not win before a visible local or
		// parameter. Keep their established marker and the general scope rules.
		if strings.EqualFold(sym.Kind, "field") && sym.ModuleKind == "" && sym.Visibility == "" && sym.Parent == "" && sym.ReturnType != "" && a.sameDocumentSymbol(doc, sym) && localValues[strings.ToLower(sym.Name)] {
			continue
		}
		if strings.EqualFold(sym.Kind, "module") && enums[strings.ToLower(sym.Name)] {
			continue
		}
		if (strings.EqualFold(sym.Kind, "module") || strings.EqualFold(sym.Kind, "enum")) && shadowed[strings.ToLower(sym.Name)] {
			continue
		}
		out = append(out, sym)
	}
	return out
}

func completionTypeSymbols(syms []Symbol) []Symbol {
	out := make([]Symbol, 0, len(syms))
	for _, sym := range syms {
		if typeSymbolCompletion(sym) || standardModuleQualifier(sym) {
			out = append(out, sym)
		}
	}
	return out
}

func (a Analyzer) completionTypeScopeSymbols(doc Document, syms []Symbol) []Symbol {
	syms = completionTypeSymbols(syms)
	localTypes := make(map[string]bool)
	for _, sym := range syms {
		if !strings.EqualFold(sym.Kind, "module") && a.sameDocumentSymbol(doc, sym) {
			localTypes[strings.ToLower(sym.Name)] = true
		}
	}
	out := make([]Symbol, 0, len(syms))
	for _, sym := range syms {
		if localTypes[strings.ToLower(sym.Name)] && (strings.EqualFold(sym.Kind, "module") || !a.sameDocumentSymbol(doc, sym)) {
			continue
		}
		out = append(out, sym)
	}
	return out
}

func (a Analyzer) sourceQualifierCompletions(doc Document, pos Position, open []Document, receiver, prefix string, binding sourceMemberBinding) ([]Completion, bool, error) {
	// Source module and Enum names are simple identifiers. Instance chains keep
	// their existing TypeDB path; this is not a general source member resolver.
	if strings.ContainsAny(receiver, "() ") {
		return nil, false, nil
	}
	module := ""
	if parts := strings.Split(receiver, "."); len(parts) == 2 {
		if binding == sourceMemberType {
			return nil, true, nil
		}
		// VBA accepts Module.Enum.Member in value expressions, but rejects
		// Module.Enum in As declarations. Resolve only this known chain.
		outer, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: parts[0], Mode: WorkspaceSymbolQueryExact})
		if err != nil {
			return nil, false, err
		}
		procedure := currentProcedureNameForDocument(doc, pos)
		for _, sym := range a.completionScopeSymbols(doc, procedure, outer) {
			if standardModuleQualifier(sym) {
				module = sym.Module
			}
		}
		if module == "" {
			return nil, false, nil
		}
		receiver = parts[1]
	} else if len(parts) != 1 {
		return nil, false, nil
	}
	syms, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: receiver, Mode: WorkspaceSymbolQueryExact, TypeNamespace: binding == sourceMemberType || binding == sourceMemberNew})
	if err != nil {
		return nil, false, err
	}
	procedure := currentProcedureNameForDocument(doc, pos)
	if binding == sourceMemberType || binding == sourceMemberNew {
		syms = a.completionTypeScopeSymbols(doc, syms)
	}
	var qualifier *Symbol
	qualifierRank := 4
	ambiguous := false
	matched := false
	candidates := syms
	if module == "" && binding != sourceMemberType && binding != sourceMemberNew {
		candidates = a.completionScopeSymbols(doc, procedure, syms)
	}
	for _, sym := range candidates {
		if !strings.EqualFold(sym.Name, receiver) || !a.visibleCompletionSymbol(doc, procedure, sym) || (module != "" && (!strings.EqualFold(sym.Module, module) || !strings.EqualFold(sym.Kind, "enum"))) {
			continue
		}
		matched = true
		if sourceValueQualifier(sym) || strings.EqualFold(sym.Kind, "enum") {
			rank := 3 // Foreign Enum: below project module names.
			if strings.EqualFold(sym.Kind, "module") {
				rank = 2
			} else if a.sameDocumentSymbol(doc, sym) {
				rank = 1
			}
			if rank < qualifierRank {
				candidate := sym
				qualifier, qualifierRank, ambiguous = &candidate, rank, false
			} else if rank == qualifierRank && locationKey(qualifier.File, qualifier.Selection) != locationKey(sym.File, sym.Selection) {
				ambiguous = true
			}
		} else {
			// A value (including Variant/Object), ordinary class or UDT must
			// never fall through to an unrelated module/COM namespace.
			if a.sameDocumentSymbol(doc, sym) && (!strings.EqualFold(sym.Kind, "type") || binding == sourceMemberType) {
				if binding == sourceMemberType || binding == sourceMemberNew {
					return nil, true, nil
				}
				// The scoped query already parsed this declaration. Reuse its
				// explicit type instead of parsing the current procedure twice.
				if sym.ReturnType != "" && !isObjectFallbackType(sym.ReturnType) {
					return a.memberCompletions(sym.ReturnType, prefix), true, nil
				}
				return a.sourceValueMemberCompletions(doc, pos, receiver, prefix), true, nil
			}
		}
	}
	if ambiguous {
		return nil, true, nil
	}
	if qualifier == nil {
		// A shadowed qualifier was removed above; block namespace fallback.
		if matched && binding != sourceMemberType && binding != sourceMemberNew {
			return a.sourceValueMemberCompletions(doc, pos, receiver, prefix), true, nil
		}
		return nil, matched, nil
	}
	if binding == sourceMemberNew {
		return nil, true, nil
	}
	members, err := a.interactiveWorkspaceSymbolsQuery(doc, pos, open, WorkspaceSymbolQuery{Text: qualifier.Module, Mode: WorkspaceSymbolQueryModule})
	if err != nil {
		return nil, true, err
	}
	enum := strings.EqualFold(qualifier.Kind, "enum")
	var out []Completion
	for _, sym := range members {
		if !strings.EqualFold(sym.Module, qualifier.Module) || !a.visibleCompletionSymbol(doc, procedure, sym) || !completionMatches(sym.Name, prefix) {
			continue
		}
		if enum {
			if binding == sourceMemberType || binding == sourceMemberCall || binding == sourceMemberSet ||
				!strings.EqualFold(sym.Kind, "enum_member") || !strings.EqualFold(sym.Parent, qualifier.Name) {
				continue
			}
		} else {
			if (strings.EqualFold(sym.Visibility, "Private") && !a.sameDocumentSymbol(doc, sym)) || (sym.Parent != "" && !strings.EqualFold(sym.Kind, "enum_member")) {
				continue
			}
			allowed := false
			switch binding {
			case sourceMemberType:
				allowed = standardModuleQualifier(*qualifier) && strings.EqualFold(sym.Kind, "type")
			case sourceMemberCall:
				allowed = callableCompletionSymbol(sym)
			case sourceMemberSet:
				allowed = !strings.EqualFold(sym.Kind, "module") && setRHSCompletionSymbol(sym)
			case sourceMemberValue:
				allowed = valueRHSCompletionSymbol(sym) || strings.EqualFold(sym.Kind, "enum")
			default:
				allowed = valueRHSCompletionSymbol(sym) || callableCompletionSymbol(sym) || strings.EqualFold(sym.Kind, "enum") || strings.EqualFold(sym.Kind, "property_let") || strings.EqualFold(sym.Kind, "property_set")
			}
			if !allowed {
				continue
			}
		}
		replace := Range{Start: Position{Line: pos.Line, Character: pos.Character - utf16Len(prefix)}, End: pos}
		out = append(out, Completion{Label: sym.Name, Kind: completionKindForSourceSymbol(sym), Detail: sym.Detail, ReplaceRange: &replace})
	}
	return uniqueCompletions(out), true, nil
}

func (a Analyzer) sourceValueMemberCompletions(doc Document, pos Position, receiver, prefix string) []Completion {
	if typ, ok := a.resolveMemberCompletionReceiverType(doc, pos, receiver); ok {
		return a.memberCompletions(typ, prefix)
	}
	return nil
}
