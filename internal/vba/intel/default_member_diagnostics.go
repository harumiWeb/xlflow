package intel

import (
	"context"
	"fmt"
	"strings"
	"unicode"
	"unicode/utf8"

	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

// DefaultMemberDiagnosticContext is the protocol-neutral classification
// attached to default-member diagnostics. Analyzer adapters project the same
// values into the public finding envelope.
type DefaultMemberDiagnosticContext struct {
	Kind            string
	Binding         string
	ExpectedContext string
	Member          string
	Depth           int
}

// DefaultMemberDiagnosticsContext reports implicit value coercion, indexed
// default-member calls, unbound default-member access, and bang notation.
// It deliberately uses the existing revision-scoped document index so batch
// and realtime analysis share declaration shadowing and assignment inference.
func (a Analyzer) DefaultMemberDiagnosticsContext(ctx context.Context, doc Document) ([]Diagnostic, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if a.DB == nil {
		return nil, nil
	}
	if !a.Config.Analyze.DetectImplicitDefaultMemberAccess &&
		!a.Config.Analyze.DetectUnboundDefaultMemberAccess &&
		!a.Config.Analyze.DetectBangNotation {
		// Default-member classification is an opt-in analysis. Keep its
		// deterministic VBA249 extensions behind the same gate so the default
		// analyzer path does not pay for a source scan or surface a new policy.
		return nil, nil
	}
	doc = a.projectConditionalDocument(doc)
	resolver, ok := a.NewDocumentExpressionTypeResolver(doc)
	if !ok {
		return nil, nil
	}

	var out []Diagnostic
	seen := make(map[string]struct{})
	appendDiagnostic := func(diagnostic Diagnostic) {
		key := fmt.Sprintf("%s:%d:%d:%d:%d", diagnostic.Code, diagnostic.Range.Start.Line, diagnostic.Range.Start.Character, diagnostic.Range.End.Line, diagnostic.Range.End.Character)
		if _, exists := seen[key]; exists {
			return
		}
		seen[key] = struct{}{}
		out = append(out, diagnostic)
	}

	for index, logicalLine := range logicalLinesForCallAnalysis(doc.AnalysisSource()) {
		if index&0x3f == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		if a.Config.Analyze.DetectBangNotation {
			for _, access := range bangMemberAccesses(logicalLine.Text) {
				startLine, startColumn := logicalLine.positionForOffset(access.start)
				endLine, endColumn := logicalLine.positionForOffset(access.end)
				appendDiagnostic(Diagnostic{
					Code: "VBA255", Severity: "information", Source: "xlflow", Rule: "VBA255", Confidence: "high",
					Message:       fmt.Sprintf("Bang notation accesses %q through a stringly typed default member.", access.member),
					Range:         Range{Start: Position{Line: startLine, Character: startColumn}, End: Position{Line: endLine, Character: endColumn}},
					DefaultMember: &DefaultMemberDiagnosticContext{Kind: "bang", Binding: "unbound", ExpectedContext: "value", Member: access.member, Depth: 1},
				})
			}
		}
		if defaultMemberDeclarationLine(logicalLine.Text) {
			continue
		}

		for _, call := range callsOnLine(logicalLine.Text) {
			if !call.Parenthesized || strings.ContainsAny(call.Target, ".!") {
				continue
			}
			target := strings.TrimSpace(call.Target)
			if target == "" {
				continue
			}
			callRange := logicalLine.callRange(call)
			offset := byteOffsetForDocumentPosition(doc, callRange.Start)
			if a.visibleCallableSymbolAtContext(doc, target, offset, resolver.typeContext) {
				continue
			}
			if _, declared := a.visibleSymbolTypeInfoAtContext(doc, target, offset, resolver.typeContext); !declared {
				if _, global := a.DB.ResolveGlobal(target); global {
					// Range(...), Cells(...), and similar host globals are explicit
					// property calls, not calls to a value's default member.
					continue
				}
			}
			receiverType, resolved := resolver.ResolveDiagnosticAt(target, callRange.Start.Line)
			if !resolved {
				continue
			}
			initialized := a.defaultMemberReceiverInitialized(doc, target, offset, resolver.typeContext)
			if diagnostic, ok := a.defaultMemberDiagnostic(receiverType, "indexed", "value", callRange, target, len(call.Arguments), initialized); ok {
				appendDiagnostic(diagnostic)
			}
		}

		_, codeEnd := defaultMemberStatementBounds(logicalLine.Text)
		code := strings.TrimRight(logicalLine.Text[:codeEnd], " \t:")
		assignment := assignmentOperatorIndex(code)
		if assignment < 0 {
			continue
		}
		// A Case clause, label or preceding statement may share this line.
		// Only statement separators end the prefix; argument and literal
		// colons inside an array target must not hide its explicit Set.
		lhs := strings.TrimSpace(defaultMemberAssignmentPrefix(code[:assignment]))
		setUsed := len(lhs) > 3 && strings.EqualFold(lhs[:3], "set") &&
			(lhs[3] == ' ' || lhs[3] == '\t')
		if setUsed {
			continue
		}
		rhs := strings.TrimSpace(code[assignment+1:])
		// Keep the selected simple RHS when file output follows it.
		// Do not search for additional assignments on the logical line.
		if first, tail, ok := strings.Cut(rhs, ":"); ok && defaultMemberFileOutput(tail) && !disallowedValueAssignmentLHS(lhs) {
			rhs = strings.TrimSpace(first)
		}
		if !implicitValueCandidate(rhs) {
			continue
		}
		rhsStart := strings.Index(code[assignment+1:], rhs)
		if rhsStart < 0 {
			continue
		}
		rhsStart += assignment + 1
		startLine, startColumn := logicalLine.positionForOffset(rhsStart)
		endLine, endColumn := logicalLine.positionForOffset(rhsStart + len(rhs))
		typ, resolved := resolver.ResolveDiagnosticAt(rhs, startLine)
		if !resolved {
			continue
		}
		offset := byteOffsetForDocumentPosition(doc, Position{Line: startLine, Character: startColumn})
		initialized := a.defaultMemberReceiverInitialized(doc, rhs, offset, resolver.typeContext)
		if diagnostic, ok := a.defaultMemberDiagnostic(typ, "implicit", "value", Range{
			Start: Position{Line: startLine, Character: startColumn},
			End:   Position{Line: endLine, Character: endColumn},
		}, rhs, 0, initialized); ok {
			appendDiagnostic(diagnostic)
		}
	}
	return out, ctx.Err()
}

func defaultMemberAssignmentPrefix(text string) string {
	start, _ := defaultMemberStatementBounds(text)
	return text[start:]
}

func defaultMemberStatementBounds(text string) (int, int) {
	start, depth := 0, 0
	inString, inDate := false, false
	for i := 0; i < len(text); i++ {
		ch := text[i]
		if ch == '"' && !inDate {
			if inString && i+1 < len(text) && text[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
			continue
		}
		if inString {
			continue
		}
		// A trailing # on a numeric literal or identifier is a type
		// character, not the start of a date/time literal. A file-number
		// marker must not borrow its closing # from a string or expression.
		if ch == '#' && (inDate || (i == 0 || !isIdentRune(rune(text[i-1]))) && defaultMemberDateDelimiter(text[i+1:])) {
			inDate = !inDate
			continue
		}
		if inDate {
			continue
		}
		switch ch {
		case '(':
			depth++
		case ')':
			if depth > 0 {
				depth--
			}
		case ':':
			if depth == 0 && (i+1 == len(text) || text[i+1] != '=') {
				start = i + 1
			}
		default:
			if depth != 0 || !isIdentStartRune(rune(ch)) || i > 0 && (isIdentRune(rune(text[i-1])) || text[i-1] == '.' || text[i-1] == '[') {
				continue
			}
			end := i + 1
			for end < len(text) && isIdentRune(rune(text[end])) {
				end++
			}
			switch strings.ToLower(text[i:end]) {
			case "rem":
				if strings.TrimSpace(text[start:i]) == "" {
					return start, i
				}
			case "then", "else":
				previous := i - 1
				for previous >= 0 && (text[previous] == ' ' || text[previous] == '\t') {
					previous--
				}
				if previous >= 0 && text[previous] == '.' && !defaultMemberDecimalPoint(text[:previous]) {
					// A reserved member name may follow a dot across whitespace.
					// It does not begin a conditional statement's next branch.
					break
				}
				// With dictionary access and continued receivers may have
				// whitespace before "!". A Single suffix in "1! Else" cannot.
				if previous > start && text[previous] == '!' && (text[previous-1] == ' ' || text[previous-1] == '\t') {
					break
				}
				start = end
			}
			i = end - 1
		}
	}
	return start, len(text)
}

// In "1. Else" the dot belongs to a floating-point literal. Only
// inspect adjacent decimal digits, preserving names such as holder1.
func defaultMemberDecimalPoint(prefix string) bool {
	before := strings.TrimRight(prefix, "0123456789")
	if len(before) == len(prefix) {
		return false
	}
	r, _ := lastRune(before)
	// Preserve possible non-ASCII identifiers conservatively.
	return before == "" || (r < utf8.RuneSelf && !isIdentStartRune(r))
}

func defaultMemberFileOutput(text string) bool {
	text = strings.TrimSpace(text)
	return len(text) > 5 && (strings.EqualFold(text[:5], "Print") || strings.EqualFold(text[:5], "Write")) &&
		strings.HasPrefix(strings.TrimSpace(text[5:]), "#")
}

func defaultMemberDateDelimiter(afterHash string) bool {
	end := strings.IndexByte(afterHash, '#')
	if end <= 0 || strings.ContainsAny(afterHash[:end], "\"'()\r\n") {
		return false
	}
	// A time separator must precede decimal minutes or seconds.
	// A file marker cannot pair across ": Rem" with a comment hash.
	body := afterHash[:end]
	for {
		_, rest, found := strings.Cut(body, ":")
		if !found {
			return true
		}
		if !nextRuneIsDigit(strings.TrimLeftFunc(rest, unicode.IsSpace)) {
			return false
		}
		body = rest
	}
}

func (a Analyzer) visibleCallableSymbolAtContext(doc Document, name string, offset int, ctx *documentTypeContext) bool {
	position := positionForDocumentByteOffset(doc, offset)
	procedure := currentProcedureNameAt(doc, position, ctx)
	var symbols []Symbol
	if ctx != nil {
		if ctx.index != nil {
			symbols = ctx.index.symbolsByName[indexName(name)]
		} else {
			symbols = ctx.symbols
		}
	} else if index, ok := a.documentIndexFor(doc); ok {
		symbols = index.symbolsByName[indexName(name)]
	}
	for _, symbol := range symbols {
		if strings.EqualFold(symbol.Name, name) && strings.EqualFold(symbol.Kind, "function") && a.visibleDefinitionSymbol(doc, procedure, symbol) {
			return true
		}
	}
	return false
}

func defaultMemberDeclarationLine(line string) bool {
	line = strings.ToLower(strings.TrimSpace(line))
	for _, prefix := range []string{"dim ", "static ", "const ", "redim ", "public ", "private ", "friend ", "property ", "sub ", "function "} {
		if strings.HasPrefix(line, prefix) {
			return true
		}
	}
	return false
}

func (a Analyzer) defaultMemberDiagnostic(receiverType, kind, expected string, diagnosticRange Range, expression string, argumentCount int, receiverInitialized bool) (Diagnostic, bool) {
	receiverType = canonicalDiagnosticType(a.DB, receiverType)
	if lowConfidenceDiagnosticType(receiverType) {
		if !a.Config.Analyze.DetectUnboundDefaultMemberAccess {
			return Diagnostic{}, false
		}
		return Diagnostic{
			Code: "VBA254", Severity: "information", Source: "xlflow", Rule: "VBA254", Confidence: "medium",
			Message:       fmt.Sprintf("%s may invoke an unbound default member because its runtime object type is not known.", expression),
			Range:         diagnosticRange,
			DefaultMember: &DefaultMemberDiagnosticContext{Kind: kind, Binding: "unbound", ExpectedContext: expected, Depth: 1},
		}, true
	}

	member, depth, resultType, status := a.resolveDefaultMemberValueChain(receiverType, argumentCount)
	switch status {
	case defaultMemberKnown:
		if !a.Config.Analyze.DetectImplicitDefaultMemberAccess {
			return Diagnostic{}, false
		}
		if depth > 1 {
			kind = "recursive"
		}
		return Diagnostic{
			Code: "VBA253", Severity: "warning", Source: "xlflow", Rule: "VBA253", Confidence: "high",
			Message:       fmt.Sprintf("%s implicitly invokes default member %q and produces %s.", expression, member, resultType),
			Range:         diagnosticRange,
			DefaultMember: &DefaultMemberDiagnosticContext{Kind: kind, Binding: "known", ExpectedContext: expected, Member: member, Depth: depth},
		}, true
	case defaultMemberUnbound:
		if !a.Config.Analyze.DetectUnboundDefaultMemberAccess {
			return Diagnostic{}, false
		}
		return Diagnostic{
			Code: "VBA254", Severity: "information", Source: "xlflow", Rule: "VBA254", Confidence: "medium",
			Message:       fmt.Sprintf("%s may require an unbound default-member chain to produce a value.", expression),
			Range:         diagnosticRange,
			DefaultMember: &DefaultMemberDiagnosticContext{Kind: kind, Binding: "unbound", ExpectedContext: expected, Member: member, Depth: max(1, depth)},
		}, true
	case defaultMemberInvalid:
		if !a.Config.Analyze.DetectDeterministicRuntimeErrors || !receiverInitialized {
			return Diagnostic{}, false
		}
		return Diagnostic{
			Code: "VBA249", Severity: "error", Source: "xlflow", Rule: "VBA249", Confidence: "high",
			Message:       fmt.Sprintf("%s cannot produce the required value because %s has no usable default member.", expression, receiverType),
			Range:         diagnosticRange,
			DefaultMember: &DefaultMemberDiagnosticContext{Kind: kind, Binding: "invalid", ExpectedContext: expected, Member: member, Depth: max(1, depth)},
		}, true
	case defaultMemberCycle:
		if !a.Config.Analyze.DetectDeterministicRuntimeErrors || !receiverInitialized {
			return Diagnostic{}, false
		}
		return Diagnostic{
			Code: "VBA249", Severity: "error", Source: "xlflow", Rule: "VBA249", Confidence: "high",
			Message:       fmt.Sprintf("%s cannot produce the required value because its default-member chain is cyclic.", expression),
			Range:         diagnosticRange,
			DefaultMember: &DefaultMemberDiagnosticContext{Kind: "recursive", Binding: "invalid", ExpectedContext: expected, Member: member, Depth: max(1, depth)},
		}, true
	default:
		return Diagnostic{}, false
	}
}

func (a Analyzer) defaultMemberReceiverInitialized(doc Document, name string, offset int, ctx *documentTypeContext) bool {
	index := (*documentIndex)(nil)
	if ctx != nil {
		index = ctx.index
	}
	if index == nil {
		var ok bool
		index, ok = a.documentIndexFor(doc)
		if !ok || index == nil {
			return false
		}
	}
	position := positionForDocumentByteOffset(doc, offset)
	procedure := currentProcedureNameAt(doc, position, ctx)
	assignment, ok := index.nearestAssignment(name, procedure, position)
	if !ok {
		return false
	}
	if match := newAssignmentExprRe.FindStringSubmatch(assignment.expression); len(match) == 2 {
		return true
	}
	return len(createObjectExprRe.FindStringSubmatch(assignment.expression)) == 2
}

type defaultMemberStatus uint8

const (
	defaultMemberUnknown defaultMemberStatus = iota
	defaultMemberKnown
	defaultMemberUnbound
	defaultMemberInvalid
	defaultMemberCycle
)

func (a Analyzer) resolveDefaultMemberValueChain(typeName string, initialArgumentCount int) (member string, depth int, resultType string, status defaultMemberStatus) {
	seen := make(map[string]struct{})
	current := canonicalDiagnosticType(a.DB, typeName)
	for current != "" {
		if lowConfidenceDiagnosticType(current) {
			if depth > 0 {
				return member, depth, current, defaultMemberKnown
			}
			return member, depth, current, defaultMemberUnbound
		}
		if valueDefaultMemberType(current) {
			if depth == 0 {
				return "", 0, current, defaultMemberUnknown
			}
			return member, depth, current, defaultMemberKnown
		}
		key := strings.ToLower(current)
		if _, exists := seen[key]; exists {
			return member, depth, current, defaultMemberCycle
		}
		seen[key] = struct{}{}
		if a.ProjectDefaultTypes[key] {
			candidate, ok := a.ProjectDefaultMembers[key]
			if !ok {
				return member, depth, current, defaultMemberInvalid
			}
			argumentCount := 0
			if depth == 0 {
				argumentCount = initialArgumentCount
			}
			if !defaultMemberAcceptsArguments(candidate, argumentCount) {
				return member, depth, current, defaultMemberUnknown
			}
			if depth == 0 {
				member = candidate.Name
			}
			depth++
			if candidate.ReturnType == "" {
				return member, depth, "", defaultMemberUnbound
			}
			current = canonicalDiagnosticType(a.DB, candidate.ReturnType)
			continue
		}
		typ, ok := a.DB.ResolveType(current)
		if !ok {
			return member, depth, current, defaultMemberUnbound
		}
		if valueDefaultMemberKind(typ.Kind) {
			if depth == 0 {
				return "", 0, current, defaultMemberUnknown
			}
			return member, depth, current, defaultMemberKnown
		}
		candidate, ok, ambiguous := uniqueDefaultMember(typ)
		if !ok {
			if a.defaultMemberTypeHasAbsenceEvidence(typ, ambiguous) {
				return member, depth, current, defaultMemberInvalid
			}
			return member, depth, current, defaultMemberUnknown
		}
		argumentCount := 0
		if depth == 0 {
			argumentCount = initialArgumentCount
		}
		if !defaultMemberAcceptsArguments(candidate, argumentCount) {
			return member, depth, current, defaultMemberUnknown
		}
		if depth == 0 {
			member = candidate.Name
		}
		depth++
		if candidate.ReturnType == "" {
			return member, depth, "", defaultMemberUnbound
		}
		current = canonicalDiagnosticType(a.DB, candidate.ReturnType)
	}
	return member, depth, current, defaultMemberUnbound
}

func defaultMemberAcceptsArguments(member vbadb.MemberInfo, argumentCount int) bool {
	minimum := 0
	maximum := len(member.Parameters)
	for _, parameter := range member.Parameters {
		if parameter.ParamArray {
			maximum = -1
			continue
		}
		if !parameter.Optional {
			minimum++
		}
	}
	return argumentCount >= minimum && (maximum < 0 || argumentCount <= maximum)
}

// Scoped namespace incompleteness does not invalidate an already selected
// generated receiver's member metadata. Preserve legacy artifact-health gating
// and never relax scoped ambiguity into a proof that no default exists.
func (a Analyzer) defaultMemberTypeHasAbsenceEvidence(typ vbadb.TypeInfo, ambiguous bool) bool {
	// A TypeLib coclass exports its own functions, not the unexpanded default
	// interface. Empty coclass members therefore cannot prove default absence.
	if strings.EqualFold(typ.Kind, "class") {
		return false
	}
	if !strings.EqualFold(typ.Source, "typelib") || !strings.EqualFold(typ.Confidence, "generated") {
		return false
	}
	if !a.TypeDBResolutionIncomplete {
		return true
	}
	if ambiguous || a.ValueSymbols == nil {
		return false
	}
	selected := a.ValueSymbols.Resolve(typ.Name, typedb.SymbolType)
	return selected.State == typedb.Resolved && selected.Type != nil && strings.EqualFold(selected.Type.Name, typ.Name) &&
		strings.EqualFold(selected.Type.Source, "typelib") && strings.EqualFold(selected.Type.Confidence, "generated")
}

func uniqueDefaultMember(typ vbadb.TypeInfo) (vbadb.MemberInfo, bool, bool) {
	var candidates []vbadb.MemberInfo
	for _, candidate := range append(append([]vbadb.MemberInfo{}, typ.Properties...), typ.Methods...) {
		if candidate.Default || typ.DefaultMember != "" && strings.EqualFold(candidate.Name, typ.DefaultMember) {
			candidates = append(candidates, candidate)
		}
	}
	if len(candidates) == 0 && typ.DefaultMember != "" {
		return vbadb.MemberInfo{Name: typ.DefaultMember, ReturnType: typ.DefaultMemberType, Default: true}, true, false
	}
	if len(candidates) != 1 {
		return vbadb.MemberInfo{}, false, len(candidates) > 1
	}
	return candidates[0], true, false
}

func valueDefaultMemberType(typeName string) bool {
	switch strings.ToLower(strings.TrimSpace(typeName)) {
	case "boolean", "byte", "currency", "date", "decimal", "double", "integer", "long", "longlong", "longptr", "single", "string":
		return true
	default:
		return false
	}
}

func valueDefaultMemberKind(kind string) bool {
	return strings.EqualFold(strings.TrimSpace(kind), "enum")
}

func implicitValueCandidate(expression string) bool {
	expression = strings.TrimSpace(expression)
	if expression == "" || strings.ContainsAny(expression, "!()") {
		return false
	}
	for _, r := range expression {
		if r == '.' || r == '_' || r >= '0' && r <= '9' || r >= 'A' && r <= 'Z' || r >= 'a' && r <= 'z' {
			continue
		}
		return false
	}
	// An explicit member already names the value/property being requested.
	return !strings.Contains(expression, ".")
}

type bangMemberAccess struct {
	member     string
	start, end int
}

func bangMemberAccesses(line string) []bangMemberAccess {
	if commentStart := commentStartIndex(line); commentStart >= 0 {
		line = line[:commentStart]
	}
	masked := codeWithoutStringLiterals(line)
	trimmed := strings.TrimSpace(masked)
	if strings.EqualFold(trimmed, "rem") || len(trimmed) > 4 && strings.EqualFold(trimmed[:4], "rem ") {
		return nil
	}
	var out []bangMemberAccess
	for index := 1; index+1 < len(masked); index++ {
		if masked[index] != '!' {
			continue
		}
		left := index - 1
		for left >= 0 && (masked[left] == ' ' || masked[left] == '\t') {
			left--
		}
		right := index + 1
		for right < len(masked) && (masked[right] == ' ' || masked[right] == '\t') {
			right++
		}
		if left < 0 || right >= len(masked) || (!isIdentRune(rune(masked[left])) && masked[left] != ')') || !isIdentStartRune(rune(masked[right])) {
			continue
		}
		end := right + 1
		for end < len(masked) && isIdentRune(rune(masked[end])) {
			end++
		}
		out = append(out, bangMemberAccess{member: line[right:end], start: index, end: end})
	}
	return out
}
