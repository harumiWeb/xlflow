package intel

import (
	"fmt"
	"maps"
	"slices"
	"strings"
	"sync"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

// PositiveFormQueries is an API-only facade for explicit Me control positives.
// It deliberately has no diagnostic methods. It owns detached source/type data,
// not the caller's parsed tree or a shared semantic/index cache. Close releases
// its copies after in-flight queries complete; callers must not mutate input
// snapshots or the type DB while constructing the facade.
type PositiveFormQueries struct {
	mu       sync.RWMutex
	closed   bool
	analyzer Analyzer
	document Document
	binding  formPositiveBinding
}

// NewPositiveFormQueries binds a prepared view to a current caller-owned cohort.
// Well-formed but stale revisions produce a usable facade with withheld control
// metadata, rather than falling back to a saved sibling or another namespace.
// Each new request must use the producer's current revision/lifecycle. A facade
// already created for an older immutable cohort remains an older-cohort query.
// No production CLI/LSP adapter opts into this API automatically.
func (a Analyzer) NewPositiveFormQueries(current OwnedFormPairInput, view *FormPositiveView) (*PositiveFormQueries, error) {
	if view == nil {
		return nil, fmt.Errorf("positive form queries: a prepared explicit view is required")
	}
	stamp, err := ownedFormPairStamp(current)
	if err != nil {
		return nil, err
	}
	doc := current.Code
	doc.Snapshot = nil
	doc.ConditionalConstants = maps.Clone(doc.ConditionalConstants)
	doc.conditionalSource = nil
	a.SourceOnly = true
	a.DB = copyPositiveFormDB(a.DB)
	return &PositiveFormQueries{
		analyzer: a, document: doc,
		binding: formPositiveBinding{view: view, bound: stamp == view.stamp},
	}, nil
}

// Close is idempotent. Queries after Close return unknown/empty results. The
// prepared view and the caller's original documents and Analyzer remain usable.
func (q *PositiveFormQueries) Close() {
	if q == nil {
		return
	}
	q.mu.Lock()
	defer q.mu.Unlock()
	q.closed = true
	q.analyzer = Analyzer{}
	q.document = Document{}
	q.binding = formPositiveBinding{}
}

// ResolveAt resolves only explicit Me expressions at the existing line-start
// position contract. It adds no bare-name, alias, With or default-owner lookup.
func (q *PositiveFormQueries) ResolveAt(expr string, line int) (string, bool) {
	if q == nil {
		return "", false
	}
	q.mu.RLock()
	defer q.mu.RUnlock()
	if q.closed {
		return "", false
	}
	offset := byteOffsetForDocumentPosition(q.document, Position{Line: max(0, line)})
	return q.resolve(expr, offset)
}

func (q *PositiveFormQueries) resolve(expr string, offset int) (string, bool) {
	if q.analyzer.DB == nil {
		return "", false
	}
	expr = strings.TrimSpace(expr)
	if strings.HasSuffix(expr, ".") || !positiveFormBalancedExpression(expr) {
		return "", false
	}
	parts := splitMemberExpression(expr)
	if len(parts) == 0 || !strings.EqualFold(strings.TrimSpace(parts[0]), "Me") {
		return "", false
	}
	for _, part := range parts {
		if part == "" {
			return "", false
		}
	}
	state := &typeInferenceState{
		activeAssignments:    make(map[assignmentInferenceKey]struct{}),
		explicitFormPositive: true,
		formPositiveBinding:  &q.binding,
	}
	return q.analyzer.resolveDocumentExpressionTypeAtContextWithState(q.document, expr, offset, nil, state)
}

// Hover returns a member/control hover for an explicit Me expression. Unknown
// or unsupported receivers stay handled here and cannot borrow a global symbol.
// No open-document association or source substitution is performed.
func (q *PositiveFormQueries) Hover(pos Position) (*Hover, error) {
	if q == nil {
		return nil, nil
	}
	q.mu.RLock()
	defer q.mu.RUnlock()
	if q.closed || q.analyzer.DB == nil {
		return nil, nil
	}
	word, wordRange := WordAt(q.document.Source, pos)
	if word == "" {
		return nil, nil
	}
	line := lineAt(q.document.Source, pos.Line)
	start := byteIndexForUTF16(line, wordRange.Start.Character)
	if !positiveFormCodePrefix(line[:start]) {
		return nil, nil
	}
	before := strings.TrimRight(line[:start], " \t")
	if !strings.HasSuffix(before, ".") {
		return nil, nil
	}
	receiver := positiveFormReceiver(strings.TrimSuffix(before, "."))
	offset := byteOffsetForDocumentPosition(q.document, pos)
	if strings.EqualFold(receiver, "Me") {
		state := &typeInferenceState{formPositiveBinding: &q.binding}
		if control, ok := q.analyzer.controlForPositiveFormState(q.document, word, state, true); ok {
			return &Hover{Contents: variableHover(word, control.Type, "caller-owned UserForm control"), Range: wordRange}, nil
		}
	}
	receiverType, known := q.resolve(receiver, offset)
	if !known {
		return nil, nil
	}
	member, ok := q.analyzer.DB.ResolveMember(receiverType, word)
	if !ok {
		return nil, nil
	}
	return &Hover{Contents: memberHover(receiverType, member, q.analyzer.memberKind(receiverType, word)), Range: wordRange}, nil
}

// Completions returns TypeDB member candidates for explicit Me receivers, with
// owned UTF-16 replacement ranges. It does not add controls to the root Me list
// or add global/bare-name fallback when the receiver is unresolved.
func (q *PositiveFormQueries) Completions(pos Position) ([]Completion, error) {
	if q == nil {
		return nil, nil
	}
	q.mu.RLock()
	defer q.mu.RUnlock()
	if q.closed || q.analyzer.DB == nil {
		return nil, nil
	}
	line := lineAt(q.document.Source, pos.Line)
	prefix := utf16Prefix(line, pos.Character)
	if !positiveFormCodePrefix(prefix) {
		return nil, nil
	}
	memberPrefix := currentIdentifierPrefix(prefix)
	before := strings.TrimRight(prefix[:len(prefix)-len(memberPrefix)], " \t")
	if !strings.HasSuffix(before, ".") {
		return nil, nil
	}
	receiver := positiveFormReceiver(strings.TrimSuffix(before, "."))
	typ, known := q.resolve(receiver, byteOffsetForDocumentPosition(q.document, pos))
	if !known {
		return nil, nil
	}
	items := q.analyzer.memberCompletions(typ, memberPrefix)
	_, replace := WordAt(q.document.Source, pos)
	for index := range items {
		ownedRange := replace
		items[index].ReplaceRange = &ownedRange
	}
	return items, nil
}

func positiveFormCodePrefix(prefix string) bool {
	if commentStartIndex(prefix) >= 0 || insideOpenString(prefix) || positiveAssignmentPrefixStartsRemComment(prefix) || positiveFormConditionalRem(prefix) {
		return false
	}
	// Reuse the read-only lexical bounds for conditional branches as well as
	// colon statements. A Rem after Then/Else consumes the remaining text;
	// receiver extraction must not turn its contents into a code expression.
	_, codeEnd := defaultMemberStatementBounds(prefix)
	return codeEnd == len(prefix)
}

// Check branch-start Rem before the date-aware statement scan. Pairing a
// file-channel # with a later # inside its comment can otherwise hide Else Rem.
// This provider-only pass does not interpret hash delimiters or bind names.
func positiveFormConditionalRem(prefix string) bool {
	depth, quoted := 0, false
	for i := 0; i < len(prefix); i++ {
		ch := prefix[i]
		if ch == '"' {
			if quoted && i+1 < len(prefix) && prefix[i+1] == '"' {
				i++
				continue
			}
			quoted = !quoted
			continue
		}
		if quoted {
			continue
		}
		if ch == '(' {
			depth++
		} else if ch == ')' && depth > 0 {
			depth--
		}
		if depth != 0 || !isIdentStartRune(rune(ch)) {
			continue
		}
		if i > 0 {
			previous, _ := lastRune(prefix[:i])
			if isIdentRune(previous) || previous > 127 || previous == '.' || previous == '[' {
				continue
			}
		}
		start, end := i, i+1
		for end < len(prefix) && isIdentRune(rune(prefix[end])) {
			end++
		}
		i = end - 1
		if !strings.EqualFold(prefix[start:end], "then") && !strings.EqualFold(prefix[start:end], "else") {
			continue
		}
		previous := start - 1
		for previous >= 0 && (prefix[previous] == ' ' || prefix[previous] == '\t') {
			previous--
		}
		if previous >= 0 && prefix[previous] == '.' && !defaultMemberDecimalPoint(prefix[:previous]) {
			continue
		}
		if previous > 0 && prefix[previous] == '!' && (prefix[previous-1] == ' ' || prefix[previous-1] == '\t') {
			continue
		}
		rest := strings.TrimLeft(prefix[end:], " \t")
		if len(rest) >= 3 && strings.EqualFold(rest[:3], "rem") && (len(rest) == 3 || rest[3] == ' ' || rest[3] == '\t') {
			return true
		}
	}
	return false
}

// Keep the facade's explicit receiver without statement keywords or whitespace
// splitting inside calls. Candidates inside a call disappear when that call
// closes; its enclosing receiver remains. No source/global binding is inferred.
func positiveFormReceiver(prefix string) string {
	type candidate struct{ start, depth int }
	var candidates []candidate
	depth, inString := 0, false
	for index := 0; index < len(prefix); index++ {
		ch := prefix[index]
		if ch == '"' {
			if inString && index+1 < len(prefix) && prefix[index+1] == '"' {
				index++
				continue
			}
			inString = !inString
			continue
		}
		if inString {
			continue
		}
		switch ch {
		case '(':
			depth++
		case ')':
			depth--
			if depth < 0 {
				return ""
			}
			for len(candidates) > 0 && candidates[len(candidates)-1].depth > depth {
				candidates = candidates[:len(candidates)-1]
			}
		case ':':
			if depth == 0 {
				candidates = nil
			}
		}
		if index+2 > len(prefix) || !strings.EqualFold(prefix[index:index+2], "Me") {
			continue
		}
		if index > 0 {
			previous, _ := lastRune(prefix[:index])
			if !strings.ContainsRune(" \t=<>+-*/\\^&:,;(", previous) {
				continue
			}
			before := strings.TrimRight(prefix[:index], " \t")
			if strings.HasSuffix(before, ".") {
				continue
			}
		}
		after := strings.TrimLeft(prefix[index+2:], " \t")
		if after != "" && !strings.HasPrefix(after, ".") {
			continue
		}
		for len(candidates) > 0 && candidates[len(candidates)-1].depth >= depth {
			candidates = candidates[:len(candidates)-1]
		}
		candidates = append(candidates, candidate{index, depth})
	}
	if inString || len(candidates) == 0 || candidates[len(candidates)-1].depth != depth {
		return ""
	}
	return strings.TrimSpace(prefix[candidates[len(candidates)-1].start:])
}

func positiveFormBalancedExpression(expr string) bool {
	depth, inString := 0, false
	for index := 0; index < len(expr); index++ {
		switch expr[index] {
		case '"':
			if inString && index+1 < len(expr) && expr[index+1] == '"' {
				index++
			} else {
				inString = !inString
			}
		case '(':
			if !inString {
				depth++
			}
		case ')':
			if !inString {
				depth--
				if depth < 0 {
					return false
				}
			}
		}
	}
	return depth == 0 && !inString
}

// This private copy prevents caller DB aliases and returned result edits from
// changing an already prepared query. No shared DB/cache or diagnostic object is
// modified. Type-dependent queries still cannot prove absence from this copy.
func copyPositiveFormDB(db *vbadb.DB) *vbadb.DB {
	if db == nil {
		return nil
	}
	copyDB := *db
	copyDB.Types = maps.Clone(db.Types)
	for key, typ := range copyDB.Types {
		typ.Aliases = slices.Clone(typ.Aliases)
		typ.AssignableTo = slices.Clone(typ.AssignableTo)
		typ.Properties = copyPositiveFormMembers(typ.Properties)
		typ.Methods = copyPositiveFormMembers(typ.Methods)
		typ.Events = copyPositiveFormMembers(typ.Events)
		copyDB.Types[key] = typ
	}
	copyDB.Aliases = maps.Clone(db.Aliases)
	copyDB.Constants = maps.Clone(db.Constants)
	copyDB.ConstantCandidates = maps.Clone(db.ConstantCandidates)
	for key, values := range copyDB.ConstantCandidates {
		copyDB.ConstantCandidates[key] = slices.Clone(values)
	}
	copyDB.ProgIDs = maps.Clone(db.ProgIDs)
	copyDB.ProgIDNames = maps.Clone(db.ProgIDNames)
	copyDB.GlobalValues = maps.Clone(db.GlobalValues)
	copyDB.GlobalNames = maps.Clone(db.GlobalNames)
	copyDB.ValueNameGuards = slices.Clone(db.ValueNameGuards)
	return &copyDB
}

func copyPositiveFormMembers(members []vbadb.MemberInfo) []vbadb.MemberInfo {
	copyMembers := slices.Clone(members)
	for index := range copyMembers {
		copyMembers[index].Parameters = slices.Clone(copyMembers[index].Parameters)
	}
	return copyMembers
}
