package intel

import "strings"

// positiveAssignmentExpression leaves the shared physical-line assignment index
// intact. Only positive queries recover an explicitly continued, owned RHS.
func (idx *documentIndex) positiveAssignmentExpression(assignment typedAssignment, lookupOffset int) string {
	start := assignment.offset
	if start < 0 || start >= len(idx.source) {
		return assignment.expression
	}
	line := positionForSourceMap(idx.source, idx.lineStarts, idx.lineEnds, start).Line
	if line < 0 || line >= len(idx.lineStarts) {
		return assignment.expression
	}
	// The shared index can capture a Set inside a comment. Only positive
	// continuation recovery checks the code prefix before its indexed RHS.
	prefix := idx.source[idx.lineStarts[line]:start]
	if len(stripLineComment(prefix)) != len(prefix) || positiveAssignmentPrefixStartsRemComment(prefix) {
		return assignment.expression
	}
	var expression strings.Builder
	continued := false
	for start < len(idx.source) && line >= 0 && line < len(idx.lineEnds) {
		end := idx.lineEnds[line]
		if end < start || end > len(idx.source) {
			return assignment.expression
		}
		raw := strings.TrimSuffix(idx.source[start:end], "\r")
		code := stripLineComment(raw)
		statements := splitRecoveryStatements(code)
		fragment := strings.TrimRight(statements[0], " \t")
		if len(statements) > 1 || !hasExplicitContinuation(fragment) {
			if !continued {
				return assignment.expression
			}
			fragmentEnd := end
			if len(statements) > 1 {
				fragmentEnd = start + len(fragment)
			}
			if fragmentEnd > lookupOffset || !positiveAssignmentQuotesClosed(fragment) {
				return assignment.expression
			}
			expression.WriteString(fragment)
			return expression.String()
		}
		// Do not treat an underscore inside a string or before a comment as a
		// proven continuation, or acquire text outside this assignment's scope.
		if end > lookupOffset || len(code) != len(raw) || !positiveAssignmentQuotesClosed(fragment) ||
			assignment.procedure == "" || (!continued && line != assignment.position.Line) ||
			!strings.EqualFold(procedureNameAt(idx.procedures, idx.procedureLines, Position{Line: line}), assignment.procedure) {
			return assignment.expression
		}
		expression.WriteString(trimExplicitContinuation(fragment))
		expression.WriteByte(' ')
		continued = true
		line++
		if line >= len(idx.lineStarts) {
			return assignment.expression
		}
		start = idx.lineStarts[line]
		if !strings.EqualFold(procedureNameAt(idx.procedures, idx.procedureLines, Position{Line: line}), assignment.procedure) {
			return assignment.expression
		}
	}
	return assignment.expression
}

// This only scopes the recovery adapter. The existing resolver must still
// establish the form receiver and validate the entire Controls key.
func meControlAssignment(expression string) bool {
	parts := splitMemberExpression(expression)
	if len(parts) < 2 || !strings.EqualFold(strings.TrimSpace(parts[0]), "Me") {
		return false
	}
	member, _, called := strings.Cut(parts[1], "(")
	return called && strings.EqualFold(strings.TrimSpace(member), "Controls")
}

func positiveAssignmentPrefixStartsRemComment(prefix string) bool {
	for _, statement := range splitRecoveryStatements(prefix) {
		word := strings.TrimSpace(statement)
		if len(word) < 3 || !strings.EqualFold(word[:3], "rem") {
			continue
		}
		// Rem consumes the rest of the physical line, including later colons.
		if len(word) == 3 || word[3] == ' ' || word[3] == '\t' {
			return true
		}
	}
	return false
}

func positiveAssignmentQuotesClosed(text string) bool {
	quoted := false
	for i := 0; i < len(text); i++ {
		if text[i] != '"' {
			continue
		}
		if quoted && i+1 < len(text) && text[i+1] == '"' {
			i++
			continue
		}
		quoted = !quoted
	}
	return !quoted
}
