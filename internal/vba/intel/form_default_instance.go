package intel

import (
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
)

// explicitOwnedForm keeps this additional typed-positive path narrower than
// the existing project default-instance qualification. It never associates a
// sidecar, another open document, a FormSpec name, or a host Designer.
func explicitOwnedForm(doc Document) (userforms.Form, bool) {
	if !strings.EqualFold(doc.ModuleKind, "form") || !strings.EqualFold(filepath.Ext(doc.Path), ".frm") || hasConditionalDirectives(doc.Source) {
		return userforms.Form{}, false
	}
	form := userforms.Parse(doc.Source)
	if !form.Complete || form.Name == "" {
		return userforms.Form{}, false
	}
	nameCount, predeclaredCount := 0, 0
	rootKnown := false
	for line := range strings.SplitSeq(doc.Source, "\n") {
		left, right, assignment := strings.Cut(strings.TrimSpace(line), "=")
		fields := strings.Fields(left)
		if len(fields) == 3 && strings.EqualFold(fields[0], "Begin") && strings.EqualFold(fields[2], form.Name) {
			rootKnown = strings.EqualFold(fields[1], "VB.UserForm") || strings.EqualFold(fields[1], "{C62A69F0-16DC-11CE-9E98-00AA00574A4F}")
		}
		if !assignment || len(fields) != 2 || !strings.EqualFold(fields[0], "Attribute") {
			continue
		}
		switch {
		case strings.EqualFold(fields[1], "VB_Name"):
			nameCount++
			if !strings.EqualFold(strings.TrimSpace(right), `"`+form.Name+`"`) {
				return userforms.Form{}, false
			}
		case strings.EqualFold(fields[1], "VB_PredeclaredId"):
			predeclaredCount++
			if !strings.EqualFold(strings.TrimSpace(right), "True") {
				return userforms.Form{}, false
			}
		}
	}
	if !rootKnown || nameCount != 1 || predeclaredCount != 1 {
		return userforms.Form{}, false
	}
	seen := make(map[string]bool, len(form.Controls))
	for _, control := range form.Controls {
		key := strings.ToLower(control.Name)
		if seen[key] || strings.EqualFold(control.Name, form.Name) {
			return userforms.Form{}, false
		}
		seen[key] = true
	}
	parsed, closeParsed, err := parsedDocumentForDocument(doc)
	if err != nil {
		return userforms.Form{}, false
	}
	defer closeParsed()
	complete := false
	if err := parsed.Read(func(view ast.ParsedView) error {
		complete = !view.HasError && !view.HasMissing
		return nil
	}); err != nil || !complete {
		return userforms.Form{}, false
	}
	return form, true
}

func (a Analyzer) explicitOwnedFormReceiver(doc Document, base string, offset int, ctx *documentTypeContext) bool {
	if !strings.EqualFold(base, moduleNameForCurrentInstance(doc)) {
		return false
	}
	name := a.explicitFormPositiveName
	if !a.formControlsKnown {
		form, trusted := explicitOwnedForm(doc)
		if !trusted {
			return false
		}
		name = form.Name
	}
	if name == "" || !strings.EqualFold(base, name) {
		return false
	}
	var index *documentIndex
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
	procedure := ""
	if offset >= 0 {
		procedure = currentProcedureNameAt(doc, positionForDocumentByteOffset(doc, offset), ctx)
	}
	for _, sym := range index.symbolsByName[indexName(base)] {
		if !strings.EqualFold(sym.Kind, "module") && (offset < 0 || a.visibleDefinitionSymbol(doc, procedure, sym)) {
			return false
		}
	}
	return true
}

// singleFormControlStringArgument requires the entire parenthesized argument
// to be one closed VBA string literal before reusing the existing decoder.
// A quoted prefix, expression, extra argument or call cannot select metadata.
func singleFormControlStringArgument(args string) string {
	args = strings.TrimSpace(args)
	if len(args) < 4 || args[0] != '(' || args[len(args)-1] != ')' {
		return ""
	}
	value := strings.TrimSpace(args[1 : len(args)-1])
	if len(value) < 2 || value[0] != '"' {
		return ""
	}
	for i := 1; i < len(value); i++ {
		if value[i] == '\r' || value[i] == '\n' {
			return ""
		}
		if value[i] != '"' {
			continue
		}
		if i+1 < len(value) && value[i+1] == '"' {
			i++
			continue
		}
		if strings.TrimSpace(value[i+1:]) != "" {
			return ""
		}
		return firstStringArgument(value)
	}
	return ""
}
