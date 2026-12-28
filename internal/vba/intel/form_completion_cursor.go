package intel

import (
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/sourceinventory"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
	tree_sitter "github.com/tree-sitter/go-tree-sitter"
)

// formCursorCompletions admits only the two observed trailing-dot CST shapes.
// It does not repair source or publish a recovered tree to another consumer.
func (a Analyzer) formCursorCompletions(doc Document, pos Position) ([]Completion, bool) {
	if a.SourceOnly || a.DB == nil || a.RootDir == "" || !strings.EqualFold(doc.ModuleKind, "form") {
		return nil, false
	}
	line := lineAt(doc.Source, pos.Line)
	prefix := utf16Prefix(line, pos.Character)
	if !strings.HasSuffix(prefix, ".") || utf16Len(prefix) != pos.Character {
		return nil, false
	}
	// Candidate detection is not binding authority. Leave other receivers on
	// their existing completion path; only the raw CST below can admit Me.
	_, candidate, memberMode := memberCompletionContext(prefix)
	parts := splitMemberExpression(candidate)
	if !memberMode || len(parts) != 2 || !strings.EqualFold(strings.TrimSpace(parts[0]), "Me") {
		return nil, false
	}
	root := filepath.FromSlash(a.Config.Src.Forms)
	if !filepath.IsAbs(root) {
		root = filepath.Join(a.RootDir, root)
	}
	root, err := filepath.Abs(root)
	if err != nil {
		return nil, true
	}
	path, err := filepath.Abs(doc.Path)
	if err != nil || !pathInsideRoot(path, root) {
		return nil, false
	}
	if !strings.EqualFold(filepath.Ext(path), ".frm") &&
		(!strings.EqualFold(filepath.Ext(path), ".bas") || pathKey(filepath.Dir(path)) != pathKey(filepath.Join(root, "code"))) {
		return nil, false
	}
	if hasConditionalDirectives(doc.Source) || !positiveFormCodePrefix(prefix) ||
		doc.Snapshot != nil && (doc.Snapshot.Retired() || !doc.Snapshot.Matches(doc)) {
		return nil, true
	}
	parsed, closeParsed, err := parsedDocumentForDocument(doc)
	if err != nil {
		return nil, true
	}
	defer closeParsed()
	offset := byteOffsetForDocumentPosition(doc, pos)
	name, firstHop := "", ""
	valid, recoveries := true, 0
	strictComplete := false
	err = parsed.Read(func(v ast.ParsedView) error {
		if string(v.Source) != doc.Source {
			valid = false
			return nil
		}
		if !v.HasError && !v.HasMissing {
			strictComplete = true
			return nil
		}
		walkFormCursorNodes(v.Root, func(n *tree_sitter.Node) bool {
			if !n.IsError() && !n.IsMissing() {
				return true
			}
			recoveries++
			var site *tree_sitter.Node
			literal := false
			if n.IsError() && n.Utf8Text(v.Source) == "." && int(n.EndByte()) == offset {
				site = n
			} else if n.IsMissing() && n.Kind() == "identifier" && int(n.StartByte()) == offset && n.StartByte() == n.EndByte() {
				parent := n.Parent()
				if parent != nil && parent.Kind() == "implicit_member_expression" {
					site = parent.Parent()
					literal = true
				}
			}
			if site == nil || literal && (site.Kind() != "call_statement" || site.Utf8Text(v.Source) != ".") {
				valid = false
				return true
			}
			block := site.Parent()
			if block == nil || block.Kind() != "block" || block.Parent() == nil || block.Parent().Kind() != "sub_declaration" {
				valid = false
				return true
			}
			var previous *tree_sitter.Node
			for i := uint(0); i < block.NamedChildCount(); i++ {
				child := block.NamedChild(i)
				if child.StartByte() == site.StartByte() {
					break
				}
				previous = child
			}
			if previous == nil || previous.Kind() != "call_statement" || previous.EndByte() != site.StartByte() {
				valid = false
				return true
			}
			callee := previous.ChildByFieldName("callee")
			if callee == nil || callee.Kind() != "qualified_member_expression" {
				valid = false
				return true
			}
			receiver, member := callee.ChildByFieldName("receiver"), callee.ChildByFieldName("member")
			if receiver == nil || member == nil || receiver.Kind() != "identifier" || member.Kind() != "identifier" || !strings.EqualFold(receiver.Utf8Text(v.Source), "Me") {
				valid = false
				return true
			}
			firstHop = member.Utf8Text(v.Source)
			if literal {
				text := previous.Utf8Text(v.Source)
				if !strings.EqualFold(firstHop, "Controls") || int(callee.EndByte()) > int(previous.EndByte()) {
					valid = false
					return true
				}
				name = singleFormControlStringArgument(text[int(callee.EndByte()-previous.StartByte()):])
			} else if previous.EndByte() == callee.EndByte() {
				name = firstHop
			}
			return true
		})
		return nil
	})
	if err == nil && strictComplete {
		return nil, false
	}
	if err != nil || !valid || recoveries != 1 || name == "" {
		return nil, true
	}
	// Sequential reads of this immutable revision avoid a nested tree lease.
	syms, err := a.inspectDocumentSourceSymbols(doc, parsed)
	if err != nil {
		return nil, true
	}
	for _, sym := range syms {
		if sym.Parent == "" && sym.Kind != "module" && strings.EqualFold(sym.Name, firstHop) {
			return nil, true
		}
	}
	form := sourceinventory.FormControlProjection(a.RootDir, a.Config, doc.Path, doc.Source, a.ReadFormSource)
	if !form.Complete || !positiveFormNameAttributes(doc.Source, form.Name, false) {
		return nil, true
	}
	for _, control := range form.Controls {
		if strings.EqualFold(control.Name, name) {
			if typ, known := a.DB.ResolveType(control.Type); known {
				items := a.memberCompletions(typ.Name, "")
				for i := range items {
					r := Range{Start: pos, End: pos}
					items[i].ReplaceRange = &r
				}
				return items, true
			}
		}
	}
	return nil, true
}

// Unlike declaration walks, recovery admission must include anonymous missing
// punctuation as well as named nodes. Keep this local to the completion gate.
func walkFormCursorNodes(node *tree_sitter.Node, visit func(*tree_sitter.Node) bool) {
	if node == nil || !visit(node) {
		return
	}
	for i := uint(0); i < node.ChildCount(); i++ {
		walkFormCursorNodes(node.Child(i), visit)
	}
}
