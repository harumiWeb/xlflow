package ast_test

import (
	"fmt"
	"strings"
	"testing"

	vbaast "github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	tree_sitter "github.com/tree-sitter/go-tree-sitter"
)

// Keep this probe bounded; it does not model the full LSP request lifecycle.
func BenchmarkParserConsumerPrecedenceIR(b *testing.B) {
	var source strings.Builder
	for i := 0; i < 50; i++ {
		fmt.Fprintf(&source, "Sub Probe%d()\nDim result As Boolean\nresult = a = 1 Or b = 2 And c = 3\nDo\nCall Inside()\nLoop While Found = Not Negate\nEnd Sub\n", i)
	}
	input := []byte(source.String())
	b.ReportAllocs()
	b.SetBytes(int64(len(input)))
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		ir, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Main.bas"}, input)
		if err != nil || len(ir.Procedures) != 50 || ir.Parse.HasError || ir.Parse.HasMissing {
			b.Fatalf("IR: procedures=%d, error=%v", len(ir.Procedures), err)
		}
	}
}

// These assertions bind consumers to the public CST repairs in upstream
// v0.16-v0.18, not to VBA evaluation or coercion semantics.
func TestParserConsumerLogicalPrecedence(t *testing.T) {
	for _, tc := range []struct {
		name, statement, kind, left, right string
	}{
		{"value", "result = a = 1 Or b = 2 And c = 3", "logical_value_expression", "a = 1", "b = 2 And c = 3"},
		{"condition", "If True Or False And 1 = 2 Then Work", "condition_binary_expression", "True", "False And 1 = 2"},
		{"not condition", "If Not a = b Or c = d And e = f Then Work", "condition_binary_expression", "Not a = b", "c = d And e = f"},
		{"rhs not", "If a <> Not b And c Then Work", "condition_binary_expression", "a <> Not b", "c"},
	} {
		for _, eol := range []string{"\n", "\r\n"} {
			t.Run(tc.name+strings.ReplaceAll(eol, "\n", "LF"), func(t *testing.T) {
				source := strings.ReplaceAll("Option _\n Explicit\nSub Probe()\n' 日本語 😀\n"+tc.statement+"\nEnd Sub\n", "\n", eol)
				doc, err := vbaast.ParseDocument("Main.bas", []byte(source))
				if err != nil {
					t.Fatal(err)
				}
				defer doc.Close()
				ir, err := procedureir.BuildParsed(procedureir.BuildOptions{Path: "Main.bas"}, doc)
				if err != nil || !ir.OptionExplicit || ir.Parse.HasError || ir.Parse.HasMissing || len(ir.Procedures) != 1 {
					t.Fatalf("IR lost Option Explicit/procedure: %+v, %v", ir, err)
				}
				t.Logf("IR expressions=%+v", ir.Procedures[0].Expressions)
				if err := doc.Read(func(view vbaast.ParsedView) error {
					t.Logf("input=%q\nAST=%s", source, view.Root.ToSexp())
					var expr *tree_sitter.Node
					vbaast.Walk(view.Root, func(node *tree_sitter.Node) bool {
						if expr == nil && node.Kind() == tc.kind {
							expr = node
							return false
						}
						return expr == nil
					})
					if view.HasError || view.HasMissing || expr == nil || expr.NamedChildCount() != 2 {
						t.Fatalf("expected clean binary %s", tc.kind)
					}
					if left, right := expr.NamedChild(0).Utf8Text(view.Source), expr.NamedChild(1).Utf8Text(view.Source); left != tc.left || right != tc.right {
						t.Fatalf("operands=(%q, %q), want (%q, %q)", left, right, tc.left, tc.right)
					}
					for _, child := range []*tree_sitter.Node{expr.NamedChild(0), expr.NamedChild(1)} {
						r := vbaast.NodeRange(child)
						if source[r.StartByte:r.EndByte] != child.Utf8Text(view.Source) || r.StartLine != 5 || r.EndLine != 5 {
							t.Fatalf("operand lost byte/line range: %+v", r)
						}
					}
					return nil
				}); err != nil {
					t.Fatal(err)
				}
				expressions := ir.Procedures[0].Expressions
				var outer *procedureir.Expression
				byID := make(map[int]procedureir.Expression, len(expressions))
				for i := range expressions {
					byID[expressions[i].ID] = expressions[i]
					if outer == nil && expressions[i].SyntaxKind == tc.kind {
						outer = &expressions[i]
					}
				}
				if outer == nil || len(outer.Children) != 2 {
					t.Fatalf("IR lost binary children: %+v", expressions)
				}
				left, right := byID[outer.Children[0]], byID[outer.Children[1]]
				if left.Text != tc.left || right.Text != tc.right || left.ParentID != outer.ID || right.ParentID != outer.ID {
					t.Fatalf("IR binary ownership: outer=%+v left=%+v right=%+v", outer, left, right)
				}
			})
		}
	}
}

func TestParserConsumerLoopRHSNotOwnership(t *testing.T) {
	for _, condition := range []string{"Found = Not Negate", "Found = Not Check()"} {
		for _, eol := range []string{"\n", "\r\n"} {
			t.Run(condition+strings.ReplaceAll(eol, "\n", "LF"), func(t *testing.T) {
				source := strings.ReplaceAll("Sub Probe()\nDo\nCall Inside()\nLoop While "+condition+"\nCall After()\nEnd Sub\nSub Later()\nCall LaterTarget()\nEnd Sub\n", "\n", eol)
				ir, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Main.bas"}, []byte(source))
				if err != nil {
					t.Fatal(err)
				}
				t.Logf("input=%q\nIR=%+v", source, ir)
				if ir.Parse.HasError || ir.Parse.HasMissing || len(ir.Procedures) != 2 {
					t.Fatalf("loop recovery/procedure ownership: %+v", ir.Parse)
				}
				wantCalls := []string{"Inside", "After", "LaterTarget"}
				if strings.Contains(condition, "Check()") {
					wantCalls = []string{"Inside", "Check", "After", "LaterTarget"}
				}
				assertConsumerCalls(t, "Main.bas", source, wantCalls...)
				assertNoConsumerRecovery(t, "Main.bas", "standard", source)
			})
		}
	}
}
