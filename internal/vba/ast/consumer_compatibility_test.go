package ast_test

import (
	"slices"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/lint"
	vbaast "github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/calls"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/symbols"
	"github.com/harumiWeb/xlflow/internal/vbafmt"
	tree_sitter "github.com/tree-sitter/go-tree-sitter"
)

// Exercise the public consumers as well as the changed CST. A recovery-free
// tree alone does not protect against attributes silently becoming calls.
func TestParserConsumerCaseConditions(t *testing.T) {
	t.Parallel()
	for _, tc := range []struct {
		value string
		kind  string
	}{
		{"a > 1 And b < 2", "condition_binary_expression"},
		{"LeftValue() > 1 And RightValue() < 2", "condition_binary_expression"},
		{"a > 1 Or b < 2", "condition_binary_expression"},
		{"a > 1 Or b < 2 And c = 3", "condition_binary_expression"},
		{"(a > 1) And (b < 2)", "condition_binary_expression"},
		{"(a > 1 And b < 2)", "parenthesized_condition_expression"},
		{"(a)", "parenthesized_condition_expression"},
		{"(1 + 2)", "parenthesized_condition_expression"},
		{"obj Is Nothing", "comparison_expression"},
		{"Is > 10", "number_literal"},
		{"1 To 5", "number_literal"},
		{"5", "number_literal"},
	} {
		t.Run(tc.value, func(t *testing.T) {
			source := "Sub Probe()\nSelect Case True\nCase " + tc.value + "\nCall Work(1)\nEnd Select\nEnd Sub\n"
			doc, err := vbaast.ParseDocument("Main.bas", []byte(source))
			if err != nil {
				t.Fatal(err)
			}
			defer doc.Close()
			if err := doc.Read(func(view vbaast.ParsedView) error {
				if view.Root.HasError() {
					t.Fatalf("unexpected recovery: %s", view.Root.ToSexp())
				}
				var value *tree_sitter.Node
				vbaast.Walk(view.Root, func(node *tree_sitter.Node) bool {
					if node.Kind() == "case_expression" {
						value = node.NamedChild(0)
						return false
					}
					return true
				})
				if value == nil || value.Kind() != tc.kind {
					t.Fatalf("Case value should be %s: %s", tc.kind, view.Root.ToSexp())
				}
				if strings.Contains(tc.value, " Or ") && strings.Contains(tc.value, " And ") {
					right := value.NamedChild(1)
					if right == nil || right.Kind() != "condition_binary_expression" || right.Utf8Text(view.Source) != "b < 2 And c = 3" {
						t.Fatalf("And must group inside Or: %s", value.ToSexp())
					}
				}
				return nil
			}); err != nil {
				t.Fatal(err)
			}
			if strings.Contains(tc.value, "LeftValue()") {
				assertConsumerCalls(t, "Main.bas", source, "LeftValue", "RightValue", "Work")
			} else {
				assertConsumerCalls(t, "Main.bas", source, "Work")
			}
			assertNoConsumerRecovery(t, "Main.bas", "standard", source)
			formatted, err := vbafmt.FormatText(source, false)
			if err != nil {
				t.Fatal(err)
			}
			if !strings.Contains(formatted, "Case "+tc.value) {
				t.Fatalf("formatter changed Case expression: %s", formatted)
			}
			again, err := vbafmt.FormatText(formatted, false)
			if err != nil || again != formatted {
				t.Fatalf("formatting is not idempotent: %v", err)
			}
		})
	}
}

func TestParserConsumerReDimModifier(t *testing.T) {
	t.Parallel()
	for _, modifier := range []string{"", "Preserve ", "pReSeRvE "} {
		t.Run(modifier, func(t *testing.T) {
			source := "Sub Resize()\nDim values() As Long\nReDim " + modifier + "values(10)\nEnd Sub\n"
			doc, err := vbaast.ParseDocument("Main.bas", []byte(source))
			if err != nil {
				t.Fatal(err)
			}
			defer doc.Close()
			if err := doc.Read(func(view vbaast.ParsedView) error {
				count := 0
				vbaast.Walk(view.Root, func(node *tree_sitter.Node) bool {
					if node.Kind() != "redim_statement" {
						return true
					}
					count++
					preserve := node.ChildByFieldName("preserve")
					if modifier == "" && preserve != nil || modifier != "" && (preserve == nil || !strings.EqualFold(preserve.Utf8Text(view.Source), strings.TrimSpace(modifier))) {
						t.Fatalf("unexpected preserve field: %s", node.ToSexp())
					}
					return true
				})
				if count != 1 || view.Root.HasError() {
					t.Fatalf("ReDim parse: %s", view.Root.ToSexp())
				}
				return nil
			}); err != nil {
				t.Fatal(err)
			}
			ir, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Main.bas"}, []byte(source))
			if err != nil {
				t.Fatal(err)
			}
			wantMode := procedureir.AccessWrite
			if modifier != "" {
				wantMode = procedureir.AccessReadWrite
			}
			if ir.Parse.HasError || ir.Parse.HasMissing || len(ir.Procedures) != 1 || len(ir.Procedures[0].Accesses) != 1 || ir.Procedures[0].Accesses[0].Name != "values" || ir.Procedures[0].Accesses[0].Mode != wantMode {
				t.Fatalf("ReDim access contract changed: %+v", ir)
			}
		})
	}
}

func TestParserConsumerConditionalAttributes(t *testing.T) {
	t.Parallel()
	for _, tc := range []struct {
		name, source string
		calls        []string
	}{
		{"procedure", `#If VBA7 Then
Public Sub Probe()
Attribute Probe.VB_Description = "modern"
#Else
Public Sub Probe()
Attribute Probe.VB_Description = "legacy"
#End If
Call SharedTarget(1)
End Sub
Public Sub Later()
Call AfterTarget(2)
End Sub
`, []string{"SharedTarget", "AfterTarget"}},
		{"event", `#If Win64 Then
Public Event Probe(ByVal value As Long)
Attribute Probe.VB_Description = "modern"
#Else
Public Event Probe(ByVal value As Integer)
Attribute Probe.VB_Description = "legacy"
#End If
Public Sub Later()
Call AfterTarget(2)
End Sub
`, []string{"AfterTarget"}},
	} {
		t.Run(tc.name, func(t *testing.T) {
			assertNoConsumerRecovery(t, "Main.cls", "class", tc.source)
			assertConsumerCalls(t, "Main.cls", tc.source, tc.calls...)
			doc, err := vbaast.ParseDocument("Main.cls", []byte(tc.source))
			if err != nil {
				t.Fatal(err)
			}
			defer doc.Close()
			if err := doc.Read(func(view vbaast.ParsedView) error {
				count := 0
				vbaast.Walk(view.Root, func(node *tree_sitter.Node) bool {
					if node.Kind() != "attribute_statement" {
						return true
					}
					count++
					wantParent := "preprocessor_block"
					if tc.name == "procedure" {
						wantParent = "conditional_branch_body"
					}
					if node.Parent() == nil || node.Parent().Kind() != wantParent {
						t.Fatalf("attribute lost branch ownership: %s", view.Root.ToSexp())
					}
					return true
				})
				if count != 2 {
					t.Fatalf("attribute count = %d, want 2: %s", count, view.Root.ToSexp())
				}
				return nil
			}); err != nil {
				t.Fatal(err)
			}
			file, err := symbols.InspectSource(symbols.SourceOptions{
				Path: "Main.cls", ModuleKind: "class", IncludePrivate: true,
				ConditionalConstants: map[string]string{"VBA7": "True", "Win64": "True"},
			}, []byte(tc.source))
			if err != nil {
				t.Fatal(err)
			}
			if !slices.ContainsFunc(file.Symbols, func(s symbols.Symbol) bool { return s.Name == "Later" && s.Kind == "sub" }) {
				t.Fatalf("lost following procedure: %+v", file.Symbols)
			}
			wantKind := "sub"
			if tc.name == "event" {
				wantKind = "event"
			}
			if !slices.ContainsFunc(file.Symbols, func(s symbols.Symbol) bool { return s.Name == "Probe" && s.Kind == wantKind }) {
				t.Fatalf("lost conditional declaration: %+v", file.Symbols)
			}
		})
	}
}

func TestParserConsumerFormReferences(t *testing.T) {
	t.Parallel()
	source := `VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.2#0"; "COMDLG32.OCX"
Picture = "Main.frx":003B
Begin VB.UserForm Main
   MouseIcon = "Main.frx":00AF
End
Attribute VB_Name = "Main"
Private Sub UserForm_Initialize()
Call FormTarget(1)
End Sub
`
	assertNoConsumerRecovery(t, "Main.frm", "form", source)
	assertConsumerCalls(t, "Main.frm", source, "FormTarget")
	file, err := symbols.InspectSource(symbols.SourceOptions{Path: "Main.frm", ModuleKind: "form", IncludePrivate: true}, []byte(source))
	if err != nil {
		t.Fatal(err)
	}
	if !slices.ContainsFunc(file.Symbols, func(s symbols.Symbol) bool { return s.Name == "UserForm_Initialize" && s.Kind == "sub" }) {
		t.Fatalf("lost form code symbol: %+v", file.Symbols)
	}
}

func assertConsumerCalls(t *testing.T, path, source string, want ...string) {
	t.Helper()
	file, err := calls.ExtractSource(calls.SourceOptions{Path: path}, []byte(source))
	if err != nil {
		t.Fatal(err)
	}
	var got []string
	for _, site := range file.CallSites {
		got = append(got, site.Callee.Text)
		if site.Caller == nil || site.Range.StartLine == 0 || site.Parse.HasError || site.Parse.HasMissing {
			t.Fatalf("call lost ownership/range or recovered: %+v", site)
		}
	}
	if !slices.Equal(got, want) {
		t.Fatalf("calls = %v, want %v", got, want)
	}
}

func assertNoConsumerRecovery(t *testing.T, path, kind, source string) {
	t.Helper()
	doc, err := vbaast.ParseDocument(path, []byte(source))
	if err != nil {
		t.Fatal(err)
	}
	defer doc.Close()
	if err := doc.Read(func(view vbaast.ParsedView) error {
		if view.Root.HasError() {
			t.Fatalf("parser recovery: %s", view.Root.ToSexp())
		}
		return nil
	}); err != nil {
		t.Fatal(err)
	}
	issues, err := (lint.Linter{Config: config.Default(), ModuleKind: kind}).LintSource(path, []byte(source))
	if err != nil {
		t.Fatal(err)
	}
	for _, issue := range issues {
		if issue.Code == "VB014" {
			t.Fatalf("unexpected parser recovery diagnostic: %+v", issue)
		}
	}
}
