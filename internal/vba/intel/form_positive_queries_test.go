package intel

import (
	"context"
	"os"
	"os/exec"
	"strings"
	"testing"
	"time"

	"github.com/harumiWeb/xlflow/internal/vba/ast"
)

func positiveFormQueryPosition(t *testing.T, source, expression string) Position {
	t.Helper()
	for index, line := range normalizedLines(source) {
		if start := strings.Index(line, expression); start >= 0 {
			member := start + strings.LastIndex(expression, ".") + 1
			return Position{Line: index, Character: utf16Len(line[:member]) + 2}
		}
	}
	t.Fatalf("query missing: %s", expression)
	return Position{}
}

func TestFormPositiveQueriesActualPayloads(t *testing.T) {
	for _, expr := range []string{"Me.txtName.Text", `Me.Controls("txtName").Text`} {
		t.Run(expr, func(t *testing.T) {
			input := positiveFormPairInput()
			input.Code.Source = "Option Explicit\nPrivate Sub UserForm_Initialize()\n Debug.Print \"é😀\": " + expr + " = \"owned\"\nEnd Sub\n"
			input = pinPositiveFormPair(input)
			q := newPositiveFormQueries(t, newTestAnalyzer(t), input, nil)
			pos := positiveFormQueryPosition(t, input.Code.Source, expr)
			word, wantRange := WordAt(input.Code.Source, pos)
			if word != "Text" {
				t.Fatal("fixture position does not select Text")
			}
			hover, err := q.Hover(pos)
			if err != nil || hover == nil || !strings.Contains(hover.Contents, "MSForms.TextBox.Text As String") || hover.Range != wantRange {
				t.Fatalf("hover = %+v, %v; want full UTF-16 Text range %+v", hover, err, wantRange)
			}
			items, err := q.Completions(pos)
			if err != nil {
				t.Fatal(err)
			}
			found := false
			for _, item := range items {
				if item.Label == "Text" {
					found = true
					if item.Detail != "MSForms.TextBox.Text As String" || item.ReplaceRange == nil || *item.ReplaceRange != wantRange {
						t.Fatalf("completion payload = %+v", item)
					}
				}
			}
			if !found {
				t.Fatalf("Text candidate missing: %+v", items)
			}
		})
	}
}

func TestFormPositiveQueriesNoUnsupportedProviderFallback(t *testing.T) {
	for _, expr := range []string{
		`Me.Controls("txtName" & suffix).Text`, `Me.Controls(("txtName")).Text`,
		`Me.Controls("txtName", 1).Text`, `Me.Controls("missing").Text`, "Me.unknown.Text",
		"CustomerForm.txtName.Text", "txtName.Text", "alias.Text", ".Text",
	} {
		t.Run(expr, func(t *testing.T) {
			input := positiveFormPairInput()
			input.Code.Source = "Option Explicit\nPrivate Sub UserForm_Initialize()\n Dim suffix As String, alias As Object\n " + expr + " = \"owned\"\nEnd Sub\n"
			if expr == ".Text" {
				input.Code.Source = strings.Replace(input.Code.Source, " .Text", " With Me.txtName\n .Text", 1)
				input.Code.Source = strings.Replace(input.Code.Source, "End Sub", " End With\nEnd Sub", 1)
			}
			input = pinPositiveFormPair(input)
			q := newPositiveFormQueries(t, newTestAnalyzer(t), input, nil)
			pos := positiveFormQueryPosition(t, input.Code.Source, expr)
			if hover, err := q.Hover(pos); err != nil || hover != nil {
				t.Fatalf("unsupported hover = %+v, %v", hover, err)
			}
			if items, err := q.Completions(pos); err != nil || len(items) != 0 {
				t.Fatalf("unsupported completions = %+v, %v", items, err)
			}
		})
	}
}

func TestFormPositiveQueriesDoNotReadCommentsOrStrings(t *testing.T) {
	for _, statement := range []string{
		`' Me.txtName.Text`, `Rem Me.txtName.Text`, `Rem note: Me.txtName.Text`,
		`Debug.Print "Me.txtName.Text"`,
	} {
		t.Run(statement, func(t *testing.T) {
			input := positiveFormPairInput()
			input.Code.Source = "Option Explicit\nPrivate Sub UserForm_Initialize()\n " + statement + "\nEnd Sub\n"
			input = pinPositiveFormPair(input)
			q := newPositiveFormQueries(t, newTestAnalyzer(t), input, nil)
			pos := positiveFormQueryPosition(t, input.Code.Source, "Me.txtName.Text")
			if hover, err := q.Hover(pos); err != nil || hover != nil {
				t.Fatalf("comment/string hover = %+v, %v", hover, err)
			}
			if items, err := q.Completions(pos); err != nil || len(items) != 0 {
				t.Fatalf("comment/string completion = %+v, %v", items, err)
			}
		})
	}
}

func TestFormPositiveQueriesPreserveRootAndLocalBoundaries(t *testing.T) {
	input := positiveFormPairInput()
	input.Code.Source = strings.Replace(input.Code.Source, "Private Sub UserForm_Initialize()", "Private Sub UserForm_Initialize(txtName As Excel.Worksheet)", 1)
	input = pinPositiveFormPair(input)
	q := newPositiveFormQueries(t, newTestAnalyzer(t), input, nil)
	if typ, known := q.ResolveAt("Me.txtName.Text", 2); !known || typ != "String" {
		t.Fatal("explicit Me lost to parameter shadow")
	}
	if _, known := q.ResolveAt("txtName.Cells", 2); known {
		t.Fatal("new bare namespace lookup added")
	}
	items, err := q.Completions(Position{Line: 2, Character: 4}) // after Me.
	if err != nil || hasCompletion(items, "txtName") {
		t.Fatalf("root control inventory added: %+v, %v", items, err)
	}
}

// Use an owned subprocess so a regression cannot leave a stuck tree reader in
// the parent test process. The three-second bound is not increased or skipped.
func TestFormPositiveQueriesCallerLease(t *testing.T) {
	const child = "XLFLOW_TEST_POSITIVE_FORM_LEASE_CHILD"
	if os.Getenv(child) == "1" {
		input := positiveFormPairInput()
		snapshot := NewAnalysisSnapshot(input.Code)
		defer snapshot.RetireAndWait()
		input.Code = snapshot.Document()
		view, err := PrepareOwnedFormPositiveView(input)
		if err != nil {
			t.Fatal(err)
		}
		q := newPositiveFormQueries(t, newTestAnalyzer(t), input, view)
		parsed, err := snapshot.ParsedDocument()
		if err != nil {
			t.Fatal(err)
		}
		if err := parsed.Read(func(_ ast.ParsedView) error {
			for _, expression := range []string{"Me.txtName.Text", `Me.Controls("txtName").Text`} {
				if typ, known := q.ResolveAt(expression, 2); !known || typ != "String" {
					t.Fatalf("lease query = %s, %v", typ, known)
				}
			}
			pos := Position{Line: 2, Character: 13}
			if hover, err := q.Hover(pos); err != nil || hover == nil {
				t.Fatalf("lease hover = %+v, %v", hover, err)
			}
			if items, err := q.Completions(pos); err != nil || !hasCompletion(items, "Text") {
				t.Fatalf("lease completion = %+v, %v", items, err)
			}
			q.Close()
			return nil
		}); err != nil {
			t.Fatal(err)
		}
		return
	}
	ctx, cancel := context.WithTimeout(context.Background(), 3*time.Second)
	defer cancel()
	cmd := exec.CommandContext(ctx, os.Args[0], "-test.run=^TestFormPositiveQueriesCallerLease$")
	cmd.Env = append(os.Environ(), child+"=1")
	output, err := cmd.CombinedOutput()
	if err != nil {
		t.Fatalf("owned lease child: %v, context=%v\n%s", err, ctx.Err(), output)
	}
}
