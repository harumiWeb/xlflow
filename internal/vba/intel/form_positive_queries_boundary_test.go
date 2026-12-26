package intel

import (
	"fmt"
	"strings"
	"testing"
)

func TestFormPositiveQueriesRejectMalformedAndDeferredControls(t *testing.T) {
	q := newPositiveFormQueries(t, newTestAnalyzer(t), positiveFormPairInput(), nil)
	for _, expr := range []string{
		"Me..txtName", "Me.txtName.", "Me..Caption", "Me . . txtName.Text",
		"Me.Caption.txtName.Text", `Me.Caption.Controls("txtName").Text`,
	} {
		t.Run(expr, func(t *testing.T) {
			if typ, known := q.ResolveAt(expr, 2); known || typ != "" {
				t.Fatalf("malformed/deferred control acquired %s, %v", typ, known)
			}
		})
	}
	for _, tc := range []struct{ expr, want string }{
		{"Me.Caption", "String"}, {"Me.txtName.Text", "String"},
		{`Me.Controls("txtName").Text`, "String"}, {`Me.Controls( "txtName" ).Text`, "String"},
		{"Me.txtName", "MSForms.TextBox"}, {`Me.Controls("txtName")`, "MSForms.TextBox"},
	} {
		if typ, known := q.ResolveAt(tc.expr, 2); !known || typ != tc.want {
			t.Errorf("existing positive %s = %s, %v; want %s", tc.expr, typ, known, tc.want)
		}
	}
}

func TestFormPositiveQueriesStatementAndLiteralPayloads(t *testing.T) {
	contexts := []struct{ name, format string }{
		{"assignment", `%s = "owned"`},
		{"print", "Debug.Print %s"},
		{"condition", "If %s = \"\" Then\n End If"},
		{"argument", "Call Consume(%s)"},
		{"colon and quotes", `Debug.Print "é😀 ""Me.fake""": Debug.Print %s`},
		{"other Me expression", "Debug.Print Me.Caption & %s"},
	}
	for _, expression := range []string{"Me.txtName.Text", `Me.Controls("txtName").Text`, `Me.Controls( "txtName" ).Text`} {
		for _, context := range contexts {
			t.Run(expression+"/"+context.name, func(t *testing.T) {
				input := positiveFormPairInput()
				input.Code.Source = "Option Explicit\nPrivate Sub X()\n " + fmt.Sprintf(context.format, expression) + "\nEnd Sub\n"
				q := newPositiveFormQueries(t, newTestAnalyzer(t), pinPositiveFormPair(input), nil)
				pos := positiveFormQueryPosition(t, input.Code.Source, expression)
				_, wantRange := WordAt(input.Code.Source, pos)
				hover, err := q.Hover(pos)
				if err != nil || hover == nil || !strings.Contains(hover.Contents, "MSForms.TextBox.Text As String") || hover.Range != wantRange {
					t.Fatalf("actual hover = %+v, %v; want full range %+v", hover, err, wantRange)
				}
				// Exercise both typing inside Text and the valid dot trigger before it.
				for _, query := range []Position{pos, wantRange.Start} {
					items, err := q.Completions(query)
					if err != nil {
						t.Fatal(err)
					}
					found := false
					for _, item := range items {
						if item.Label == "Text" {
							found = true
							if item.Detail != "MSForms.TextBox.Text As String" || item.ReplaceRange == nil || *item.ReplaceRange != wantRange {
								t.Fatalf("actual candidate = %+v; want %+v", item, wantRange)
							}
						}
					}
					if !found {
						t.Fatalf("Text missing at %+v: %+v", query, items)
					}
				}
			})
		}
	}
}

func TestFormPositiveQueriesKeepUnsupportedReceiverBoundaries(t *testing.T) {
	for _, expression := range []string{
		"Me.Caption.txtName.Text", `Me.Caption.Controls("txtName").Text`,
		"Other.Me.txtName.Text", "OtherMe.txtName.Text", "CustomerForm.txtName.Text",
		`Me.Controls("txtName" & suffix).Text`, `Me.Controls(Me.Caption).Text`,
		`Me.Controls(("txtName")).Text`, `Me.Controls("txtName", 1).Text`,
		`Me.Controls("txtName")("other").Text`, "Me.txtName().Text",
		"GetForm(Me.txtName).Text", "GetForm(Me).txtName.Text",
	} {
		t.Run(expression, func(t *testing.T) {
			input := positiveFormPairInput()
			input.Code.Source = "Option Explicit\nPrivate Sub X()\n Dim suffix As String\n Debug.Print " + expression + "\nEnd Sub\n"
			q := newPositiveFormQueries(t, newTestAnalyzer(t), pinPositiveFormPair(input), nil)
			pos := positiveFormQueryPosition(t, input.Code.Source, expression)
			if hover, err := q.Hover(pos); err != nil || hover != nil {
				t.Fatalf("unsupported receiver hover = %+v, %v", hover, err)
			}
			if items, err := q.Completions(pos); err != nil || len(items) != 0 {
				t.Fatalf("unsupported receiver completions = %+v, %v", items, err)
			}
		})
	}
}
