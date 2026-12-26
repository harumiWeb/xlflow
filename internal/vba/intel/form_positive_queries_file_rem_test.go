package intel

import (
	"context"
	"reflect"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vba/ast"
)

func TestFormPositiveQueriesFileChannelRemPayloads(t *testing.T) {
	for _, tc := range []struct {
		name, body, expression, detail string
		comment                        bool
	}{
		{"file and comment hash", "If True Then Print #1, 1 Else Rem # Me.Caption", "Me.Caption", "Caption As String", true},
		{"literal control in comment", `If True Then Print #1, 1 Else Rem # Me.Controls("txtName").Text`, `Me.Controls("txtName").Text`, "Text As String", true},
		{"variable file channel", "Dim channel As Integer\n If True Then Print #channel, 1 Else Rem # Me.Caption", "Me.Caption", "Caption As String", true},
		{"live file channel", "Print #1, Me.Caption", "Me.Caption", "Caption As String", false},
		{"live date", "Debug.Print #1/1/2020#, Me.Caption", "Me.Caption", "Caption As String", false},
		{"quoted hash and keywords", `Debug.Print "#1 Else Rem #": Debug.Print Me.Caption`, "Me.Caption", "Caption As String", false},
		{"nested quoted keywords", `Call Consume(Other("Else Rem #", 1), Me.Caption)`, "Me.Caption", "Caption As String", false},
		{"Reminder identifier", "Dim Reminder As String\n Reminder = Me.Caption", "Me.Caption", "Caption As String", false},
		{"qualified branch member", "holder.Then = Me.Caption", "Me.Caption", "Caption As String", false},
		{"named Else", "Call Consume(Else:=Me.Caption)", "Me.Caption", "Caption As String", false},
		{"live colon after file", "Print #1, 1: Debug.Print Me.Caption", "Me.Caption", "Caption As String", false},
		{"nested named Else", `Call Consume(Else:=Other("#", Me.Caption))`, "Me.Caption", "Caption As String", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			input := positiveFormPairInput()
			input.Code.Source = "Attribute VB_Name = \"CustomerForm\"\nOption Explicit\nPrivate Sub X()\n " + tc.body + "\nEnd Sub\n"
			input = pinPositiveFormPair(input)
			parsed, err := ast.ParseDocument(input.Code.Path, []byte(input.Code.Source))
			if err != nil {
				t.Fatal(err)
			}
			if err := parsed.Read(func(v ast.ParsedView) error {
				if v.HasError || v.HasMissing {
					t.Errorf("fixture is not complete: error=%v missing=%v", v.HasError, v.HasMissing)
				}
				return nil
			}); err != nil {
				t.Fatal(err)
			}
			parsed.Close()
			a := newTestAnalyzer(t)
			before := a.Diagnostics(input.Code)
			compileBefore := a.CompileEquivalentDiagnosticsContext(context.Background(), input.Code)
			q := newPositiveFormQueries(t, a, input, nil)
			pos := positiveFormQueryPosition(t, input.Code.Source, tc.expression)
			_, wantRange := WordAt(input.Code.Source, pos)
			hover, err := q.Hover(pos)
			if err != nil {
				t.Fatal(err)
			}
			if tc.comment {
				if hover != nil {
					t.Fatalf("comment acquired public hover: %+v", hover)
				}
			} else if hover == nil || hover.Range != wantRange || !strings.Contains(hover.Contents, tc.detail) {
				t.Fatalf("live hover = %+v; want %s at %+v", hover, tc.detail, wantRange)
			}
			for _, query := range []Position{pos, wantRange.Start} {
				items, err := q.Completions(query)
				if err != nil {
					t.Fatal(err)
				}
				if tc.comment {
					if len(items) != 0 {
						t.Fatalf("comment acquired public candidates: %+v", items)
					}
					continue
				}
				found := false
				for _, item := range items {
					if strings.Contains(item.Detail, tc.detail) {
						found = true
						if item.ReplaceRange == nil || *item.ReplaceRange != wantRange {
							t.Fatalf("live candidate has wrong range: %+v, want %+v", item, wantRange)
						}
					}
				}
				if !found {
					t.Fatalf("live candidate missing: %+v", items)
				}
			}
			q.Close()
			if !reflect.DeepEqual(before, a.Diagnostics(input.Code)) || !reflect.DeepEqual(compileBefore, a.CompileEquivalentDiagnosticsContext(context.Background(), input.Code)) {
				t.Fatal("positive queries changed diagnostic payloads")
			}
		})
	}
}
