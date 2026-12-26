package intel

import (
	"reflect"
	"strings"
	"testing"
)

func TestFormPositiveQueriesConditionalRemPayloads(t *testing.T) {
	for _, tc := range []struct {
		name, statement string
		comment         bool
	}{
		{"then space", "If True Then Rem Me.Caption\n End If", true},
		{"else space", "If False Then\n Else Rem Me.Caption\n End If", true},
		{"then tab", "If True Then REM\tMe.Caption\n End If", true},
		{"else tab", "If False Then\n Else rEm\tMe.Caption\n End If", true},
		{"then comment colon", "If True Then Rem note: Me.Caption\n End If", true},
		{"else comment colon", "If False Then\n Else Rem note: Me.Caption\n End If", true},
		{"live then", "If True Then Debug.Print Me.Caption", false},
		{"live else", "If False Then\n Else Debug.Print Me.Caption\n End If", false},
		{"quoted keywords", `Debug.Print "Then Else Rem: ""Rem""": Debug.Print Me.Caption`, false},
		{"nested call", `Call Consume(Other("Then Rem:", 1), Me.Caption)`, false},
		{"named Else", `Call Consume(Else:=Me.Caption)`, false},
		{"named Then", `Call Consume(Then:=Me.Caption)`, false},
		{"Reminder identifier", "Dim Reminder As String\n Reminder = Me.Caption", false},
		{"Else member", "holder.Else = Me.Caption", false},
		{"Then member", "holder. Then = Me.Caption", false},
		{"bracketed Else", "[Else] = Me.Caption", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			input := positiveFormPairInput()
			input.Code.Source = "Attribute VB_Name = \"CustomerForm\"\nOption Explicit\nPrivate Sub X()\n " + tc.statement + "\nEnd Sub\n"
			input = pinPositiveFormPair(input)
			a := newTestAnalyzer(t)
			before := a.Diagnostics(input.Code)
			q := newPositiveFormQueries(t, a, input, nil)
			pos := positiveFormQueryPosition(t, input.Code.Source, "Me.Caption")
			_, wantRange := WordAt(input.Code.Source, pos)
			hover, err := q.Hover(pos)
			if err != nil {
				t.Fatal(err)
			}
			if tc.comment {
				if hover != nil {
					t.Fatalf("comment acquired hover: %+v", hover)
				}
			} else if hover == nil || !strings.Contains(hover.Contents, "Caption As String") || hover.Range != wantRange {
				t.Fatalf("live hover = %+v; want full range %+v", hover, wantRange)
			}
			for _, query := range []Position{pos, wantRange.Start} {
				items, err := q.Completions(query)
				if err != nil {
					t.Fatal(err)
				}
				if tc.comment {
					if len(items) != 0 {
						t.Fatalf("comment acquired completions: %+v", items)
					}
					continue
				}
				found := false
				for _, item := range items {
					if item.Label == "Caption" {
						found = true
						if item.ReplaceRange == nil || *item.ReplaceRange != wantRange || !strings.Contains(item.Detail, "Caption As String") {
							t.Fatalf("live completion payload = %+v; want %+v", item, wantRange)
						}
					}
				}
				if !found {
					t.Fatalf("live Caption missing: %+v", items)
				}
			}
			q.Close()
			if after := a.Diagnostics(input.Code); !reflect.DeepEqual(before, after) {
				t.Fatalf("positive queries changed diagnostic payload: before=%+v after=%+v", before, after)
			}
		})
	}
}

// These prefixes must remain code at the lexical boundary even where the
// ordinary parser does not accept the complete source. They are not evidence
// that a producer can prepare a complete owned view for those sources.
func TestFormPositiveQueriesRemLexicalBoundaries(t *testing.T) {
	for _, prefix := range []string{
		"Else = Me.", "holder.Rem = Me.", "Call Consume(Rem:=Me.",
		"holder.Then Rem Me.", "holder. Else Rem Me.",
		"[Then] Rem Me.", "[Else] Rem Me.",
		`Call Consume(Else:=Other("Then Rem:", Me.`,
		`Debug.Print "Then Else Rem: ""Rem""": Me.`,
		"Debug.Print #12:30:00#, Me.", "holder ! Else Rem Me.",
		"Call Consume Else:=Me.", "Reminder = Me.",
	} {
		if !positiveFormCodePrefix(prefix) {
			t.Errorf("non-comment prefix rejected: %q", prefix)
		}
	}
}
