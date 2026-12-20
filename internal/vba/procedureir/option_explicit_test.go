package procedureir

import (
	"context"
	"strings"
	"testing"
)

func TestContinuedOptionExplicitReferenceGate(t *testing.T) {
	for _, tc := range []struct {
		name, header string
		want         bool
	}{
		{"plain", "Option Explicit\n", true},
		{"continued LF", "Option _\n Explicit\n", true},
		{"continued CRLF", "Option _\r\n Explicit\r\n", true},
		{"tabs and comment", "oPtIoN\t eXpLiCiT ' trailing\n", true},
		{"continued trailing comment", "Option _\n Explicit ' trailing\n", true},
		{"apostrophe comment", "' Option Explicit\n", false},
		{"Rem comment", "Rem Option Explicit\n", false},
		{"comment does not continue", "Rem ignored _\nOption Explicit\n", true},
		{"no option", "", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			source := tc.header + "Public Sub Example()\nDim result As Variant\nresult = \"Option Explicit\"\nresult = MissingRead\nEnd Sub\n"
			doc, err := BuildSource(BuildOptions{Path: "Main.bas"}, []byte(source))
			if err != nil || doc.Parse.HasError || doc.Parse.HasMissing {
				t.Fatalf("parser acceptance: parse=%+v err=%v", doc.Parse, err)
			}
			if got := HasOptionExplicit(source); got != tc.want || doc.OptionExplicit != tc.want {
				t.Fatalf("source=%t IR=%t want=%t", got, doc.OptionExplicit, tc.want)
			}
			for _, complete := range []bool{false, true} {
				resolver := ValueResolver{Project: BuildProjectResolver([]DocumentIR{doc}, nil, true), External: func(SymbolReference) SymbolResolution {
					status := ResolutionIncomplete
					if complete {
						status = ResolutionUndeclared
					}
					return SymbolResolution{Status: status, Scope: ScopeUnresolved}
				}}
				got, err := ValueReferenceDiagnosticsContext(context.Background(), ResolveView(doc, resolver))
				want := 0
				if tc.want && complete {
					want = 1
				}
				if err != nil || len(got) != want || (want == 1 && got[0].Symbol != "MissingRead") {
					t.Fatalf("complete=%t diagnostics=%+v want=%d err=%v", complete, got, want, err)
				}
				if want == 1 && source[got[0].Range.StartByte:got[0].Range.EndByte] != "MissingRead" {
					t.Fatal("continued header changed source diagnostic range")
				}
			}
		})
	}
}

func TestOptionExplicitDoesNotJoinUncontinuedOrCommentedLines(t *testing.T) {
	for _, source := range []string{"Option\nExplicit\n", "Option _ ' not a continuation\n Explicit\n", "' Option _\nExplicit\n", "Rem Option _\nExplicit\n", "value = \"Option _\"\nExplicit\n", "Option _\n"} {
		if HasOptionExplicit(source) {
			t.Errorf("unsupported source enabled option: %q", strings.TrimSpace(source))
		}
	}
}
