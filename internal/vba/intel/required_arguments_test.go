package intel

import (
	"slices"
	"testing"
)

func TestRequiredMethodSlots(t *testing.T) {
	a := newTestAnalyzer(t)
	doc := Document{Path: "Main.bas", Source: `Option Explicit
Sub Probe(ByVal r As Excel.Range, ByVal dst As Excel.Range, ByVal s As Excel.Sort)
    r.Find
    s.SetRange
    r.Find After:=dst
    r.Find , dst
    Set dst = r.Find(After:=dst)
    Call r.Find()
    r.Find What:="x"
    r.Find After:=dst, What:="x"
    r.Find "x", , 1
    s.SetRange dst
    r.ClearContents
End Sub
`}
	assertRequiredLines(t, a, doc, []int{2, 3, 4, 5, 6, 7})
}

func TestRequiredMethodControls(t *testing.T) {
	a := newTestAnalyzer(t)
	if err := a.DB.MergeJSON([]byte(`{"types":[
 {"name":"Sample.Filler","methods":[
 {"name":"Fill","parameters":[{"name":"Destination","type":"Excel.Range"},{"name":"Type","type":"Long","optional":true}]},
 {"name":"Many","parameters":[{"name":"First"},{"name":"Rest","param_array":true}]},
 {"name":"Pair","parameters":[{"name":"First"},{"name":"Second"},{"name":"Third","optional":true}]},
 {"name":"UnknownArity"},
 {"name":"LocalOptional","parameters":[{"name":"Destination","optional":true}]}],
 "properties":[{"name":"Indexed","parameters":[{"name":"Index"}]},{"name":"Children","return_type":"Sample.Children"}]},
 {"name":"Sample.Children","default_member":"Item","methods":[{"name":"Item","parameters":[{"name":"Index"}]}]}
 ]}`)); err != nil {
		t.Fatal(err)
	}
	doc := Document{Path: "Main.bas", Source: `Option Explicit
Sub Probe(ByVal dst As Excel.Range)
 Dim f As Sample.Filler
 f.Fill
 f.Fill Type:=1
 f.Fill , 1
 f.Pair 1, Third:=3
 f.Pair 1, , 3
 f.Fill Type:=1, Destination:=dst
 f.Fill destination:=dst
 f.Fill (dst)
 f.Pair Second:=2, First:=1
 f.Many 1, 2, 3
 f.Many 1
 f.UnknownArity 1
 f.LocalOptional
 f.Indexed
 f.Children
 f.Fill dst
 f.Fill Type:=1, _
     Destination:=dst
End Sub
Sub Late(ByVal f As Object, ByVal v As Variant)
 f.Fill
 f.Fill Type:=1
 v.Fill , 1
 unknown.Fill
End Sub
Sub Conditional()
#If TEST Then
 Dim f As Sample.Filler
#Else
 Dim f As Variant
#End If
 f.Fill
 f.Fill Type:=1
End Sub
`}
	assertRequiredLines(t, a, doc, []int{3, 4, 5, 6, 7})
}

func assertRequiredLines(t *testing.T, a Analyzer, doc Document, want []int) {
	t.Helper()
	for _, all := range [][]Diagnostic{a.Diagnostics(doc), a.CompileEquivalentDiagnosticsContext(t.Context(), doc)} {
		ds := diagnosticsByCode(all, "VB045")
		var got []int
		for _, d := range ds {
			got = append(got, d.Range.Start.Line)
			if d.Severity != "error" || d.Range.Start.Character >= d.Range.End.Character {
				t.Errorf("unexpected VB045: %+v", d)
			}
		}
		if !slices.Equal(got, want) {
			t.Errorf("VB045 lines %v, want %v: %+v", got, want, ds)
		}
	}
}
