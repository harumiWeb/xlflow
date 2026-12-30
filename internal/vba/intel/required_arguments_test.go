package intel

import (
	"slices"
	"strings"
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
 Call f.Pair(1, , 3)
 Call f.Pair(1, 2, 3)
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
	assertRequiredLines(t, a, doc, []int{3, 4, 5, 6, 7, 21})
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

func TestRequiredMethodCallRanges(t *testing.T) {
	a := newTestAnalyzer(t)
	doc := Document{Path: "Main.bas", Source: strings.ReplaceAll(`Option Explicit
Sub Probe(ByVal r As Excel.Range, ByVal dst As Excel.Range)
    Call r.Find(After:=dst)
    Call r.Find(, dst)
    Call r.Find
    Set dst = r.Find(, dst)
    Set dst = _
        r.Find(After:=dst)
    Call _
        r.Find(After:=dst)
    r.Find After:=r.Find("x")
    r.Find After:=r.Find(What:=dst)
    Call r.AutoFill(, xlFillDefault)
    Call r.AutoFill(Type:=xlFillDefault)
    Call r.AutoFill
    Call r.Find(What:="x")
    Call r.Find("x", , 1)
    Call r.AutoFill(Type:=xlFillDefault, Destination:=dst)
    r.AutoFill dst
    r.ClearFormats 1
    Set dst = r.Find(What:=r.Find("x"))
    r.Find What:=r.Find(After:=dst)
    With r
        .Find After:=dst
    End With
    Call r.Find(After:=dst, What:="x")
    Call r.AutoFill(dst)
    Call r.Find(What:="x", After:=r.Find(What:=dst))
    r.Offset(1, 1).Find After:=dst
    Call r.Find( _
        What:=dst)
End Sub
`, "\n", "\r\n")}
	lines := normalizedLines(doc.Source)
	for _, all := range [][]Diagnostic{a.Diagnostics(doc), a.CompileEquivalentDiagnosticsContext(t.Context(), doc)} {
		ds := diagnosticsByCode(all, "VB045")
		want := []int{2, 3, 4, 5, 7, 9, 10, 11, 12, 13, 14, 21}
		if len(ds) != len(want) {
			t.Errorf("VB045 count %d, want %d: %+v", len(ds), len(want), ds)
			continue
		}
		for i, line := range want {
			start := strings.Index(lines[line], "r.")
			if line == 21 {
				start = strings.Index(lines[line], "r.Find(After")
			}
			expected := Range{Start: Position{Line: line, Character: start}, End: Position{Line: line, Character: len(lines[line])}}
			if ds[i].Range != expected {
				t.Errorf("line %d got %+v want %+v", line, ds[i], expected)
			}
		}
	}
}

func TestRequiredMethodStatementBoundaries(t *testing.T) {
	a := newTestAnalyzer(t)
	doc := Document{Path: "Main.bas", Source: `Option Explicit
Sub Probe(ByRef r As Excel.Range, ByVal dst As Excel.Range, ByVal s As Excel.Sort)
    r.Find After:=dst: r.Find What:="x"
    r.Find What:="x": r.Find After:=dst
    s.SetRange: s.SetRange
    If True Then s.SetRange
    If True Then Call r.Find(After:=dst)
    Call r.Find(After:=dst): Call r.Find(After:=dst)
    r.Find After:=r.Find(After:=dst)
    r.Find What:="a:b": Call r.Find(After:=dst)
    If True Then r.Find What:=dst Else r.Find After:=dst
label1: s.SetRange
    s.SetRange dst: s.SetRange
    r.Find What:=#12:30:00 PM#: r.Find What:="x"
    r.Find What:="x" ' : s.SetRange
    Call r.Find("x", , 1): r.Find After:=dst, What:="x"
    If True Then s.SetRange dst Else s.SetRange dst
    r.Find What:=":= , :": r.Find What:="x"
    Call r.Find(After:=dst): Call _
        r.Find(After:=dst)
    Dim t As Excel.Sort: t.SetRange
End Sub
`}
	type span struct{ line, start, end int }
	want := []span{
		{2, 4, 21}, {3, 22, 39}, // Both orders of the invalid and valid calls.
		{4, 4, 14}, {4, 16, 26}, {5, 17, 27},
		{6, 22, 40}, {7, 9, 27}, {7, 34, 52}, // Explicit Call after Then and a colon.
		{8, 18, 36}, {8, 4, 36}, // Both the inner and the outer call are missing What.
		{9, 29, 47}, {10, 39, 56}, {11, 8, 18}, {12, 20, 30},
		{18, 9, 27}, {19, 8, 26}, {20, 25, 35},
	}
	for _, all := range [][]Diagnostic{a.Diagnostics(doc), a.CompileEquivalentDiagnosticsContext(t.Context(), doc)} {
		var got []span
		for _, d := range diagnosticsByCode(all, "VB045") {
			if d.Range.Start.Line != d.Range.End.Line {
				t.Errorf("unexpected multiline range: %+v", d)
			}
			got = append(got, span{d.Range.Start.Line, d.Range.Start.Character, d.Range.End.Character})
		}
		if !slices.Equal(got, want) {
			t.Errorf("got %v, want %v", got, want)
		}
	}
}
