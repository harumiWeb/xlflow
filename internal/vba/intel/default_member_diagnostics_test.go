package intel

import (
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestDefaultMemberDiagnosticsClassifyKnownIndexedUnboundAndBangAccess(t *testing.T) {
	db := defaultMemberTestDB(t)
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	cfg.Analyze.DetectBangNotation = true
	analyzer := Analyzer{Config: cfg, DB: db}
	doc := Document{Path: "Main.bas", Source: `Option Explicit
Public Sub Run()
    Dim result As Variant
    Dim item As Widget
    Dim bag As Bag
    Dim dynamicBag As DynamicBag
    Dim late As Object
    Dim target As Widget
    result = item
    result = bag("key")
    result = dynamicBag("key")
	result = late
	result = record!Name
	result = "record!IgnoredString"
	' record!IgnoredComment
	Rem record!IgnoredRemComment
	Set target = item
    result = item.Value
    result = Range("A1")
End Sub
`}

	diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
	if err != nil {
		t.Fatal(err)
	}
	want := map[string]int{"VBA253": 3, "VBA254": 1, "VBA255": 1}
	for _, diagnostic := range diagnostics {
		want[diagnostic.Code]--
		if diagnostic.DefaultMember == nil {
			t.Fatalf("diagnostic lacks default-member context: %+v", diagnostic)
		}
		if diagnostic.Range.End.Line < diagnostic.Range.Start.Line || diagnostic.Range.End.Character <= diagnostic.Range.Start.Character {
			t.Fatalf("diagnostic has invalid range: %+v", diagnostic)
		}
	}
	for code, remaining := range want {
		if remaining != 0 {
			t.Fatalf("%s remaining = %d; diagnostics=%+v", code, remaining, diagnostics)
		}
	}
	for _, diagnostic := range diagnostics {
		if diagnostic.Code == "VBA253" && diagnostic.Range.Start.Line == 9 {
			if diagnostic.DefaultMember.Kind != "recursive" || diagnostic.DefaultMember.Depth != 2 {
				t.Fatalf("indexed recursive context = %+v", diagnostic.DefaultMember)
			}
		}
	}
}

func TestDefaultMemberDiagnosticsUseCompleteGeneratedAbsenceForRuntimeFailure(t *testing.T) {
	db := defaultMemberTestDB(t)
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: db}
	doc := Document{Path: "Main.bas", Source: `Public Sub Run()
    Dim result As Variant
    Dim broken As Broken
    Set broken = New Broken
    result = broken
End Sub
`}

	diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
	if err != nil {
		t.Fatal(err)
	}
	if len(diagnostics) != 1 || diagnostics[0].Code != "VBA249" || diagnostics[0].DefaultMember == nil || diagnostics[0].DefaultMember.Binding != "invalid" {
		t.Fatalf("complete generated absence diagnostics = %+v", diagnostics)
	}

	uninitialized := Document{Path: "Main.bas", Source: `Public Sub Run()
    Dim result As Variant
    Dim broken As Broken
    result = broken
End Sub
`}
	diagnostics, err = analyzer.DefaultMemberDiagnosticsContext(t.Context(), uninitialized)
	if err != nil {
		t.Fatal(err)
	}
	if len(diagnostics) != 0 {
		t.Fatalf("uninitialized receiver must remain owned by VBA202: %+v", diagnostics)
	}

	analyzer.TypeDBResolutionIncomplete = true
	diagnostics, err = analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
	if err != nil {
		t.Fatal(err)
	}
	if len(diagnostics) != 0 {
		t.Fatalf("incomplete TypeDB must fail open: %+v", diagnostics)
	}
}

func TestDefaultMemberDiagnosticsPreserveColonSetObjectContext(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, tc := range []struct {
		name, setup, end string
		prefixes         []string
	}{
		{"case", "    Select Case 1\n", "    End Select\n", []string{"Case 1:", "Case 2:", "Case 3:", "Case 4:"}},
		{"labels", "", "", []string{"objectKnown:", "objectLate:", "valueKnown:", "valueLate:"}},
		{"quoted colon", "", "", []string{`Debug.Print "colon:inside":`, `Debug.Print "colon:inside":`, `Debug.Print "colon:inside":`, `Debug.Print "colon:inside":`}},
		{"single-line If", "", "", []string{"If True Then", "If True Then", "If True Then", "If True Then"}},
		{"single-line Else", "", "", []string{"If False Then Debug.Print 0 Else", "If False Then Debug.Print 0 Else", "If False Then Debug.Print 0 Else", "If False Then Debug.Print 0 Else"}},
	} {
		t.Run(tc.name, func(t *testing.T) {
			doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal item As Widget, ByVal late As Object)\n" +
				"    Dim result As Object\n    Dim value As Variant\n" + tc.setup +
				"    " + tc.prefixes[0] + " Set result = item\n" +
				"    " + tc.prefixes[1] + " Set result = late\n" +
				"    " + tc.prefixes[2] + " value = item\n" +
				"    " + tc.prefixes[3] + " value = late\n" + tc.end + "End Sub\n"}
			diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
			if err != nil {
				t.Fatal(err)
			}
			want := map[int]string{}
			for line, text := range strings.Split(doc.Source, "\n") {
				if strings.HasSuffix(text, " value = item") {
					want[line] = "VBA253"
				} else if strings.HasSuffix(text, " value = late") {
					want[line] = "VBA254"
				}
			}
			for _, diagnostic := range diagnostics {
				if want[diagnostic.Range.Start.Line] != diagnostic.Code {
					t.Errorf("object Set misclassified or value control changed: %+v", diagnostic)
				}
				delete(want, diagnostic.Range.Start.Line)
			}
			if len(want) != 0 {
				t.Fatalf("missing actual value-coercion controls: %v", want)
			}
		})
	}
}

func TestDefaultMemberDiagnosticsPreserveTargetColons(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, tc := range []struct{ name, prefix, target string }{
		{"named argument", "", `targets(GetIndex(key:="x"))`},
		{"time argument", "", `targets(Hour(#12:00:00#))`},
		{"quoted argument", "", `targets(GetIndex(key:="a""b:c"))`},
		{"time statement", "Debug.Print #12:00:00#: ", "result"},
		{"numeric type character", "Debug.Print 1#: ", "result"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal item As Widget, ByVal late As Object)\n" +
				"    Dim targets(0 To 23) As Object, result As Object\n    Dim value As Variant\n" +
				"    " + tc.prefix + "Set " + tc.target + " = item\n" +
				"    " + tc.prefix + "Set " + tc.target + " = late\n" +
				"    value = item\n    value = late\nEnd Sub\n" +
				"Private Function GetIndex(ByVal key As String) As Long\n    GetIndex = 0\nEnd Function\n"}
			diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
			if err != nil {
				t.Fatal(err)
			}
			want := map[int]string{5: "VBA253", 6: "VBA254"}
			for _, diagnostic := range diagnostics {
				if want[diagnostic.Range.Start.Line] != diagnostic.Code {
					t.Errorf("object Set misclassified or value control changed: %+v", diagnostic)
				}
				delete(want, diagnostic.Range.Start.Line)
			}
			if len(want) != 0 {
				t.Fatalf("missing actual value-coercion controls: %v", want)
			}
		})
	}
}

func TestDefaultMemberDiagnosticsFileNumberPrefixKeepsValueContext(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, prefix := range []string{`Print #1, "#: Set result": `, `Write #1, "#: Set result": `, `Print #1, "escaped ""#: Set result": `} {
		t.Run(prefix, func(t *testing.T) {
			for _, rhs := range []string{"late", "item"} {
				line := "    " + prefix + "value = " + rhs
				doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal item As Widget, ByVal late As Object)\n    Dim value As Variant\n" + line + "\nEnd Sub\n"}
				diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
				if err != nil {
					t.Fatal(err)
				}
				t.Logf("rhs=%s actual diagnostics=%+v", rhs, diagnostics)
				if len(diagnostics) != 1 {
					t.Fatalf("value assignment lost diagnostic: got %d", len(diagnostics))
				}
				wantCode := "VBA254"
				if rhs == "item" {
					wantCode = "VBA253"
				}
				start := strings.LastIndex(line, rhs)
				wantRange := Range{Start: Position{Line: 2, Character: start}, End: Position{Line: 2, Character: start + len(rhs)}}
				if d := diagnostics[0]; d.Code != wantCode || d.Range != wantRange || d.DefaultMember == nil || d.DefaultMember.ExpectedContext != "value" {
					t.Fatalf("changed value diagnostic: %+v, want %s at %+v", d, wantCode, wantRange)
				}
				objectDoc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal item As Widget, ByVal late As Object)\n    Dim result As Object\n    " + prefix + "Set result = " + rhs + "\nEnd Sub\n"}
				objectDiagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), objectDoc)
				if err != nil || len(objectDiagnostics) != 0 {
					t.Fatalf("explicit object assignment changed: %+v, %v", objectDiagnostics, err)
				}
			}
		})
	}
}

func TestDefaultMemberDiagnosticsCommentAndConditionalContext(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, tc := range []struct{ name, code, valuePrefix string }{
		{"Rem after Set", "Set result = late: Rem value = late", ""},
		{"Rem only", "rEm value = late", ""},
		{"value before Rem", "value = late: Rem ignored = late", "value = "},
		{"Rem identifier", "Remember = late", "Remember = "},
		{"Rem member", "holder.Rem = late", "holder.Rem = "},
		{"bracketed Rem", "[Rem] = late", "[Rem] = "},
		{"Then Set", "Set result = late: If True Then Set result = late", ""},
		{"Then value", "Set result = late: If True Then value = late", "value = "},
		{"Else Set", "Set result = late: If True Then Set result = late Else Set result = late", ""},
		{"Else value", "Set result = late: If True Then Set result = late Else value = late", "value = "},
		{"quoted keywords", `Debug.Print "Rem: Then Else Set": value = late`, "value = "},
		{"quoted condition", `If "Then Rem" = "Else" Then Set result = late`, ""},
	} {
		t.Run(tc.name, func(t *testing.T) {
			line := "    " + tc.code
			doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal late As Object, ByVal holder As Object)\n    Dim result As Object, value As Variant, Remember As Variant, [Rem] As Variant\n" + line + "\nEnd Sub\n"}
			diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
			if err != nil {
				t.Fatal(err)
			}
			if tc.valuePrefix == "" {
				if len(diagnostics) != 0 {
					t.Fatalf("object assignment or comment classified as a value: %+v", diagnostics)
				}
				return
			}
			start := strings.Index(line, tc.valuePrefix) + len(tc.valuePrefix)
			want := Range{Start: Position{Line: 2, Character: start}, End: Position{Line: 2, Character: start + len("late")}}
			if len(diagnostics) != 1 || diagnostics[0].Code != "VBA254" || diagnostics[0].Range != want {
				t.Fatalf("actual value diagnostic changed: %+v, want VBA254 at %+v", diagnostics, want)
			}
		})
	}
}

func TestDefaultMemberDiagnosticsSpacedReservedMember(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, whitespace := range []string{"", " ", "\t", " \t", "\t "} {
		for _, member := range []string{"Else", "Then", "eLsE", "tHeN"} {
			t.Run(member+whitespace, func(t *testing.T) {
				for _, expression := range []string{"late", "item"} {
					for _, prefix := range []string{"Set ", "Set\t", "If True Then Set ", "If False Then Set result = late Else Set "} {
						code := "    " + prefix + "holder." + whitespace + member + " = " + expression
						doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal late As Object, ByVal item As Widget, ByVal holder As Object)\n    Dim result As Object\n" + code + "\nEnd Sub\n"}
						diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
						if err != nil || len(diagnostics) != 0 {
							t.Fatalf("member Set classified as value: %q: %+v, %v", code, diagnostics, err)
						}
					}
					code := "    holder." + whitespace + member + " = " + expression
					doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal late As Object, ByVal item As Widget, ByVal holder As Object)\n" + code + "\nEnd Sub\n"}
					diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
					start := strings.LastIndex(code, expression)
					wantRange := Range{Start: Position{Line: 1, Character: start}, End: Position{Line: 1, Character: start + len(expression)}}
					wantCode := "VBA254"
					if expression == "item" {
						wantCode = "VBA253"
					}
					if err != nil || len(diagnostics) != 1 || diagnostics[0].Code != wantCode || diagnostics[0].Range != wantRange {
						t.Fatalf("member value diagnostic changed: %q: %+v, %v; want %s at %+v", code, diagnostics, err, wantCode, wantRange)
					}
				}
			})
		}
	}
}

func TestDefaultMemberDiagnosticsTrailingDecimal(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, target := range []string{"holder1. Else", "obj(1).\tThen", "対象1. Else"} {
		doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal late As Object)\n    Dim holder1 As Object, obj() As Object, 対象1 As Object\n    Set " + target + " = late\nEnd Sub\n"}
		if ds, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc); err != nil || len(ds) != 0 {
			t.Fatalf("%q: unexpected diagnostics %+v, %v", target, ds, err)
		}
	}
	for _, prefix := range []string{
		"Set result = late: If False Then Debug.Print 1. Else ",
		"If 12.\tThen ",
	} {
		for _, lhs := range []string{"Set result", "value"} {
			line := "    " + prefix + lhs + " = late"
			doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal late As Object)\n    Dim result As Object, value As Variant\n" + line + "\nEnd Sub\n"}
			ds, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
			if err != nil {
				t.Fatal(err)
			}
			if lhs == "value" {
				start := strings.LastIndex(line, "late")
				want := Range{Start: Position{Line: 2, Character: start}, End: Position{Line: 2, Character: start + 4}}
				if len(ds) != 1 || ds[0].Code != "VBA254" || ds[0].Range != want {
					t.Fatalf("%q: got %+v, want VBA254 at %+v", line, ds, want)
				}
			} else if len(ds) != 0 {
				t.Fatalf("%q: unexpected diagnostics %+v", line, ds)
			}
		}
	}
}

func TestDefaultMemberDiagnosticsSetWhitespace(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, whitespace := range []string{"\t", " \t", "\t ", "\t\t", " "} {
		for _, prefix := range []string{"Set result = late: ", "If True Then ", "If False Then Set result = late Else "} {
			t.Run(prefix+whitespace, func(t *testing.T) {
				doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal item As Widget, ByVal late As Object)\n    Dim result As Object, value As Variant, SetValue As Variant, Set_result As Variant\n" +
					"    " + prefix + "sEt" + whitespace + "result = late\n" +
					"    " + prefix + "sEt" + whitespace + "result = item\n" +
					"    value = late\n    value = item\n    SetValue = late\n    Set_result = late\nEnd Sub\n"}
				diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
				if err != nil {
					t.Fatal(err)
				}
				want := map[int]string{4: "VBA254", 5: "VBA253", 6: "VBA254", 7: "VBA254"}
				for _, diagnostic := range diagnostics {
					if want[diagnostic.Range.Start.Line] != diagnostic.Code {
						t.Errorf("Set whitespace or identifier context changed: %+v", diagnostic)
					}
					delete(want, diagnostic.Range.Start.Line)
				}
				if len(want) != 0 {
					t.Fatalf("missing value controls: %v", want)
				}
			})
		}
	}
}

func TestDefaultMemberDiagnosticsReportInitializedDefaultMemberCycle(t *testing.T) {
	db := defaultMemberTestDB(t)
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: db}
	doc := Document{Path: "Main.bas", Source: `Public Sub Run()
    Dim result As Variant
    Dim cycle As Cycle
    Set cycle = New Cycle
    result = cycle
End Sub
`}
	diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
	if err != nil {
		t.Fatal(err)
	}
	if len(diagnostics) != 1 || diagnostics[0].Code != "VBA249" || diagnostics[0].DefaultMember == nil || diagnostics[0].DefaultMember.Kind != "recursive" {
		t.Fatalf("default-member cycle diagnostics = %+v", diagnostics)
	}
}

func TestDefaultMemberDiagnosticsCoclassAbsenceIsUnknown(t *testing.T) {
	db := defaultMemberTestDB(t)
	if err := db.MergeJSON([]byte(`{"types":[{"name":"Coclass","kind":"class","source":"typelib","confidence":"generated"}]}`)); err != nil {
		t.Fatal(err)
	}
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	doc := Document{Path: "Main.bas", Source: "Public Sub Example()\n Dim result As Variant\n Dim object As Coclass\n Dim known As Widget\n Set object = New Coclass\n Set known = New Widget\n result = object\n result = known\nEnd Sub\n"}
	for _, incomplete := range []bool{false, true} {
		analyzer := Analyzer{Config: cfg, DB: db, TypeDBResolutionIncomplete: incomplete}
		diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
		if err != nil {
			t.Fatal(err)
		}
		if len(diagnostics) != 1 || diagnostics[0].Code != "VBA253" {
			t.Fatalf("incomplete=%t: coclass must not prove absence and explicit known default must survive: %+v", incomplete, diagnostics)
		}
	}
}

func TestDefaultMemberDiagnosticsTreatNamedEnumResultAsValue(t *testing.T) {
	db := defaultMemberTestDB(t)
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: db}
	doc := Document{Path: "Main.bas", Source: `Public Sub Run()
	Dim result As Variant
	Dim choice As EnumChoice
	Set choice = New EnumChoice
	result = choice
End Sub
`}

	diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
	if err != nil {
		t.Fatal(err)
	}
	if len(diagnostics) != 1 || diagnostics[0].Code != "VBA253" || diagnostics[0].DefaultMember == nil || diagnostics[0].DefaultMember.Member != "Value" {
		t.Fatalf("named enum result diagnostics = %+v", diagnostics)
	}
}

func TestDefaultMemberDiagnosticsValidateIndexedDefaultMemberArity(t *testing.T) {
	db := defaultMemberTestDB(t)
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: db}
	doc := Document{Path: "Main.bas", Source: `Public Sub Run()
	Dim result As Variant
	Dim bag As Bag
	Set bag = New Bag
	result = bag
	result = bag()
	result = bag("key")
	result = bag("key", "extra")
End Sub
`}

	diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
	if err != nil {
		t.Fatal(err)
	}
	want := map[int]string{6: "VBA253"}
	for _, diagnostic := range diagnostics {
		line := diagnostic.Range.Start.Line
		if code, ok := want[line]; !ok || code != diagnostic.Code {
			t.Fatalf("unexpected arity diagnostic = %+v; want=%v", diagnostic, want)
		}
		delete(want, line)
	}
	if len(want) != 0 {
		t.Fatalf("missing arity diagnostics: %v; got=%+v", want, diagnostics)
	}
}

func TestDefaultMemberArgumentCompatibility(t *testing.T) {
	tests := []struct {
		name           string
		parameters     []vbadb.ParamInfo
		argumentCounts map[int]bool
	}{
		{
			name:           "required and optional",
			parameters:     []vbadb.ParamInfo{{Name: "Key"}, {Name: "Fallback", Optional: true}},
			argumentCounts: map[int]bool{0: false, 1: true, 2: true, 3: false},
		},
		{
			name:           "param array",
			parameters:     []vbadb.ParamInfo{{Name: "Keys", ParamArray: true}},
			argumentCounts: map[int]bool{0: true, 1: true, 3: true},
		},
	}
	for _, test := range tests {
		t.Run(test.name, func(t *testing.T) {
			member := vbadb.MemberInfo{Name: "Item", Parameters: test.parameters}
			for argumentCount, want := range test.argumentCounts {
				if got := defaultMemberAcceptsArguments(member, argumentCount); got != want {
					t.Fatalf("defaultMemberAcceptsArguments(%d) = %t, want %t", argumentCount, got, want)
				}
			}
		})
	}
}

func TestDefaultMemberDiagnosticsReportInitializedObjectUsedAsCallableWithoutDefault(t *testing.T) {
	db := defaultMemberTestDB(t)
	cfg := config.Default()
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: db}
	doc := Document{Path: "Main.bas", Source: `Public Sub Run()
	Dim result As Variant
	Dim broken As Broken
	Set broken = New Broken
	result = broken(1)
End Sub
`}

	diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
	if err != nil {
		t.Fatal(err)
	}
	if len(diagnostics) != 1 || diagnostics[0].Code != "VBA249" || diagnostics[0].DefaultMember == nil || diagnostics[0].DefaultMember.Kind != "indexed" {
		t.Fatalf("callable-object diagnostics = %+v", diagnostics)
	}
}

func defaultMemberTestDB(t *testing.T) *vbadb.DB {
	t.Helper()
	db := vbadb.New()
	// Broken is a member-bearing interface: a coclass shell is not complete
	// default-interface evidence. Known class default positives stay explicit.
	if err := db.MergeJSON([]byte(`{
  "types": [
    {"name":"Widget","kind":"class","source":"typelib","confidence":"generated","default_member":"Value","default_member_type":"String","properties":[{"name":"Value","return_type":"String","default":true}]},
    {"name":"Bag","kind":"class","source":"typelib","confidence":"generated","default_member":"Item","default_member_type":"Widget","properties":[{"name":"Item","return_type":"Widget","default":true,"parameters":[{"name":"Key","type":"Variant"}]}]},
    {"name":"DynamicBag","kind":"class","source":"typelib","confidence":"generated","default_member":"Item","default_member_type":"Variant","properties":[{"name":"Item","return_type":"Variant","default":true,"parameters":[{"name":"Key","type":"Variant"}]}]},
    {"name":"Broken","kind":"interface","source":"typelib","confidence":"generated"},
    {"name":"Cycle","kind":"class","source":"typelib","confidence":"generated","default_member":"Self","default_member_type":"Cycle","properties":[{"name":"Self","return_type":"Cycle","default":true}]},
    {"name":"EnumChoice","kind":"class","source":"typelib","confidence":"generated","default_member":"Value","default_member_type":"Example.Choice","properties":[{"name":"Value","return_type":"Example.Choice","default":true}]},
    {"name":"Example.Choice","kind":"enum","source":"typelib","confidence":"generated"},
    {"name":"Excel.Range","kind":"class","source":"xlflow","confidence":"curated"}
  ],
  "global_values": {"Range":"Excel.Range"}
}`)); err != nil {
		t.Fatal(err)
	}
	return db
}

func TestDefaultMemberDiagnosticsDictionaryAssignment(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, tc := range []struct {
		code  string
		value bool
	}{
		{"Set holder!Else = late", false},
		{"Set holder!Then = late", false},
		{"holder!Else = late", true},
		{"With holder\n    Set ! Else = late\nEnd With", false},
		{"With holder\n    Set !\tThen = late\nEnd With", false},
		{"With holder\n    ! Else = late\nEnd With", true},
		{"Set holder _\n    ! _\n    Else = late", false},
		{"holder _\n    ! _\n    Then = late", true},
		{"If False Then Debug.Print 1! Else Set result = late", false},
		{"If False Then Debug.Print 1! Else value = late", true},
		{"If 1! Then Set result = late", false},
		{"If 1! Then value = late", true},
	} {
		doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal holder As Object, ByVal late As Object)\nDim result As Object, value As Variant\n" + tc.code + "\nEnd Sub\n"}
		ds, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
		if err != nil {
			t.Fatal(err)
		}
		if !tc.value {
			if len(ds) != 0 {
				t.Fatalf("%q: unexpected diagnostics %+v", tc.code, ds)
			}
			continue
		}
		prefix := doc.Source[:strings.LastIndex(doc.Source, "late")]
		line, col := strings.Count(prefix, "\n"), len(prefix)-strings.LastIndex(prefix, "\n")-1
		want := Range{Start: Position{Line: line, Character: col}, End: Position{Line: line, Character: col + 4}}
		if len(ds) != 1 || ds[0].Code != "VBA254" || ds[0].Range != want {
			t.Fatalf("%q: got %+v, want VBA254 at %+v", tc.code, ds, want)
		}
	}
}

func TestDefaultMemberDateDelimiterWhitespace(t *testing.T) {
	for _, tc := range []struct {
		afterHash string
		want      bool
	}{
		{"12: 34: 56   #", true},
		{"12:\u00a034\u2003#", true},
		{"12:\u202f34: \t56\u3000#", true},
		{"12:\u0085#", false},
		{"12:   #", false},
		{"12:\u200b34#", false},
		{"12:٣٤#", false},
		{"12:\xff#", false},
		{"12:34: Rem #", false},
		{"January 1, 2020#", true},
		{"", false},
		{"#", false},
	} {
		if got := defaultMemberDateDelimiter(tc.afterHash); got != tc.want {
			t.Errorf("date delimiter %q: got %v, want %v", tc.afterHash, got, tc.want)
		}
	}
}

func TestDefaultMemberDiagnosticsFileOutputKeepsCompoundRHS(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, expression := range []string{
		`"prefix: Print #1"`,
		`late & ": Print #1"`,
		`"prefix " & late & ": Write #1"`,
		`#January 1, 2020#: Print #1, 1`,
		`#12:00:00#: Write #1, 1`,
		`(1 + 2): Print #1, 1`,
		`1 + 2: Write #1, 1`,
	} {
		doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal late As Object)\n    Dim value As Variant\n    value = " + expression + "\nEnd Sub\n"}
		diagnostics, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
		if err != nil || len(diagnostics) != 0 {
			t.Fatalf("compound RHS shortened into a simple object: %q: %+v, %v", expression, diagnostics, err)
		}
	}
}

func TestDefaultMemberDiagnosticsFileNumberBeforeRem(t *testing.T) {
	cfg := config.Default()
	cfg.Analyze.DetectUnboundDefaultMemberAccess = true
	cfg.Analyze.DetectImplicitDefaultMemberAccess = true
	analyzer := Analyzer{Config: cfg, DB: defaultMemberTestDB(t)}
	for _, tail := range []string{
		": Print #1, 1: Rem # value = late",
		": Write #1, 1: rEm\t# ignored = late",
		": Print #1, 1: Rem ignored = late",
		": Print #1, #12:00:00#: Rem # ignored = late",
		": Print #1, 1 ' # ignored = late",
	} {
		for _, rhs := range []string{"late", "item"} {
			for _, lhs := range []string{"Set result", "value"} {
				line := "    " + lhs + " = " + rhs + tail
				doc := Document{Path: "Main.bas", Source: "Public Sub Run(ByVal late As Object, ByVal item As Widget)\n    Dim result As Object, value As Variant\n" + line + "\nEnd Sub\n"}
				ds, err := analyzer.DefaultMemberDiagnosticsContext(t.Context(), doc)
				if err != nil {
					t.Fatal(err)
				}
				if lhs == "Set result" {
					if len(ds) != 0 {
						t.Fatalf("%q: unexpected diagnostics %+v", line, ds)
					}
					continue
				}
				code := "VBA254"
				if rhs == "item" {
					code = "VBA253"
				}
				start := strings.Index(line, rhs)
				want := Range{Start: Position{Line: 2, Character: start}, End: Position{Line: 2, Character: start + len(rhs)}}
				if len(ds) != 1 || ds[0].Code != code || ds[0].Range != want {
					t.Fatalf("%q: got %+v, want %s at %+v", line, ds, code, want)
				}
			}
		}
	}
}
