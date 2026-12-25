package intel

import (
	"context"
	"fmt"
	"strings"
	"testing"
)

func TestPositiveFormControlReceivers(t *testing.T) {
	const literal = `Me.Controls("txtName")`
	const computed = `Me.Controls("txtName" & "Missing")`
	with := func(receivers ...string) string {
		var body strings.Builder
		for _, receiver := range receivers {
			fmt.Fprintf(&body, " With %s\n", receiver)
		}
		body.WriteString("  .Text = \"owned\" ' query\n")
		for range receivers {
			body.WriteString(" End With\n")
		}
		return body.String()
	}
	for _, tc := range []struct {
		name, body, expression, wantType     string
		wantMember, blockGlobals, noMetadata bool
	}{
		{name: "direct literal", body: ` Me.Controls("txtName").Text = "owned" ' query`, expression: literal + ".Text", wantType: "String", wantMember: true},
		{name: "direct computed", body: ` Me.Controls("txtName" & "Missing").Text = "owned" ' query`, expression: computed + ".Text", blockGlobals: true},
		{name: "direct field", body: ` Me.txtName.Text = "owned" ' query`, expression: "Me.txtName.Text", wantType: "String", wantMember: true},
		{name: "alias computed", body: " Dim obj As Object\n Set obj = " + computed + "\n obj.Text = \"owned\" ' query", expression: "obj.Text", blockGlobals: true},
		{name: "alias literal", body: " Dim obj As Object\n Set obj = " + literal + "\n obj.Text = \"owned\" ' query", expression: "obj.Text", wantType: "String", wantMember: true},
		{name: "typed local", body: " Dim obj As MSForms.TextBox\n obj.Text = \"owned\" ' query", expression: "obj.Text", wantType: "String", wantMember: true},
		{name: "with literal", body: with(literal), expression: literal + ".Text", wantType: "String", wantMember: true},
		{name: "with computed", body: with(computed), expression: computed + ".Text", blockGlobals: true},
		{name: "nested computed", body: with("Me.txtName", computed), expression: computed + ".Text", blockGlobals: true},
		{name: "nested literal", body: with("Me.txtName", literal), expression: literal + ".Text", wantType: "String", wantMember: true},
		{name: "nested missing", body: with("Me.txtName", `Me.Controls("gone")`), expression: `Me.Controls("gone").Text`, blockGlobals: true},
		{name: "nested variable", body: with("Me.txtName", "Me.Controls(key)"), expression: "Me.Controls(key).Text", blockGlobals: true},
		{name: "nested extra argument", body: with("Me.txtName", `Me.Controls("txtName", 1)`), expression: `Me.Controls("txtName", 1).Text`, blockGlobals: true},
		{name: "nested wrapped literal", body: with("Me.txtName", `Me.Controls(("txtName"))`), expression: `Me.Controls(("txtName")).Text`, blockGlobals: true},
		{name: "nested trailing call", body: with("Me.txtName", `Me.Controls("txtName")()`), expression: `Me.Controls("txtName")().Text`, blockGlobals: true},
		{name: "nested escaped missing", body: with("Me.txtName", `Me.Controls("txt""Name")`), expression: `Me.Controls("txt""Name").Text`, blockGlobals: true},
		{name: "dependent relative after unknown", body: with("Me.txtName", computed, ".Parent"), expression: computed + ".Text", blockGlobals: true},
		{name: "independent inner literal", body: with(computed, literal), expression: literal + ".Text", wantType: "String", wantMember: true},
		{name: "with alias computed", body: " Dim obj As Object\n Set obj = " + computed + "\n" + with("Me.txtName", "obj"), expression: "obj.Text", blockGlobals: true},
		{name: "with alias literal", body: " Dim obj As Object\n Set obj = " + literal + "\n" + with("obj"), expression: "obj.Text", wantType: "String", wantMember: true},
		// Preserve generic With fallback: this correction only marks failed control keys.
		{name: "unrelated unknown receiver", body: with("Me.txtName", "unknownObj"), expression: "unknownObj.Text", wantMember: true},
		// The new With purpose must not enable explicit default-owner eligibility.
		{name: "qualified with literal", body: with(`CustomerForm.Controls("txtName")`), expression: `CustomerForm.Controls("txtName").Text`, wantType: "String"},
		{name: "qualified with computed", body: with(`CustomerForm.Controls("txtName" & "Missing")`), expression: `CustomerForm.Controls("txtName" & "Missing").Text`},
		{name: "relative root literal", body: with("Me", `.Controls("txtName")`), expression: `.Controls("txtName").Text`},
		{name: "relative root computed", body: with("Me", `.Controls("txtName" & "Missing")`), expression: `.Controls("txtName" & "Missing").Text`},
		{name: "qualified shadow", body: " Dim CustomerForm As Object\n" + with(`CustomerForm.Controls("txtName")`), expression: `CustomerForm.Controls("txtName").Text`},
		{name: "conditional source", body: "#If DEBUG Then\n Dim key As String\n#End If\n" + with(computed), expression: computed + ".Text", blockGlobals: true},
		{name: "no supplied metadata", body: with(literal), expression: literal + ".Text", blockGlobals: true, noMetadata: true},
	} {
		for _, snapshotBacked := range []bool{false, true} {
			t.Run(fmt.Sprintf("%s/snapshot=%t", tc.name, snapshotBacked), func(t *testing.T) {
				a := newTestAnalyzer(t)
				a.SourceOnly = true
				doc := explicitOwnedFormDocument(t, tc.body)
				if tc.noMetadata {
					doc.Path = strings.TrimSuffix(doc.Path, ".frm") + ".bas"
				}
				if snapshotBacked {
					snapshot := NewAnalysisSnapshot(doc)
					t.Cleanup(snapshot.RetireAndWait)
					doc = snapshot.Document()
				}
				var pos Position
				for line, source := range strings.Split(doc.Source, "\n") {
					if strings.Contains(source, "' query") {
						pos = Position{Line: line, Character: utf16Len(source[:strings.LastIndex(source, ".Text")+1]) + 2}
					}
				}
				if pos.Line == 0 {
					t.Fatal("query position missing")
				}
				resolver, ready := a.NewDocumentExpressionTypeResolver(doc)
				if !ready {
					t.Fatal("prepared resolver unavailable")
				}
				for name, query := range map[string]func(string, int) (string, bool){
					"direct":   func(expr string, line int) (string, bool) { return a.ResolveDocumentExpressionTypeAt(doc, expr, line) },
					"prepared": resolver.ResolveAt,
				} {
					if typ, known := query(tc.expression, pos.Line); typ != tc.wantType || known != (tc.wantType != "") {
						t.Fatalf("%s type = %q,%v; want %q", name, typ, known, tc.wantType)
					}
				}
				items, err := a.Completions(doc, pos, []Document{doc})
				if err != nil || hasCompletion(items, "Text") != tc.wantMember || tc.blockGlobals && len(items) != 0 {
					t.Fatalf("completion = %+v,%v; member=%v block globals=%v", items, err, tc.wantMember, tc.blockGlobals)
				}
				hover, err := a.Hover(doc, pos, []Document{doc})
				if err != nil || (hover != nil && strings.Contains(hover.Contents, "MSForms.TextBox.Text As String")) != tc.wantMember {
					t.Fatalf("hover = %+v,%v; want member %v", hover, err, tc.wantMember)
				}
				if tc.wantMember && (hover.Range.Start.Line != pos.Line || hover.Range.End.Line != pos.Line || hover.Range.End.Character-hover.Range.Start.Character != 4) {
					t.Fatalf("hover range = %+v; want the complete Text token", hover.Range)
				}
			})
		}
	}
}

func TestPositiveFormControlDiagnosticsRemainIndependent(t *testing.T) {
	a := newTestAnalyzer(t)
	a.SourceOnly = true
	expressions := []string{"Me.txtName.Text", `Me.Controls("txtName").Text`, "edit.Text", `Me.Controls("txtName" & "Missing").Text`}
	body := " Set " + expressions[0] + " = \"owned\"\n Set " + expressions[1] + " = \"owned\"\n Dim edit As MSForms.TextBox\n Set " + expressions[2] + " = \"owned\"\n Set " + expressions[3] + " = \"owned\""
	doc := explicitOwnedFormDocument(t, body)
	for name, diagnostics := range map[string][]Diagnostic{"all": a.Diagnostics(doc), "compile equivalent": a.CompileEquivalentDiagnosticsContext(context.Background(), doc)} {
		if len(diagnostics) != 4 {
			t.Fatalf("%s diagnostics = %+v; want the three known controls and existing computed diagnostic", name, diagnostics)
		}
		for i, diagnostic := range diagnostics {
			line := []int{9, 10, 12, 13}[i]
			if diagnostic.Code != "VB037" || diagnostic.Severity != "error" || diagnostic.Range != (Range{Start: Position{Line: line, Character: 5}, End: Position{Line: line, Character: 5 + utf16Len(expressions[i])}}) {
				t.Fatalf("%s diagnostic %d = %+v", name, i, diagnostic)
			}
		}
	}
	r, ready := a.NewDocumentExpressionTypeResolver(doc)
	if !ready {
		t.Fatal("prepared resolver unavailable")
	}
	for range 2 {
		if _, known := r.ResolveAt(expressions[3], 13); known {
			t.Fatal("positive computed key borrowed quoted prefix")
		}
		// Compatibility only: this does not add native evidence for this diagnostic.
		if typ, known := r.ResolveDiagnosticAt(expressions[3], 13); !known || typ != "String" {
			t.Fatalf("diagnostic receiver changed: %q,%v", typ, known)
		}
	}
}

func TestPositiveFormControlHoverBoundaries(t *testing.T) {
	const literal = `Me.Controls("txtName")`
	const computed = `Me.Controls("txtName" & "Missing")`
	for _, tc := range []struct {
		name, body, word, want string
	}{
		{"with rejected key", " With " + computed + "\n .Text = \"owned\" ' query\n End With", "Text", ""},
		{"direct rejected key", " " + computed + ".Text = \"owned\" ' query", "Text", ""},
		{"alias member rejected key", " Dim obj As Object\n Set obj = " + computed + "\n obj.Text = \"owned\" ' query", "Text", ""},
		{"with alias rejected key", " Dim obj As Object\n Set obj = " + computed + "\n With obj\n .Text = \"owned\" ' query\n End With", "Text", ""},
		{"with alias literal", " Dim obj As Object\n Set obj = " + literal + "\n With obj\n .Text = \"owned\" ' query\n End With", "Text", "MSForms.TextBox.Text As String"},
		{"with literal", " With " + literal + "\n .Text = \"owned\" ' query\n End With", "Text", "MSForms.TextBox.Text As String"},
		{"direct literal", " " + literal + ".Text = \"owned\" ' query", "Text", "MSForms.TextBox.Text As String"},
		{"independent inner literal", " With " + computed + "\n With " + literal + "\n .Text = \"owned\" ' query\n End With\n End With", "Text", "MSForms.TextBox.Text As String"},
		{"dependent inner unknown", " With " + computed + "\n With .Parent\n .Text = \"owned\" ' query\n End With\n End With", "Text", ""},
		{"alias identifier rejected key", " Dim obj As Object\n Set obj = " + computed + "\n obj.Text = \"owned\" ' query", "obj", "obj As Object"},
		{"alias identifier literal", " Dim obj As Object\n Set obj = " + literal + "\n obj.Text = \"owned\" ' query", "obj", "obj As MSForms.TextBox"},
		{"declared identifier", " Dim obj As MSForms.TextBox\n Set obj = " + computed + "\n obj.Text = \"owned\" ' query", "obj", "obj As MSForms.TextBox"},
	} {
		for _, backed := range []bool{false, true} {
			t.Run(fmt.Sprintf("%s/snapshot=%t", tc.name, backed), func(t *testing.T) {
				a := newTestAnalyzer(t)
				a.SourceOnly = true
				doc := explicitOwnedFormDocument(t, tc.body)
				// A separate control with the member's name must never supply its hover.
				doc.Source = strings.Replace(doc.Source, "End\nAttribute", " Begin MSForms.TextBox Text\n End\nEnd\nAttribute", 1)
				if !strings.Contains(doc.Source, "TextBox Text") {
					t.Fatal("collision control missing")
				}
				if backed {
					snapshot := NewAnalysisSnapshot(doc)
					t.Cleanup(snapshot.RetireAndWait)
					doc = snapshot.Document()
				}
				var pos Position
				for line, source := range strings.Split(doc.Source, "\n") {
					if strings.Contains(source, "' query") {
						pos = Position{Line: line, Character: utf16Len(source[:strings.Index(source, tc.word)]) + 1}
					}
				}
				hover, err := a.Hover(doc, pos, []Document{doc})
				if err != nil {
					t.Fatal(err)
				}
				if tc.want == "" {
					if hover != nil {
						t.Fatalf("rejected receiver borrowed hover: %+v", hover)
					}
					return
				}
				if hover == nil || !strings.Contains(hover.Contents, tc.want) {
					t.Fatalf("hover = %+v; want %q", hover, tc.want)
				}
				if hover.Range.Start != (Position{Line: pos.Line, Character: pos.Character - 1}) || hover.Range.End != (Position{Line: pos.Line, Character: pos.Character - 1 + utf16Len(tc.word)}) {
					t.Fatalf("hover range = %+v; want complete %s token", hover.Range, tc.word)
				}
			})
		}
	}
}

func TestPositiveFormControlContinuedAliases(t *testing.T) {
	for _, tc := range []struct {
		name, rhs string
		known     bool
	}{
		{"literal", "Me.Controls(\"txtName\" _\n )", true},
		{"crlf", "Me.Controls(\"txtName\" _\r\n )", true},
		{"multiple", "Me.Controls( _\n \"txtName\" _\n )", true},
		{"receiver continuation", "Me. _\n Controls(\"txtName\")", true},
		{"final comment", "Me.Controls(\"txtName\" _\n ) ' comment _\n Debug.Print \"next statement\"", true},
		{"colon boundary", "Me.Controls(\"txtName\" _\n ): Debug.Print \"next statement\"", true},
		{"quoted underscore", "Me.Controls(\"txt_Name\" _\n )", true},
		{"doubled quote missing", "Me.Controls(\"txt\"\"Name\" _\n )", false},
		{"computed", "Me.Controls(\"txtName\" _\n & \"Missing\")", false},
		{"variable", "Me.Controls( _\n key)", false},
		{"extra argument", "Me.Controls(\"txtName\" _\n , 1)", false},
		{"unclosed", "Me.Controls(\"txtName\" _\n Debug.Print \"next statement\"\n )", false},
		{"no continuation", "Me.Controls(\"txtName\"\n )", false},
		{"comment boundary", "Me.Controls(\"txtName\" _\n ' do not borrow the next line\n )", false},
		{"comment after underscore", "Me.Controls(\"txtName\" _ ' uncertain continuation\n )", false},
		{"underscore inside string", "Me.Controls(\"txtName _\n \")", false},
		{"colon before continuation", "Me.Controls(\"txtName\": _\n )", false},
		{"different statement", "Me.Controls(\"txtName\" _\n Set other = Me.txtName\n )", false},
	} {
		for _, backed := range []bool{false, true} {
			t.Run(fmt.Sprintf("%s/snapshot=%t", tc.name, backed), func(t *testing.T) {
				a := newTestAnalyzer(t)
				a.SourceOnly = true
				doc := explicitOwnedFormDocument(t, " Dim obj As Object\n Set obj = "+tc.rhs+"\n obj.Text = \"owned\" ' query")
				doc.Source = strings.Replace(doc.Source, "End\nAttribute", " Begin MSForms.TextBox txt_Name\n End\n Begin MSForms.TextBox Text\n End\nEnd\nAttribute", 1)
				if backed {
					snapshot := NewAnalysisSnapshot(doc)
					t.Cleanup(snapshot.RetireAndWait)
					doc = snapshot.Document()
				}
				var line int
				for i, text := range strings.Split(doc.Source, "\n") {
					if strings.Contains(text, "' query") {
						line = i
					}
				}
				want := "obj As Object"
				if tc.known {
					want = "obj As MSForms.TextBox"
				}
				hover, err := a.Hover(doc, Position{Line: line, Character: 2}, []Document{doc})
				if err != nil {
					t.Fatal(err)
				}
				if hover == nil || !strings.Contains(hover.Contents, want) {
					t.Fatalf("identifier hover = %+v,%v; want %s", hover, err, want)
				}
				if hover.Range != (Range{Start: Position{Line: line, Character: 1}, End: Position{Line: line, Character: 4}}) {
					t.Fatalf("identifier hover range = %+v", hover.Range)
				}
				resolver, ok := a.NewDocumentExpressionTypeResolver(doc)
				if !ok {
					t.Fatal("prepared resolver unavailable")
				}
				for _, query := range []func(string, int) (string, bool){resolver.ResolveAt, func(expr string, line int) (string, bool) { return a.ResolveDocumentExpressionTypeAt(doc, expr, line) }} {
					typ, known := query("obj.Text", line)
					if known != tc.known || tc.known && typ != "String" {
						t.Fatalf("member type = %q,%v; want known=%v", typ, known, tc.known)
					}
				}
				memberPosition := Position{Line: line, Character: 7}
				member, err := a.Hover(doc, memberPosition, []Document{doc})
				if err != nil || tc.known && (member == nil || !strings.Contains(member.Contents, "MSForms.TextBox.Text As String")) || !tc.known && member != nil {
					t.Fatalf("member hover = %+v,%v; known=%v", member, err, tc.known)
				}
				items, err := a.Completions(doc, memberPosition, []Document{doc})
				if err != nil || hasCompletion(items, "Text") != tc.known || !tc.known && len(items) != 0 {
					t.Fatalf("completion = %+v,%v; known=%v", items, err, tc.known)
				}
			})
		}
	}
}

func TestPositiveFormControlCommentedContinuations(t *testing.T) {
	for _, tc := range []struct {
		name, statement string
		wantControl     bool
	}{
		{"comment before blank", "' Set obj = Me.Controls(\"txtName\") _\n\n", false},
		{"comment before comment", "' Set obj = Me.Controls(\"txtName\") _\n' ignored\n", false},
		{"indented comment", " \t' Set obj = Me.Controls(\"txtName\") _\n \t\n", false},
		{"comment after statement", "Debug.Print \"prefix\": ' Set obj = Me.Controls(\"txtName\") _\n\n", false},
		{"live continuation", "Set obj = Me.Controls(\"txtName\" _\n )\n", true},
		{"quoted apostrophe before live assignment", "Debug.Print \"it's\": Set obj = Me.Controls(\"txtName\" _\n )\n", true},
		{"doubled quote before live assignment", "Debug.Print \"say \"\"it's\"\"\": Set obj = Me.Controls(\"txtName\" _\n )\n", true},
	} {
		for _, eol := range []string{"\n", "\r\n", "\r"} {
			for _, backed := range []bool{false, true} {
				t.Run(fmt.Sprintf("%s/eol=%q/snapshot=%t", tc.name, eol, backed), func(t *testing.T) {
					a := newTestAnalyzer(t)
					a.SourceOnly = true
					doc := explicitOwnedFormDocument(t, " Dim obj As Object\n "+tc.statement+" obj.Text = \"owned\" ' query")
					doc.Source = strings.Replace(doc.Source, "End\nAttribute", " Begin MSForms.TextBox Text\n End\nEnd\nAttribute", 1)
					doc.Source = strings.ReplaceAll(doc.Source, "\n", eol)
					original := doc.Source
					if backed {
						snapshot := NewAnalysisSnapshot(doc)
						t.Cleanup(snapshot.RetireAndWait)
						doc = snapshot.Document()
					}
					var pos Position
					for line, text := range normalizedLines(doc.Source) {
						if strings.Contains(text, "' query") {
							pos = Position{Line: line, Character: 2}
						}
					}
					want := "Object"
					if tc.wantControl {
						want = "MSForms.TextBox"
					}
					hover, err := a.Hover(doc, pos, []Document{doc})
					if err != nil || hover == nil || !strings.Contains(hover.Contents, "obj As "+want) {
						t.Fatalf("identifier hover = %+v,%v; want %s", hover, err, want)
					}
					if hover.Range != (Range{Start: Position{Line: pos.Line, Character: 1}, End: Position{Line: pos.Line, Character: 4}}) || doc.Source != original {
						t.Fatalf("identifier range/source changed: %+v", hover.Range)
					}
					resolver, ok := a.NewDocumentExpressionTypeResolver(doc)
					if !ok {
						t.Fatal("prepared resolver unavailable")
					}
					for _, query := range []func(string, int) (string, bool){resolver.ResolveAt, func(expr string, line int) (string, bool) { return a.ResolveDocumentExpressionTypeAt(doc, expr, line) }} {
						if typ, known := query("obj", pos.Line); !known || typ != want {
							t.Fatalf("alias type = %q,%v; want %s", typ, known, want)
						}
					}
					pos.Character = 7
					member, err := a.Hover(doc, pos, []Document{doc})
					if err != nil || tc.wantControl && (member == nil || !strings.Contains(member.Contents, "MSForms.TextBox.Text As String")) || !tc.wantControl && member != nil {
						t.Fatalf("member hover = %+v,%v; want control %v", member, err, tc.wantControl)
					}
					if member != nil && member.Range != (Range{Start: Position{Line: pos.Line, Character: 5}, End: Position{Line: pos.Line, Character: 9}}) {
						t.Fatalf("member range = %+v", member.Range)
					}
					items, err := a.Completions(doc, pos, []Document{doc})
					if err != nil || hasCompletion(items, "Text") != tc.wantControl || !tc.wantControl && len(items) != 0 {
						t.Fatalf("completion = %+v,%v; want control %v", items, err, tc.wantControl)
					}
				})
			}
		}
	}
}

func TestPositiveFormControlRemContinuations(t *testing.T) {
	for _, tc := range []struct {
		name, statement string
		wantControl     bool
	}{
		{"Rem direct", "Rem Set box = Me.Controls( _\n \"txtName\")\n", false},
		{"Rem after code", "x = 1: Rem Set box = Me.Controls( _\n \"txtName\")\n", false},
		{"Rem note colon", "Rem note: Set box = Me.Controls( _\n \"txtName\")\n", false},
		{"Rem multiple colons", "x = 1: Rem note: x = 2: Set box = Me.Controls( _\n \"txtName\")\n", false},
		{"Rem quoted colon note", "Rem \"note: ignored\": Set box = Me.Controls( _\n \"txtName\")\n", false},
		{"Rem mixed case", "rEm Set box = Me.Controls( _\n \"txtName\")\n", false},
		{"Rem tab", "\tRem\tSet box = Me.Controls( _\n \"txtName\")\n", false},
		{"Rem spaces", "  REM   Set box = Me.Controls( _\n \"txtName\")\n", false},
		{"Rem immediate colon", "Rem: Set box = Me.Controls( _\n \"txtName\")\n", false},
		{"Rem complete first fragment", "Rem Set box = Me.Controls(\"txtName\") _\n\n", false},
		{"quoted Rem live", "Debug.Print \"Rem\": Set box = Me.Controls( _\n \"txtName\")\n", true},
		{"quoted colon live", "Debug.Print \"x: Rem\": Set box = Me.Controls( _\n \"txtName\")\n", true},
		{"doubled quotes live", "Debug.Print \"say \"\"Rem:\"\"\": Set box = Me.Controls( _\n \"txtName\")\n", true},
		{"quoted apostrophe live", "Debug.Print \"Rem's\": Set box = Me.Controls( _\n \"txtName\")\n", true},
		{"Reminder identifier live", "Reminder = 1: Set box = Me.Controls( _\n \"txtName\")\n", true},
		{"member Rem live", "holder.Rem = 1: Set box = Me.Controls( _\n \"txtName\")\n", true},
		{"valid colon live", "x = 1: Set box = Me.Controls( _\n \"txtName\")\n", true},
	} {
		for _, eol := range []string{"\n", "\r\n", "\r"} {
			for _, backed := range []bool{false, true} {
				t.Run(fmt.Sprintf("%s/eol=%q/snapshot=%t", tc.name, eol, backed), func(t *testing.T) {
					a := newTestAnalyzer(t)
					a.SourceOnly = true
					doc := explicitOwnedFormDocument(t, " Dim box As Object\n "+tc.statement+" box.Text = \"owned\" ' query")
					doc.Source = strings.Replace(doc.Source, "End\nAttribute", " Begin MSForms.TextBox Text\n End\nEnd\nAttribute", 1)
					doc.Source = strings.ReplaceAll(doc.Source, "\n", eol)
					original := doc.Source
					if backed {
						snapshot := NewAnalysisSnapshot(doc)
						t.Cleanup(snapshot.RetireAndWait)
						doc = snapshot.Document()
					}
					var pos Position
					for line, text := range normalizedLines(doc.Source) {
						if strings.Contains(text, "' query") {
							pos = Position{Line: line, Character: 2}
						}
					}
					want := "Object"
					if tc.wantControl {
						want = "MSForms.TextBox"
					}
					hover, err := a.Hover(doc, pos, []Document{doc})
					if err != nil || hover == nil || !strings.Contains(hover.Contents, "box As "+want) {
						t.Fatalf("identifier hover = %+v,%v; want %s", hover, err, want)
					}
					if hover.Range != (Range{Start: Position{Line: pos.Line, Character: 1}, End: Position{Line: pos.Line, Character: 4}}) || doc.Source != original {
						t.Fatalf("identifier range/source changed: %+v", hover.Range)
					}
					resolver, ok := a.NewDocumentExpressionTypeResolver(doc)
					if !ok {
						t.Fatal("prepared resolver unavailable")
					}
					for _, query := range []func(string, int) (string, bool){resolver.ResolveAt, func(expr string, line int) (string, bool) { return a.ResolveDocumentExpressionTypeAt(doc, expr, line) }} {
						if typ, known := query("box", pos.Line); !known || typ != want {
							t.Fatalf("alias type = %q,%v; want %s", typ, known, want)
						}
					}
					pos.Character = 7
					member, err := a.Hover(doc, pos, []Document{doc})
					if err != nil || tc.wantControl && (member == nil || !strings.Contains(member.Contents, "MSForms.TextBox.Text As String")) || !tc.wantControl && member != nil {
						t.Fatalf("member hover = %+v,%v; want control %v", member, err, tc.wantControl)
					}
					if member != nil && member.Range != (Range{Start: Position{Line: pos.Line, Character: 5}, End: Position{Line: pos.Line, Character: 9}}) {
						t.Fatalf("member range = %+v", member.Range)
					}
					items, err := a.Completions(doc, pos, []Document{doc})
					if err != nil || hasCompletion(items, "Text") != tc.wantControl || !tc.wantControl && len(items) != 0 {
						t.Fatalf("completion = %+v,%v; want control %v", items, err, tc.wantControl)
					}
				})
			}
		}
	}
}

func TestPositiveFormControlContinuationOwnership(t *testing.T) {
	// Exercise recovery ownership directly: an undeclared identifier in Other
	// follows unrelated legacy hover fallback, outside this control-key slice.
	source := "Private Sub First()\n Set obj = Me.Controls(\"txtName\" _\nEnd Sub\nPrivate Sub Other()\n )\nEnd Sub\n"
	lines := strings.Split(source, "\n")
	procedures, procedureLines := procedureIndexForLines(lines)
	index := buildDocumentIndex(source, lines, procedures, procedureLines, nil)
	assignment, ok := index.nearestAssignment("obj", "First", Position{Line: 2})
	if !ok {
		t.Fatal("owned assignment missing")
	}
	for _, limit := range []int{assignment.offset + len(assignment.expression), len(source)} {
		expression := index.positiveAssignmentExpression(assignment, limit)
		if strings.Contains(expression, "Other") || strings.Contains(expression, ")") {
			t.Fatalf("recovery borrowed a different procedure: %q", expression)
		}
	}
}

func TestPositiveFormControlRecoveryBoundaries(t *testing.T) {
	for _, tc := range []struct {
		name, rhs, want string
		sameLine        bool
	}{
		{"literal", "Me.Controls(\"txtName\" _\n )", "MSForms.TextBox", false},
		{"trailing text", "Me.Controls(\"txtName\" _\n ).Text", "String", false},
		{"trailing variant", "Me.Controls(\"txtName\" _\n ).Value", "Variant", false},
		{"unsupported parent", "Me.Controls(\"txtName\" _\n ).Parent", "Object", false},
		{"unknown member", "Me.Controls(\"txtName\" _\n ).UnknownMember", "Object", false},
		{"computed text", "Me.Controls(\"txtName\" _\n & \"Missing\").Text", "Object", false},
		{"unclosed", "Me.Controls(\"txtName\" _\n ", "Object", false},
		{"same-line literal", "Me.Controls(\"txtName\" _\n )", "MSForms.TextBox", true},
		{"same-line text", "Me.Controls(\"txtName\" _\n ).Text", "String", true},
		{"same-line computed", "Me.Controls(\"txtName\" _\n & \"Missing\")", "Object", true},
	} {
		for _, eol := range []string{"\n", "\r\n", "\r"} {
			for _, backed := range []bool{false, true} {
				t.Run(fmt.Sprintf("%s/eol=%q/snapshot=%t", tc.name, eol, backed), func(t *testing.T) {
					a := newTestAnalyzer(t)
					a.SourceOnly = true
					query := "\n obj.Text = \"owned\" ' query"
					if tc.sameLine {
						query = ": Debug.Print obj.Text ' query"
					}
					doc := explicitOwnedFormDocument(t, " Dim obj As Object\n Set obj = "+tc.rhs+query)
					doc.Source = strings.Replace(doc.Source, "End\nAttribute", " Begin MSForms.TextBox Text\n End\nEnd\nAttribute", 1)
					doc.Source = strings.ReplaceAll(doc.Source, "\n", eol)
					original := doc.Source
					if backed {
						snapshot := NewAnalysisSnapshot(doc)
						t.Cleanup(snapshot.RetireAndWait)
						doc = snapshot.Document()
					}
					var position Position
					for line, text := range normalizedLines(doc.Source) {
						if strings.Contains(text, "' query") {
							position = Position{Line: line, Character: utf16Len(text[:strings.LastIndex(text, "obj.Text")]) + 1}
						}
					}
					hover, err := a.Hover(doc, position, []Document{doc})
					if err != nil || hover == nil || !strings.Contains(hover.Contents, "obj As "+tc.want) {
						t.Fatalf("identifier = %+v,%v; want %s", hover, err, tc.want)
					}
					wantRange := Range{Start: Position{Line: position.Line, Character: position.Character - 1}, End: Position{Line: position.Line, Character: position.Character + 2}}
					if hover.Range != wantRange || doc.Source != original {
						t.Fatalf("source/range changed: %+v, want %+v", hover.Range, wantRange)
					}
					if !tc.sameLine {
						memberPosition := Position{Line: position.Line, Character: position.Character + 5}
						member, err := a.Hover(doc, memberPosition, []Document{doc})
						if err != nil || tc.want == "MSForms.TextBox" && (member == nil || !strings.Contains(member.Contents, "MSForms.TextBox.Text As String")) || tc.want != "MSForms.TextBox" && member != nil {
							t.Fatalf("member = %+v,%v; receiver=%s", member, err, tc.want)
						}
						items, err := a.Completions(doc, memberPosition, []Document{doc})
						if err != nil || hasCompletion(items, "Text") != (tc.want == "MSForms.TextBox") || tc.want != "MSForms.TextBox" && len(items) != 0 {
							t.Fatalf("completion = %+v,%v", items, err)
						}
					}
					resolver, ok := a.NewDocumentExpressionTypeResolver(doc)
					if !ok {
						t.Fatal("prepared resolver unavailable")
					}
					wantLineType := tc.want
					if tc.sameLine {
						// A line-only query precedes completion of the continued RHS.
						wantLineType = "Object"
					}
					if typ, known := resolver.ResolveAt("obj", position.Line); !known || typ != wantLineType {
						t.Fatalf("line-start expression = %q,%v; want %s", typ, known, wantLineType)
					}
				})
			}
		}
	}
}

func TestPositiveRecoveredControlWithMembers(t *testing.T) {
	for _, suffix := range []string{"", ".Text", ".Value", ".Parent"} {
		for _, independent := range []bool{false, true} {
			t.Run(fmt.Sprintf("%s/independent=%t", suffix, independent), func(t *testing.T) {
				a := newTestAnalyzer(t)
				a.SourceOnly = true
				body := " Dim obj As Object\n Set obj = Me.Controls(\"txtName\" _\n )" + suffix + "\n With obj\n"
				if independent {
					body += " With Me.txtName\n"
				}
				body += " .Text = \"owned\" ' query\n End With\n"
				if independent {
					body += " End With\n"
				}
				doc := explicitOwnedFormDocument(t, body)
				doc.Source = strings.Replace(doc.Source, "End\nAttribute", " Begin MSForms.TextBox Text\n End\nEnd\nAttribute", 1)
				var pos Position
				for line, text := range normalizedLines(doc.Source) {
					if strings.Contains(text, "' query") {
						pos = Position{Line: line, Character: 4}
					}
				}
				want := suffix == "" || independent
				hover, err := a.Hover(doc, pos, []Document{doc})
				if err != nil || want && (hover == nil || !strings.Contains(hover.Contents, "MSForms.TextBox.Text As String")) || !want && hover != nil {
					t.Fatalf("hover = %+v,%v; want member=%v", hover, err, want)
				}
				items, err := a.Completions(doc, pos, []Document{doc})
				if err != nil || hasCompletion(items, "Text") != want || !want && len(items) != 0 {
					t.Fatalf("completion = %+v,%v; want member=%v", items, err, want)
				}
			})
		}
	}
}
