package intel

import (
	"strings"
	"testing"
)

func TestChainedReceiverCallRoles(t *testing.T) {
	a := newTestAnalyzer(t)
	if err := a.DB.MergeJSON([]byte("{\"types\":[{\"name\":\"Owned.Holder\",\"kind\":\"class\",\"methods\":[{\"name\":\"Pick\",\"return_type\":\"Scripting.Dictionary\",\"parameters\":[{\"name\":\"i\",\"type\":\"Long\"}]}],\"properties\":[{\"name\":\"Bag\",\"return_type\":\"Scripting.Dictionary\"},{\"name\":\"Items\",\"return_type\":\"Scripting.Dictionary\",\"parameters\":[{\"name\":\"i\",\"type\":\"Long\"}]}]},{\"name\":\"Owned.Bags\",\"kind\":\"collection\",\"element_type\":\"Scripting.Dictionary\"}]}")); err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		expression, typ string
		resolved        bool
	}{
		{"Pick(1)", "Scripting.Dictionary", true},
		{"Pick(1)(2)", "Variant", true},
		{"Pick(1)(2)(3)", "Variant", true},
		{"Pick((1+Len(\"a)(b\")))", "Scripting.Dictionary", true},
		{"Pick((1+Len(\"a)(b\")))(2)", "Variant", true},
		{"Pick(1) (\"a\"\"()\")", "Variant", true},
		{"Pick(1)(2", "", false},
		{"Pick(1)(2).Count", "", false},
		{"bags(1)", "Scripting.Dictionary", true},
		{"bags(1)(2)", "Variant", true},
		{"bags(1)(2)(3)", "Variant", true},
		{"dicts(1)", "Scripting.Dictionary", true},
		{"dicts(1)(2)", "Variant", true},
		{"holder.Pick(1)", "Scripting.Dictionary", true},
		{"holder.Pick(1)(2)", "Variant", true},
		{"holder.Items(1)(2)", "Variant", true},
		{"holder.Bag(1)", "Variant", true},
		{"holder.Bag(1)(2)", "Variant", true},
		{"components(1)", "VBIDE.VBComponents", true},
		{"components(1)(2)", "", false},
		{"GetComponents(1)", "VBIDE.VBComponents", true},
		{"GetComponents(1)(2)", "", false},
		{"GetBags(1)(2)(3)", "Variant", true},
		{"bag(1)(2)", "Variant", true},
		{"Pick(1)()", "", false},
		{"Pick(1)(2,3)", "", false},
	} {
		t.Run(tc.expression, func(t *testing.T) {
			expr := tc.expression
			source := "Attribute VB_Name = \"Main\"\nFunction Pick(ByVal n As Long) As Scripting.Dictionary\nEnd Function\nFunction GetComponents(ByVal n As Long) As VBIDE.VBComponents\nEnd Function\nFunction GetBags(ByVal n As Long) As Owned.Bags\nEnd Function\nSub Probe(ByVal holder As Owned.Holder, ByVal bags As Owned.Bags, ByVal bag As Scripting.Dictionary)\nDim components(1) As VBIDE.VBComponents\nDim dicts(1) As Scripting.Dictionary\nvalue = " + expr + ".Count\nEnd Sub\n"
			doc := Document{Path: "Main.bas", Source: source}
			off := strings.Index(source, "value = ")
			pos := Position{Line: 10, Character: len("value = " + expr + ".")}
			typ, ok := a.resolveDocumentExpressionTypeAt(doc, expr, off)
			base, bok := a.typeDiagnosticBaseType(doc, splitMemberExpression(expr)[0], off)
			rel, rok := a.resolveRelativeMemberExpressionType("Owned.Holder", strings.TrimPrefix(expr, "holder"))
			with, wok := a.resolveMemberChainFromType("Owned.Holder", strings.TrimPrefix(expr, "holder"))
			items, e := a.Completions(doc, pos, []Document{doc})
			if e != nil {
				t.Fatal(e)
			}
			if ok != tc.resolved || typ != tc.typ {
				t.Fatalf("call result = %q/%t, want %q/%t", typ, ok, tc.typ, tc.resolved)
			}
			if !ok || isObjectFallbackType(typ) {
				if hasCompletion(items, "Add") {
					t.Fatalf("unknown result acquired Dictionary.Add: %+v", items)
				}
			}
			if strings.HasPrefix(expr, "holder.") {
				if rok != ok || rel != typ || wok != ok || with != typ {
					t.Fatalf("relative/With result differs: %q/%t %q/%t", rel, rok, with, wok)
				}
			}
			if len(splitMemberExpression(expr)) == 1 && (bok != ok || base != typ) {
				t.Fatalf("diagnostic base differs from call result: %q/%t, want %q/%t", base, bok, typ, ok)
			}
		})
	}
}

func TestChainedFunctionDefaultDiagnosticsKeepVariantUnknown(t *testing.T) {
	a := newTestAnalyzer(t)
	a.Config.Analyze.DetectImplicitDefaultMemberAccess = true
	a.Config.Analyze.DetectUnboundDefaultMemberAccess = true
	source := "Function Pick(ByVal key As Long) As Scripting.Dictionary\nEnd Function\nSub Probe()\nDim result As Variant\nresult = Pick(1)(\"value\")(\"key\")\nEnd Sub\n"
	ds, err := a.DefaultMemberDiagnosticsContext(t.Context(), Document{Path: "Main.bas", Source: source})
	if err != nil {
		t.Fatal(err)
	}
	known := diagnosticsByCode(ds, "VBA253")
	late := diagnosticsByCode(ds, "VBA254")
	wantKnown := Range{Start: Position{Line: 4, Character: 9}, End: Position{Line: 4, Character: 25}}
	wantLate := Range{Start: Position{Line: 4, Character: 9}, End: Position{Line: 4, Character: 32}}
	if len(known) != 1 || known[0].Range != wantKnown || known[0].DefaultMember.Member != "Item" || known[0].DefaultMember.Binding != "known" {
		t.Fatalf("first default call lost: %+v", known)
	}
	if len(late) != 1 || late[0].Range != wantLate || late[0].DefaultMember.Binding != "unbound" {
		t.Fatalf("Variant result gained known default: %+v", ds)
	}
}

func TestChainedCallEditorDoesNotReuseDictionaryAfterItem(t *testing.T) {
	for _, tc := range []struct {
		receiver string
		known    bool
	}{
		{"dictionary", true}, {"dictionary(value)", false}, {"Pick(1)", true}, {"Pick(1)(value)", false}, {"Pick(1)(value)(key)", false},
	} {
		t.Run(tc.receiver, func(t *testing.T) {
			a := newTestAnalyzer(t)
			source := "Attribute VB_Name = \"Main\"\nOption Explicit\nFunction Pick(ByVal index As Long) As Scripting.Dictionary\n    Set Pick = Nothing\nEnd Function\nSub Probe(ByVal dictionary As Scripting.Dictionary, ByVal value As Variant, ByVal key As Variant)\n    Call " + tc.receiver + ".Add()\nEnd Sub\n"
			doc := Document{Path: "Main.bas", Source: source}
			pos := Position{Line: 6, Character: len("    Call " + tc.receiver + ".")}
			items, err := a.Completions(doc, pos, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			sig, err := a.SignatureHelp(doc, Position{Line: 6, Character: len("    Call " + tc.receiver + ".Add(")}, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			ds := diagnosticsByCode(a.Diagnostics(doc), "VB045")
			if !tc.known {
				if hasCompletion(items, "Add") || sig != nil || len(ds) > 0 {
					t.Fatalf("Variant result acquired Add facts: %+v %+v %+v", items, sig, ds)
				}
				return
			}
			want := Range{Start: Position{Line: 6, Character: 9}, End: Position{Line: 6, Character: len("    Call " + tc.receiver + ".Add()")}}
			if !hasCompletion(items, "Add") || sig == nil || len(sig.Signatures) != 1 || len(ds) != 1 || ds[0].Range != want {
				t.Fatalf("known Add contract lost: %+v %+v %+v", items, sig, ds)
			}
		})
	}
}
