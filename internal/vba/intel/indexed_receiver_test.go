package intel

import (
	"encoding/json"
	"os"
	"path/filepath"

	"github.com/harumiWeb/xlflow/internal/typedb"

	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
)

func TestIndexedCollectionReceiverConservatism(t *testing.T) {
	for _, tc := range []struct{ name, declarations, receiver string }{
		{"direct scalar", "ByVal components As VBIDE.VBComponents", "components"},
		{"unknown scalar index", "ByVal components As VBIDE.VBComponents", "components(1)"},
		{"typed array element", "", "components(1)"},
		{"local function result", "", "Pick(1)"},
		{"zero arg property indexed", "ByVal project As VBIDE.VBProject", "project.VBComponents(1)"},
		{"known collection element", "ByVal known As Owned.KnownElements", "known(1)"},
		{"known default result", "ByVal known As Owned.KnownDefault", "known(1)"},
		{"method consumes arguments", "ByVal holder As Owned.Holder", "holder.Pick(1)"},
		{"parameterized property", "ByVal holder As Owned.Holder", "holder.Items(1)"},
		{"array of known", "ByRef components() As Owned.KnownElements", "components(1)"},
		{"function of known", "", "KnownPick(1)"},
		{"nested With", "ByVal project As VBIDE.VBProject", "project.VBComponents(1)"},
		{"empty property", "ByVal project As VBIDE.VBProject", "project.VBComponents()"},
		{"direct property", "ByVal project As VBIDE.VBProject", "project.VBComponents"},
		{"string index", "ByVal components As VBIDE.VBComponents", "components(\"A\")"},
		{"local scalar", "", "components(1)"},
		{"module scalar", "", "components(1)"},
		{"array param", "ByRef components() As VBIDE.VBComponents", "components(1)"},
		{"function empty", "", "Pick()"},
		{"shadow", "ByVal components As Object", "components(1)"},
		{"shadow direct", "ByVal components As Object", "components"},
		{"With root", "ByVal components As VBIDE.VBComponents", "components(1)"},
		{"With direct", "ByVal components As VBIDE.VBComponents", "components"},
		{"With property", "ByVal project As VBIDE.VBProject", "project.VBComponents(1)"},
		{"With relative", "ByVal project As VBIDE.VBProject", ".VBComponents(1)"},
		{"With relative direct", "ByVal project As VBIDE.VBProject", ".VBComponents"},
		{"NoRef direct", "ByVal components As VBIDE.VBComponents", "components"},
		{"NoRef index", "ByVal components As VBIDE.VBComponents", "components(1)"},
		{"order VBIDE", "ByVal components As VBComponents", "components"},
		{"order Other", "ByVal components As VBComponents", "components"},
		{"order Other qualified", "ByVal components As VBIDE.VBComponents", "components"},
		{"order VBIDE indexed", "ByVal components As VBComponents", "components(1)"},
		{"order Other indexed", "ByVal components As VBComponents", "components(1)"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			a := newTestAnalyzer(t)
			if err := a.DB.MergeJSON([]byte(`{"types":[{"name":"Owned.KnownElements","kind":"collection","element_type":"VBIDE.VBComponents"},{"name":"Owned.KnownDefault","kind":"class","default_member":"Item","methods":[{"name":"Item","return_type":"VBIDE.VBComponents","parameters":[{"name":"Index","type":"Long"}]}]},{"name":"Owned.Holder","kind":"class","methods":[{"name":"Pick","return_type":"VBIDE.VBComponents","parameters":[{"name":"Index","type":"Long"}]}],"properties":[{"name":"Items","return_type":"VBIDE.VBComponents","parameters":[{"name":"Index","type":"Long"}]}]}]}`)); err != nil {
				t.Fatal(err)
			}
			if strings.HasPrefix(tc.name, "NoRef") {
				l, e := semanticrefs.Load(t.TempDir(), config.SemanticConfig{ReferencesComplete: true})
				if e != nil {
					t.Fatal(e)
				}
				a.DB = l.DB
				a.ValueSymbols = l.Symbols
				a.TypeDBResolutionIncomplete = !l.Complete
			}
			if strings.HasPrefix(tc.name, "order") {
				refs := []typedb.Reference{{Name: "VBIDE", LibID: "{0002E157-0000-0000-C000-000000000046}", Major: 5, Minor: 3}, {Name: "Other", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}}
				dir := t.TempDir()
				m := typedb.Manifest{}
				for _, r := range refs {
					file := r.Name + ".generated.json"
					method := "Import"
					if r.Name == "Other" {
						method = "OtherOnly"
					}
					data := `{"types":[{"name":"` + r.Name + `.VBComponents","kind":"collection","library":"` + r.Name + `","methods":[{"name":"` + method + `","return_type":"String","parameters":[{"name":"file","type":"String"}]}]}]}`
					if e := os.WriteFile(filepath.Join(dir, file), []byte(data), 0600); e != nil {
						t.Fatal(e)
					}
					m.Libraries = append(m.Libraries, typedb.ManifestLibrary{Name: r.Name, LibID: r.LibID, Major: r.Major, Minor: r.Minor, Output: file})
				}
				if e := typedb.WriteManifest(dir, m); e != nil {
					t.Fatal(e)
				}
				if strings.Contains(tc.name, "Other") {
					refs[0], refs[1] = refs[1], refs[0]
				}
				l, e := typedb.LoadForProject(dir, typedb.ReferenceInventory{References: refs, Complete: true})
				if e != nil {
					t.Fatal(e)
				}
				if l.Symbols.Resolve("VBComponents", typedb.SymbolType).Library != refs[0].Name {
					t.Fatal("order")
				}
				a.DB = l.DB
				a.ValueSymbols = l.Symbols
				a.TypeDBResolutionIncomplete = !l.Complete
			}
			source := "Attribute VB_Name = \"Main\"\nOption Explicit\n"
			if tc.name == "local function result" {
				source += "Function Pick(ByVal index As Long) As VBIDE.VBComponents\n    Set Pick = Nothing\nEnd Function\n"
			}
			if strings.HasPrefix(tc.name, "shadow") || tc.name == "module scalar" {
				source += "Private components As VBIDE.VBComponents\n"
			}
			if tc.name == "function of known" {
				source += "Function KnownPick(ByVal index As Long) As Owned.KnownElements\n    Set KnownPick = Nothing\nEnd Function\n"
			}
			if tc.name == "function empty" {
				source += "Function Pick() As VBIDE.VBComponents\n    Set Pick = Nothing\nEnd Function\n"
			}
			source += "Sub Probe(" + tc.declarations + ")\n"
			if tc.name == "typed array element" {
				source += "    Dim components(0 To 1) As VBIDE.VBComponents\n"
			}
			if tc.name == "local scalar" {
				source += "    Dim components As VBIDE.VBComponents\n"
			}
			if tc.name == "nested With" {
				source += "    With project\n    With .VBComponents(1)\n"
				tc.receiver = ""
			}
			if strings.HasPrefix(tc.name, "With relative") {
				source += "    With project\n"
			} else if strings.HasPrefix(tc.name, "With") {
				source += "    With " + tc.receiver + "\n"
				tc.receiver = ""
			}
			source += "    Call " + tc.receiver + ".Import()\n    " + tc.receiver + ".Count = 1\nEnd Sub\n"
			if tc.name == "nested With" {
				source = strings.Replace(source, "End Sub", "    End With\n    End With\nEnd Sub", 1)
			}
			if strings.HasPrefix(tc.name, "With") {
				source = strings.Replace(source, "End Sub", "    End With\nEnd Sub", 1)
			}
			doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: source}
			lines := strings.Split(source, "\n")
			callLine := 0
			for n, line := range lines {
				if strings.HasPrefix(line, "    Call ") {
					callLine = n
					break
				}
			}
			completion, err := a.Completions(doc, Position{Line: callLine, Character: len("    Call " + tc.receiver + ".")}, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			signature, err := a.SignatureHelp(doc, Position{Line: callLine, Character: len("    Call " + tc.receiver + ".Import(")}, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			diagnostics := a.Diagnostics(doc)
			selected := append(diagnosticsByCode(diagnostics, "VB045"), diagnosticsByCode(diagnostics, "VB034")...)
			pos := Position{Line: callLine, Character: len("    Call " + tc.receiver + ".")}
			off := byteOffsetForDocumentPosition(doc, pos)
			hover, err := a.Hover(doc, Position{Line: callLine + 1, Character: len("    " + tc.receiver + ".Co")}, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			fast, fp := a.lightweightProcedureExpressionType(doc, pos, tc.receiver)
			full, fl := a.resolveDocumentExpressionTypeAt(doc, tc.receiver, off)
			base, bp := a.typeDiagnosticBaseType(doc, splitMemberExpression(tc.receiver + "._")[0], off)
			assertIndexedReceiverCase(t, tc.name, callLine, tc.receiver, completion, signature, hover, selected, full, fl, base, bp)
			b, _ := json.Marshal(map[string]any{"hover": hover, "all": diagnostics, "fast": []any{fast, fp}, "full": []any{full, fl}, "base": []any{base, bp}, "case": tc.name, "source": source, "receiver": tc.receiver, "completion": completion, "signature": signature, "diagnostics": selected})
			t.Log("DESIGN_OBSERVATION " + string(b))
		})
	}
}

func assertIndexedReceiverCase(t *testing.T, name string, line int, receiver string, completion []Completion, signature *SignatureHelp, hover *Hover, diagnostics []Diagnostic, full string, fullOK bool, base string, baseOK bool) {
	t.Helper()
	switch name {
	case "unknown scalar index", "zero arg property indexed", "string index", "local scalar", "module scalar", "With root", "With property", "With relative", "nested With", "NoRef direct", "NoRef index", "shadow", "order VBIDE indexed", "order Other indexed", "array of known", "function of known":
		if len(completion) != 0 || (signature != nil && len(signature.Signatures) > 0) || hover != nil || len(diagnostics) != 0 {
			t.Fatalf("unknown index gained collection facts: completion=%+v signature=%+v hover=%+v diagnostics=%+v", completion, signature, hover, diagnostics)
		}
		if name == "array of known" || name == "function of known" {
			if !fullOK || full != "Owned.KnownElements" || !baseOK || base != "Owned.KnownElements" {
				t.Fatalf("call/array result indexed twice: full=%q/%t base=%q/%t", full, fullOK, base, baseOK)
			}
		}
		return
	case "shadow direct":
		// The pre-existing completion-only module-shadow limitation is documented,
		// not promoted to a desired contract. Signature/diagnostics must stay silent.
		if (signature != nil && len(signature.Signatures) > 0) || hover != nil || len(diagnostics) != 0 {
			t.Fatalf("Object shadow acquired known member facts: %+v %+v %+v", signature, hover, diagnostics)
		}
		return
	case "order Other":
		if !hasCompletion(completion, "OtherOnly") || hasCompletion(completion, "Import") || (signature != nil && len(signature.Signatures) > 0) || len(diagnostics) != 0 {
			t.Fatalf("unqualified reference order changed: %+v %+v %+v", completion, signature, diagnostics)
		}
		return
	case "With direct", "With relative direct", "order VBIDE", "order Other qualified":
		if signature == nil || len(signature.Signatures) != 1 {
			t.Fatalf("direct/scoped signature lost: %+v", signature)
		}
		if name != "With direct" && !hasCompletion(completion, "Import") {
			t.Fatalf("direct/scoped completion lost: %+v", completion)
		}
		if name == "With direct" && (hover == nil || !strings.Contains(hover.Contents, "Long")) {
			t.Fatalf("direct With hover lost: %+v", hover)
		}
		if (name == "order VBIDE" || name == "order Other qualified") && (!strings.Contains(signature.Signatures[0].Label, "file As String") || !strings.HasSuffix(signature.Signatures[0].Label, "As String")) {
			t.Fatalf("local signature supplemented by embedded metadata: %+v", signature)
		}
		assertIndexedArityRange(t, diagnostics, line, receiver)
		return
	}
	if !hasCompletion(completion, "Count") || !hasCompletion(completion, "Import") {
		t.Fatalf("known receiver completion lost: %+v", completion)
	}
	if signature == nil || len(signature.Signatures) != 1 || !strings.Contains(signature.Signatures[0].Label, "filename As String") || !strings.Contains(signature.Signatures[0].Label, "As VBIDE.VBComponent") {
		t.Fatalf("known receiver signature lost: %+v", signature)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Long") {
		t.Fatalf("known receiver hover lost: %+v", hover)
	}
	if !fullOK || full != "VBIDE.VBComponents" {
		t.Fatalf("known result changed: %q %t", full, fullOK)
	}
	assertIndexedArityRange(t, diagnostics, line, receiver)
	ro := diagnosticsByCode(diagnostics, "VB034")
	want := Range{Start: Position{Line: line + 1, Character: len("    " + receiver + ".")}, End: Position{Line: line + 1, Character: len("    " + receiver + ".Count")}}
	if len(ro) != 1 || ro[0].Range != want {
		t.Fatalf("known read-only range changed: %+v want %+v", ro, want)
	}
}

func assertIndexedArityRange(t *testing.T, diagnostics []Diagnostic, line int, receiver string) {
	t.Helper()
	ds := diagnosticsByCode(diagnostics, "VB045")
	want := Range{Start: Position{Line: line, Character: len("    Call ")}, End: Position{Line: line, Character: len("    Call " + receiver + ".Import()")}}
	if len(ds) != 1 || ds[0].Range != want {
		t.Fatalf("known required-argument range changed: %+v want %+v", ds, want)
	}
}
