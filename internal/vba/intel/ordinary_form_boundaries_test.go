package intel

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestOrdinaryFormAuthoredBoundaries(t *testing.T) {
	root := t.TempDir()
	if err := os.CopyFS(root, os.DirFS(filepath.Join("..", "..", "..", "testdata", "userform-normal-workflow"))); err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	a := Analyzer{RootDir: root, Config: config.Default(), DB: db}
	getter := "Private Property Get Title() As String\nEnd Property\n"
	for _, tc := range []struct{ name, decl, statement, want string }{
		{"valid read", getter, "Debug.Print Me.Title", "Property Get Title() As String"},
		{"valid lone getter direct", getter, "Me.Title = vbNullString", "Property Get Title() As String"},
		{"duplicate read", getter + getter, "Debug.Print Me.Title", ""},
		{"mixed read", "Private Title As String\n" + getter, "Debug.Print Me.Title", ""},
		{"mismatch read", getter + "Private Property Let Title(ByVal value As Long)\nEnd Property\n", "Debug.Print Me.Title", ""},
		{"valid set", "Private Property Set Title(ByVal value As Object)\nEnd Property\n", "Set Me.Title = Nothing", "Property Set Title"},
		{"invalid getter", "Private Property Get Title(Optional x As Long, y As Long) As String\nEnd Property\n", "Debug.Print Me.Title", ""},
		{"invalid lone getter direct", "Private Property Get Title(Optional x As Long, y As Long) As String\nEnd Property\n", "Me.Title = vbNullString", ""},
		{"colon unicode", getter, "Debug.Print \"é😀:x\": Debug.Print Me.Title", "Property Get Title"},
		// Keep the pre-existing generic hover in non-code text; do not treat
		// a quoted/commented prefix as an authored member expression.
		{"comment", getter, "' Debug.Print Me.Title", "Title As String"},
		{"string", getter, "Debug.Print \"Debug.Print Me.Title\"", "Title As String"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			prefix := "Option Explicit\n" + tc.decl + "Private Sub Probe()\n"
			doc := Document{Path: filepath.Join(root, "src", "forms", "code", "Dialog.bas"), ModuleKind: "form", Source: prefix + tc.statement + "\nEnd Sub\n"}
			i := strings.Index(tc.statement, "Me.Title") + 3
			h, err := a.Hover(doc, Position{Line: strings.Count(prefix, "\n"), Character: utf16Len(tc.statement[:i]) + 1}, nil)
			if err != nil || (h != nil) != (tc.want != "") {
				t.Fatalf("hover=%+v err=%v want=%q", h, err, tc.want)
			}
			if h != nil && !strings.Contains(h.Contents, tc.want) {
				t.Fatalf("hover=%q want=%q", h.Contents, tc.want)
			}
			if (tc.name == "comment" || tc.name == "string") && strings.Contains(h.Contents, "Property Get") {
				t.Fatalf("non-code prefix was interpreted: %q", h.Contents)
			}
		})
	}
	for _, decl := range []string{"", "Private ComboBox1 As Excel.Worksheet\n", "Private ComboBox1 As Object\n", "Private ComboBox1 As String\nPrivate ComboBox1 As Long\n", "Private Property Get ComboBox1() As String\nEnd Property\n", "Private ComboBox1 As String\nPrivate Property Get ComboBox1() As String\nEnd Property\n"} {
		doc := Document{Path: filepath.Join(root, "src", "forms", "code", "Dialog.bas"), ModuleKind: "form", Source: "Option Explicit\n" + decl + "Private Sub Probe()\n Dim ComboBox1 As Excel.Worksheet\n Me.ComboBox1.Text = \"x\"\nEnd Sub\n"}
		got, ok := a.ResolveDocumentExpressionTypeAt(doc, "Me.ComboBox1.Text", 4)
		if (decl == "") != ok || (ok && got != "String") {
			t.Fatalf("decl=%q type=%q ok=%v", decl, got, ok)
		}
		r, ready := a.NewDocumentExpressionTypeResolver(doc)
		if !ready {
			t.Fatal("resolver unavailable")
		}
		_, prepared := r.ResolveAt("Me.ComboBox1.Text", 4)
		if prepared != (decl == "") {
			t.Fatalf("prepared decl=%q resolved=%v", decl, prepared)
		}
		if got, ok := a.ResolveDocumentExpressionTypeAt(doc, `Me.Controls("ComboBox1").Text`, 4); !ok || got != "String" {
			t.Fatalf("explicit Controls lost %q %v", got, ok)
		}
	}
}
