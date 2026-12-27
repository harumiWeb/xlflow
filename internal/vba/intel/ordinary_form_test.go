package intel

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
	"unicode/utf16"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestOrdinaryCanonicalFormPositiveQueries(t *testing.T) {
	root, err := filepath.Abs(filepath.Join("..", "..", "..", "testdata", "userform-normal-workflow"))
	if err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(root, "src", "forms", "code", "Dialog.bas")
	source, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	a := Analyzer{RootDir: root, Config: config.Default(), DB: db}
	doc := Document{Path: path, Source: string(source), ModuleKind: "form"}
	for expr, want := range map[string]string{
		"Me.ComboBox1":                                "MSForms.ComboBox",
		"Me.ComboBox1.ShowDropButtonWhen":             "MSForms.fmShowDropButtonWhen",
		`Me.Controls("ComboBox1").ShowDropButtonWhen`: "MSForms.fmShowDropButtonWhen",
	} {
		if got, ok := a.ResolveDocumentExpressionTypeAt(doc, expr, 3); !ok || got != want {
			t.Errorf("%s = %s,%v, want %s", expr, got, ok, want)
		}
	}
	for _, expr := range []string{`Me.Controls("ComboBox" & "1").Text`, `Me.Controls(key).Text`, `Me.Missing.Text`} {
		if got, ok := a.ResolveDocumentExpressionTypeAt(doc, expr, 3); ok {
			t.Errorf("unsupported %s resolved %s", expr, got)
		}
	}
	if got, ok := a.ResolveDocumentExpressionTypeForDiagnosticsAt(doc, "Me.ComboBox1.ShowDropButtonWhen", 3); ok {
		t.Fatalf("positive-only projection reached diagnostic typing: %s", got)
	}
	memberLine := " Debug.Print \"é😀\": Me.ComboBox1.ShowDropButtonWhen = fmShowDropButtonWhenAlways"
	doc.Source = "Option Explicit\nPrivate Sub UserForm_Initialize()\n" + memberLine + "\nEnd Sub\n"
	start := len(utf16.Encode([]rune(memberLine[:strings.Index(memberLine, "ShowDropButtonWhen")])))
	h, err := a.Hover(doc, Position{Line: 2, Character: start + 2}, nil)
	if err != nil || h == nil || !strings.Contains(h.Contents, "MSForms.ComboBox") || h.Range.Start.Character != start || h.Range.End.Character != start+len("ShowDropButtonWhen") {
		t.Fatalf("member hover/range = %+v, %v", h, err)
	}
	items, err := a.Completions(doc, Position{Line: 2, Character: start + 5}, nil)
	if err != nil {
		t.Fatal(err)
	}
	found := false
	for _, item := range items {
		found = found || item.Label == "ShowDropButtonWhen"
		if item.Label == "ShowDropButtonWhen" && (item.ReplaceRange == nil || item.ReplaceRange.Start.Character != start || item.ReplaceRange.End.Character != start+len("ShowDropButtonWhen")) {
			t.Fatalf("completion replacement range = %+v", item.ReplaceRange)
		}
	}
	if !found {
		t.Fatalf("member completions = %+v", items)
	}
	// Locals retain their source type, while explicit Me still selects the form.
	doc.Source = "Sub Probe()\n Dim ComboBox1 As Excel.Worksheet\n Debug.Print ComboBox1.Name\nEnd Sub\n"
	if got, ok := a.ResolveDocumentExpressionTypeAt(doc, "ComboBox1", 2); !ok || got != "Excel.Worksheet" {
		t.Fatalf("local shadow = %s,%v", got, ok)
	}
	a.SourceOnly = true
	if got, ok := a.ResolveDocumentExpressionTypeAt(doc, "Me.ComboBox1.Text", 2); ok {
		t.Fatalf("source-only read disk Designer: %s", got)
	}
}
