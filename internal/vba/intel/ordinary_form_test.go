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
	cwd, err := os.Getwd()
	if err != nil {
		t.Fatal(err)
	}
	relativeRoot, err := filepath.Rel(cwd, root)
	if err != nil {
		t.Fatal(err)
	}
	relative := a
	relative.RootDir = relativeRoot
	if got, ok := relative.ResolveDocumentExpressionTypeAt(doc, "Me.ComboBox1.Text", 3); !ok || got != "String" {
		t.Fatalf("relative project root lost absolute sidecar: %s,%v", got, ok)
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

func TestConfiguredFormRootSavedCandidatesAndWorkspace(t *testing.T) {
	for _, location := range []string{"relative", "absolute inside", "absolute outside"} {
		t.Run(location, func(t *testing.T) {
			root := t.TempDir()
			cfg := config.Default()
			forms := filepath.Join(root, "src", "forms")
			if location == "absolute outside" {
				forms = filepath.Join(t.TempDir(), "forms")
			}
			if location != "relative" {
				cfg.Src.Forms = forms
			}
			if err := os.MkdirAll(forms, 0755); err != nil {
				t.Fatal(err)
			}
			path := filepath.Join(forms, "Dialog.frm")
			if err := os.WriteFile(path, []byte("Option Explicit\n"), 0644); err != nil {
				t.Fatal(err)
			}
			a := Analyzer{RootDir: root, Config: cfg}
			paths := a.candidateFormPaths(Document{Path: filepath.Join(forms, "code", "Dialog.bas")})
			if len(paths) == 0 || paths[0] != path {
				t.Fatalf("candidate paths=%v", paths)
			}
			docs, err := a.workspaceDocuments(nil)
			if err != nil || len(docs) != 1 || docs[0].Path != path || docs[0].ModuleKind != "form" {
				t.Fatalf("workspace docs=%+v err=%v", docs, err)
			}
			a.SourceOnly = true
			if got := a.candidateFormPaths(Document{Path: path}); len(got) != 0 {
				t.Fatalf("source-only candidates=%v", got)
			}
		})
	}
}

func TestOrdinaryFormCustomMeHover(t *testing.T) {
	root := t.TempDir()
	fixture := filepath.Join("..", "..", "..", "testdata", "userform-normal-workflow")
	if err := os.CopyFS(root, os.DirFS(fixture)); err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	a := Analyzer{RootDir: root, Config: config.Default(), DB: db}
	source := "Option Explicit\nPrivate mTitle As String\nPrivate Sub RefreshView()\nEnd Sub\nPrivate Sub Probe()\n Me.mTitle = \"x\"\n Me.RefreshView\n Me.ComboBox1.Text = \"x\"\n Me.Missing\nEnd Sub\n"
	doc := Document{Path: filepath.Join(root, "src", "forms", "code", "Dialog.bas"), ModuleKind: "form", Source: source}
	for _, tc := range []struct {
		line            int
		word, wantHover string
	}{{5, "mTitle", "mTitle As String"}, {6, "RefreshView", "Sub RefreshView()"}, {7, "ComboBox1", "ComboBox1 As MSForms.ComboBox"}, {8, "Missing", ""}} {
		h, err := a.Hover(doc, Position{Line: tc.line, Character: 6}, nil)
		if err != nil || (h != nil) != (tc.wantHover != "") {
			t.Fatalf("%s: %+v %v", tc.word, h, err)
		}
		if h != nil && !strings.Contains(h.Contents, tc.wantHover) {
			t.Fatalf("%s hover = %q, want %q", tc.word, h.Contents, tc.wantHover)
		}
	}
	// Invalid current Designer cannot supply old controls, but authored fields
	// remain independently available from the current code revision.
	a.ReadFormSource = func(string) ([]byte, error) { return []byte("invalid: ["), nil }
	h, _ := a.Hover(doc, Position{Line: 5, Character: 6}, nil)
	if h == nil || !strings.Contains(h.Contents, "mTitle As String") {
		t.Fatal("custom field lost with unavailable Designer")
	}
	h, _ = a.Hover(doc, Position{Line: 7, Character: 6}, nil)
	if h != nil {
		t.Fatalf("unknown Designer control leaked: %+v", h)
	}
	doc.Source = strings.ReplaceAll(source, "Private mTitle As String", "Private mTitle As String\nPrivate mTitle As Long")
	h, _ = a.Hover(doc, Position{Line: 6, Character: 6}, nil)
	if h != nil {
		t.Fatalf("ambiguous field became positive: %+v", h)
	}
}

func TestOrdinaryFormPropertyAccessorHover(t *testing.T) {
	root := t.TempDir()
	if err := os.CopyFS(root, os.DirFS(filepath.Join("..", "..", "..", "testdata", "userform-normal-workflow"))); err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	a := Analyzer{RootDir: root, Config: config.Default(), DB: db}
	getter := "Private Property Get Title() As String\n Title = \"x\"\nEnd Property\n"
	setter := "Private Property Let Title(ByVal value As String)\nEnd Property\n"
	for _, tc := range []struct {
		name, decl, uses, wantHover string
	}{
		{"get let", getter + setter, " Me.Title = \"x\"\n Debug.Print Me.Title\n", "Property Get Title() As String"},
		{"get set", "Private Property Get Title() As Object\n Set Title = Nothing\nEnd Property\nPrivate Property Set Title(ByVal value As Object)\nEnd Property\n", " Set\tMe.Title = Nothing\n Debug.Print Me.Title\n", "Property Get Title() As Object"},
		{"unrelated duplicate fields", "Private other As Long\nPrivate other As Long\n" + getter + setter, " Me.Title = vbNullString\n Debug.Print Me.Title\n", "Property Get Title() As String"},
		{"unrelated property mismatch", getter + setter + "Private Property Get Other() As Long\nEnd Property\nPrivate Property Let Other(ByVal value As String)\nEnd Property\n", " Me.Title = vbNullString\n", "Property Get Title() As String"},
		{"unrelated same-name locals", getter + setter + "Private Sub Other()\n Dim Title As Long\n Dim Title As Long\nEnd Sub\n", " Me.Title = vbNullString\n", "Property Get Title() As String"},
		{"lone let", setter, " Me.Title = \"x\"\n", "Property Let Title(ByVal value As String)"},
		{"lone set", "Private Property Set Title(ByVal value As Object)\nEnd Property\n", " Set\tMe.Title = Nothing\n", "Property Set Title(ByVal value As Object)"},
		{"lone let missing value", "Private Property Let Title()\nEnd Property\n", " Me.Title = \"x\"\n", ""},
		{"lone set missing value", "Private Property Set Title()\nEnd Property\n", " Set\tMe.Title = Nothing\n", ""},
		{"lone set scalar value", "Private Property Set Title(ByVal value As String)\nEnd Property\n", " Set\tMe.Title = Nothing\n", ""},
		{"selected invalid signature", strings.ReplaceAll(getter, "Title()", "Title(ParamArray values() As Long)") + strings.ReplaceAll(setter, "ByVal value As String", "ParamArray values() As Long, ByVal value As String"), " Me.Title = vbNullString\n", ""},
		{"duplicate", getter + getter + setter, " Me.Title = \"x\"\n", ""},
		{"mismatch", getter + strings.ReplaceAll(setter, "As String", "As Long"), " Me.Title = \"x\"\n", ""},
		{"mixed", "Private Title As String\n" + getter + setter, " Me.Title = \"x\"\n", ""},
		{"index mismatch", getter + strings.ReplaceAll(setter, "ByVal value", "ByVal index As Long, ByVal value"), " Me.Title = \"x\"\n", ""},
	} {
		t.Run(tc.name, func(t *testing.T) {
			source := "Option Explicit\n" + tc.decl + "Private Sub Probe()\n" + tc.uses + "End Sub\n"
			doc := Document{Path: filepath.Join(root, "src", "forms", "code", "Dialog.bas"), ModuleKind: "form", Source: source}
			for line, text := range strings.Split(source, "\n") {
				if i := strings.Index(text, "Me.Title"); i >= 0 {
					h, e := a.Hover(doc, Position{Line: line, Character: i + 4}, nil)
					wantHover := tc.wantHover
					// Existing Debug.Print receiver extraction returns a typed
					// declaration hover; direct Me positions select the accessor.
					if wantHover != "" && strings.HasPrefix(strings.TrimSpace(text), "Debug.Print") {
						wantHover = "Title As String"
						if strings.Contains(tc.wantHover, "As Object") {
							wantHover = "Title As Object"
						}
					}
					if e != nil || (h != nil) != (tc.wantHover != "") {
						t.Fatalf("hover %+v err %v want %q", h, e, tc.wantHover)
					}
					if h != nil && !strings.Contains(h.Contents, wantHover) {
						t.Fatalf("hover = %q, want %q", h.Contents, wantHover)
					}
				}
			}
		})
	}
}

func TestOrdinaryFormRejectedAuthoredControlHover(t *testing.T) {
	root := t.TempDir()
	if err := os.CopyFS(root, os.DirFS(filepath.Join("..", "..", "..", "testdata", "userform-normal-workflow"))); err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	a := Analyzer{RootDir: root, Config: config.Default(), DB: db}
	getter := "Private Property Get ComboBox1() As String\n ComboBox1 = \"x\"\nEnd Property\n"
	setter := "Private Property Let ComboBox1(ByVal value As String)\nEnd Property\n"
	for _, tc := range []struct{ name, decl, wantHover string }{
		{"control without authored match", "", "ComboBox1 As MSForms.ComboBox"},
		{"valid authored group", getter + setter, "Property Get ComboBox1() As String"},
		{"duplicate fields", "Private ComboBox1 As String\nPrivate ComboBox1 As Long\n", ""},
		{"mixed field and getter", "Private ComboBox1 As String\n" + getter, ""},
		{"mismatched accessors", getter + strings.ReplaceAll(setter, "As String", "As Long"), ""},
	} {
		t.Run(tc.name, func(t *testing.T) {
			source := "Option Explicit\n" + tc.decl + "Private Sub Probe()\n Me.ComboBox1 = vbNullString\nEnd Sub\n"
			doc := Document{Path: filepath.Join(root, "src", "forms", "code", "Dialog.bas"), ModuleKind: "form", Source: source}
			line := strings.Count("Option Explicit\n"+tc.decl+"Private Sub Probe()\n", "\n")
			h, err := a.Hover(doc, Position{Line: line, Character: len(" Me.") + 2}, nil)
			if err != nil || (h != nil) != (tc.wantHover != "") {
				t.Fatalf("hover = %+v err=%v want=%q", h, err, tc.wantHover)
			}
			if h != nil && !strings.Contains(h.Contents, tc.wantHover) {
				t.Fatalf("hover = %q, want %q", h.Contents, tc.wantHover)
			}
		})
	}
}
