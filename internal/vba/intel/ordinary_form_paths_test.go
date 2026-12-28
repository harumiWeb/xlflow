package intel

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestOrdinaryFormPathRepresentations(t *testing.T) {
	fixture, err := filepath.Abs(filepath.Join("..", "..", "..", "testdata", "userform-normal-workflow"))
	if err != nil {
		t.Fatal(err)
	}
	t.Chdir(t.TempDir())
	cwd, err := os.Getwd()
	if err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	represent := func(t *testing.T, base, path string, relative bool) string {
		t.Helper()
		if !relative {
			return path
		}
		value, err := filepath.Rel(base, path)
		if err != nil {
			t.Fatal(err)
		}
		return value
	}
	for _, external := range []bool{false, true} {
		root := t.TempDir()
		if err := os.CopyFS(root, os.DirFS(fixture)); err != nil {
			t.Fatal(err)
		}
		forms := filepath.Join(root, "src", "forms")
		if external {
			destination := filepath.Join(t.TempDir(), "forms")
			if err := os.Rename(forms, destination); err != nil {
				t.Fatal(err)
			}
			forms = destination
		}
		path := filepath.Join(forms, "code", "Dialog.bas")
		source, err := os.ReadFile(path)
		if err != nil {
			t.Fatal(err)
		}
		for _, relativeRoot := range []bool{false, true} {
			for _, relativeDocument := range []bool{false, true} {
				for _, relativeForms := range []bool{false, true} {
					// External configured roots retain their existing absolute-root
					// contract; the inner fixture covers all eight representations.
					if external && relativeForms {
						continue
					}
					name := fmt.Sprintf("external=%t/rootRel=%t/documentRel=%t/formsRel=%t", external, relativeRoot, relativeDocument, relativeForms)
					t.Run(name, func(t *testing.T) {
						project := represent(t, cwd, root, relativeRoot)
						document := represent(t, cwd, path, relativeDocument)
						configured := represent(t, root, forms, relativeForms)
						cfg := config.Default()
						cfg.Src.Forms = configured
						a := Analyzer{RootDir: project, Config: cfg, DB: db}
						doc := Document{Path: document, Source: string(source), ModuleKind: "form"}
						if got, ok := a.ResolveDocumentExpressionTypeAt(doc, "Me.ComboBox1.Text", 3); !ok || got != "String" {
							t.Fatalf("same configured form lost: root=%q document=%q forms=%q type=%q ok=%v", project, document, configured, got, ok)
						}
					})
				}
			}
		}
	}
}

func TestOrdinaryFormPathOwnershipAndReadErrors(t *testing.T) {
	root := t.TempDir()
	if err := os.CopyFS(root, os.DirFS(filepath.Join("..", "..", "..", "testdata", "userform-normal-workflow"))); err != nil {
		t.Fatal(err)
	}
	forms := filepath.Join(root, "src", "forms")
	path := filepath.Join(forms, "code", "Dialog.bas")
	source, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name, path string
		readError  bool
	}{
		{"nearby code directory", filepath.Join(forms, "code-extra", "Dialog.bas"), false},
		{"nested code directory", filepath.Join(forms, "nested", "code", "Dialog.bas"), false},
		{"neighbor root", filepath.Join(root, "src", "forms-other", "code", "Dialog.bas"), false},
		{"outside owner", filepath.Join(t.TempDir(), "code", "Dialog.bas"), false},
		{"wrong form pair", filepath.Join(forms, "code", "Other.bas"), false},
		{"project-relative is not cwd-relative", "src/forms/code/Dialog.bas", false},
		{"Designer read error", path, true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			a := Analyzer{RootDir: root, Config: config.Default(), DB: db}
			if tc.readError {
				a.ReadFormSource = func(string) ([]byte, error) { return nil, errors.New("owned Designer read failed") }
			}
			doc := Document{Path: tc.path, Source: string(source), ModuleKind: "form"}
			if got, ok := a.ResolveDocumentExpressionTypeAt(doc, "Me.ComboBox1.Text", 3); ok {
				t.Fatalf("unproved owner supplied type %q", got)
			}
		})
	}
	t.Run("cwd is project", func(t *testing.T) {
		t.Chdir(root)
		a := Analyzer{RootDir: ".", Config: config.Default(), DB: db}
		doc := Document{Path: "src/forms/code/Dialog.bas", Source: string(source), ModuleKind: "form"}
		if got, ok := a.ResolveDocumentExpressionTypeAt(doc, "Me.ComboBox1.Text", 3); !ok || got != "String" {
			t.Fatalf("cwd-relative path in project lost: %q %v", got, ok)
		}
	})
}

func TestOrdinaryFormPathNormalizationErrorsWithholdPositives(t *testing.T) {
	if runtime.GOOS != "linux" {
		t.Skip("Linux deleted-cwd error fixture; portable read errors are covered separately")
	}
	root := t.TempDir()
	forms := filepath.Join(root, "src", "forms")
	if err := os.MkdirAll(filepath.Join(forms, "code"), 0755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(forms, "Dialog.frm"), []byte("VERSION 5.00\nBegin VB.UserForm Dialog\n Begin MSForms.ComboBox ComboBox1\n End\nEnd\nAttribute VB_Name = \"Dialog\"\n"), 0600); err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	removed := t.TempDir()
	t.Chdir(removed)
	if err := os.Remove(removed); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Getwd(); err == nil {
		t.Fatal("deleted working directory unexpectedly resolves")
	}
	for _, documentFailure := range []bool{false, true} {
		t.Run(fmt.Sprintf("documentFailure=%t", documentFailure), func(t *testing.T) {
			cfg := config.Default()
			a := Analyzer{RootDir: ".", Config: cfg, DB: db}
			doc := Document{Path: filepath.Join(root, "src", "forms", "code", "Dialog.bas"), ModuleKind: "form", Source: "Option Explicit\nPrivate mTitle As String\nPrivate Sub Probe()\n Me.ComboBox1.Text = vbNullString\n Me.mTitle = vbNullString\nEnd Sub\n"}
			if documentFailure {
				a.RootDir = root
				a.Config.Src.Forms = filepath.Join(root, "src", "forms")
				doc.Path = filepath.Join("src", "forms", "code", "Dialog.bas")
			}
			a.ReadFormSource = func(string) ([]byte, error) {
				t.Fatal("normalization error reached the Designer producer")
				return nil, nil
			}
			if got := a.withNormalFormPositives(doc); len(got.positiveFormLookup) != 0 {
				t.Fatal("normalization error supplied positive control facts")
			}
			if got, ok := a.ResolveDocumentExpressionTypeAt(doc, "Me.ComboBox1.Text", 3); ok {
				t.Fatalf("public query borrowed legacy Designer type %q", got)
			}
			// The existing source-symbol inspector also needs normalized paths;
			// deleted-cwd does not establish authored declaration authority.
			if h, err := a.Hover(doc, Position{Line: 3, Character: 7}, nil); err != nil || h != nil {
				t.Fatalf("public hover borrowed legacy Designer: hover=%+v err=%v", h, err)
			}
		})
	}
}
