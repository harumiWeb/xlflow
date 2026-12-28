package intel

import (
	"errors"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestOrdinaryFormLegacyOverlay(t *testing.T) {
	root := t.TempDir()
	outside := filepath.Join(t.TempDir(), "code")
	for _, dir := range []string{filepath.Join(root, "src", "forms"), outside} {
		if err := os.MkdirAll(dir, 0755); err != nil {
			t.Fatal(err)
		}
	}
	designer := "VERSION 5.00\nBegin VB.UserForm Dialog\n Begin MSForms.ComboBox ComboBox1\n End\nEnd\nAttribute VB_Name = \"Dialog\"\n"
	first := filepath.Join(root, "src", "forms", "Dialog.frm")
	second := filepath.Join(filepath.Dir(outside), "Dialog.frm")
	for _, path := range []string{first, second} {
		if err := os.WriteFile(path, []byte(designer), 0600); err != nil {
			t.Fatal(err)
		}
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	source := "Option Explicit\nPrivate mTitle As String\nPrivate Sub Probe()\n Me.ComboBox1.Text = vbNullString\n ComboBox1.Text = vbNullString\n Me.mTitle = vbNullString\n Dim value As Variant\n value = ComboBox1\nEnd Sub\n"
	doc := Document{Path: filepath.Join(outside, "Dialog.bas"), ModuleKind: "form", Source: source}
	base := Analyzer{RootDir: root, Config: config.Default(), DB: db}
	before := base.Diagnostics(doc)
	diagnosticType, diagnosticKnown := base.ResolveDocumentExpressionTypeForDiagnosticsAt(doc, "Me.ComboBox1.Text", 3)
	t.Run("no callback keeps saved fallback", func(t *testing.T) {
		if h, err := base.Hover(doc, Position{Line: 3, Character: 6}, []Document{doc}); err != nil || h == nil {
			t.Fatalf("saved default fallback lost: %+v %v", h, err)
		}
	})
	for _, tc := range []struct {
		name, overlay string
		readError     bool
		want          bool
	}{
		{"closed", designer, false, true},
		{"deleted control", strings.ReplaceAll(designer, " Begin MSForms.ComboBox ComboBox1\n End\n", ""), false, false},
		{"empty", "", false, false},
		{"invalid", "VERSION 5.00\nBegin VB.UserForm Dialog\n Begin MSForms.ComboBox ComboBox1\n", false, false},
		{"callback error", "", true, false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			a := base
			var reads []string
			a.ReadFormSource = func(path string) ([]byte, error) {
				reads = append(reads, path)
				if tc.readError {
					return nil, errors.New("owned overlay read error")
				}
				if tc.name == "closed" {
					return os.ReadFile(path) // The callback owns the closed-file fallback.
				}
				return []byte(tc.overlay), nil
			}
			for _, line := range []int{3, 4} {
				column := strings.Index(strings.Split(source, "\n")[line], "ComboBox1")
				h, err := a.Hover(doc, Position{Line: line, Character: column + 2}, []Document{doc})
				if err != nil || (h != nil) != tc.want {
					t.Fatalf("line=%d hover=%+v err=%v want=%v", line, h, err, tc.want)
				}
				items, err := a.Completions(doc, Position{Line: line, Character: strings.Index(strings.Split(source, "\n")[line], "Text") + 2}, []Document{doc})
				if err != nil {
					t.Fatal(err)
				}
				found := false
				for _, item := range items {
					found = found || item.Label == "Text"
				}
				if found != tc.want {
					t.Fatalf("line=%d Text completion=%v want=%v", line, found, tc.want)
				}
			}
			for _, line := range []int{4, 7} {
				column := strings.Index(strings.Split(source, "\n")[line], "ComboBox1") + 2
				items, err := a.Completions(doc, Position{Line: line, Character: column}, []Document{doc})
				if err != nil {
					t.Fatal(err)
				}
				found := false
				for _, item := range items {
					found = found || item.Label == "ComboBox1"
				}
				if found != tc.want {
					t.Fatalf("line=%d generic control completion=%v want=%v", line, found, tc.want)
				}
			}
			if h, err := a.Hover(doc, Position{Line: 5, Character: 6}, []Document{doc}); err != nil || h == nil || !strings.Contains(h.Contents, "mTitle As String") {
				t.Fatalf("authored field lost: %+v %v", h, err)
			}
			if typ, ok := a.ResolveDocumentExpressionTypeAt(doc, "Me.ComboBox1.Text", 3); ok != tc.want || ok && typ != "String" {
				t.Fatalf("public type=%q known=%v want=%v", typ, ok, tc.want)
			}
			prepared, ok := a.NewDocumentExpressionTypeResolver(doc)
			if !ok {
				t.Fatal("prepared resolver unavailable")
			}
			if _, ok := prepared.ResolveAt("Me.ComboBox1.Text", 3); ok != tc.want {
				t.Fatalf("prepared positive=%v want=%v", ok, tc.want)
			}
			if typ, ok := prepared.ResolveDiagnosticAt("Me.ComboBox1.Text", 3); typ != diagnosticType || ok != diagnosticKnown {
				t.Fatalf("prepared diagnostic changed: %q %v; baseline %q %v", typ, ok, diagnosticType, diagnosticKnown)
			}
			if !reflect.DeepEqual(before, a.Diagnostics(doc)) {
				t.Fatal("overlay changed diagnostic payload")
			}
			if len(reads) == 0 || reads[0] != first {
				t.Fatalf("legacy candidate order not used: %v", reads)
			}
			for i, path := range reads {
				if tc.readError {
					if path != []string{first, second}[i%2] {
						t.Fatalf("error candidate order: %v", reads)
					}
				} else if path != first {
					t.Fatalf("successful overlay borrowed later candidate: %v", reads)
				}
			}
		})
	}
	t.Run("authored same-name field", func(t *testing.T) {
		a := base
		a.ReadFormSource = func(string) ([]byte, error) { return nil, errors.New("overlay unavailable") }
		authored := doc
		authored.Source = "Option Explicit\nPrivate ComboBox1 As String\nPrivate Sub Probe()\n ComboBox1 = vbNullString\nEnd Sub\n"
		h, err := a.Hover(authored, Position{Line: 3, Character: 4}, []Document{authored})
		if err != nil || h == nil || !strings.Contains(h.Contents, "ComboBox1 As String") {
			t.Fatalf("authored same-name field lost: %+v %v", h, err)
		}
	})
	t.Run("ordinary outside bas stays standard", func(t *testing.T) {
		a := base
		a.ReadFormSource = func(string) ([]byte, error) { return nil, errors.New("overlay unavailable") }
		standard := doc
		standard.ModuleKind = "standard"
		if h, err := a.Hover(standard, Position{Line: 4, Character: 4}, []Document{standard}); err != nil || h != nil {
			t.Fatalf("standard bas borrowed saved control: %+v %v", h, err)
		}
		if got := a.withNormalFormPositives(standard); got.positiveFormLookup != nil || standard.ModuleKind != "standard" {
			t.Fatal("legacy read acquired configured-form ownership")
		}
		if !reflect.DeepEqual(base.Diagnostics(standard), a.Diagnostics(standard)) {
			t.Fatal("standard diagnostic payload changed")
		}
	})
	t.Run("frm current source and SourceOnly", func(t *testing.T) {
		a := base
		a.ReadFormSource = func(string) ([]byte, error) { t.Fatal("unexpected callback"); return nil, nil }
		frm := Document{Path: second, ModuleKind: "form", Source: designer + source}
		if h, err := a.Hover(frm, Position{Line: strings.Count(designer, "\n") + 3, Character: 6}, nil); err != nil || h == nil {
			t.Fatalf("current frm lost: %+v %v", h, err)
		}
		a.SourceOnly = true
		if h, err := a.Hover(frm, Position{Line: strings.Count(designer, "\n") + 3, Character: 6}, nil); err != nil || h == nil {
			t.Fatalf("SourceOnly current frm lost: %+v %v", h, err)
		}
		if _, ok := a.ResolveDocumentExpressionTypeAt(doc, "Me.ComboBox1.Text", 3); ok {
			t.Fatal("SourceOnly read a sidecar")
		}
	})
}
