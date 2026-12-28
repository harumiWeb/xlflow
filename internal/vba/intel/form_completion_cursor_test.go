package intel

import (
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestFormCursorCompletions(t *testing.T) {
	root := t.TempDir()
	if err := os.CopyFS(root, os.DirFS(filepath.Join("..", "..", "..", "testdata", "userform-normal-workflow"))); err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name, declarations, body string
		want                     bool
	}{
		{"direct", "", " Me.ComboBox1.|", true},
		{"literal", "", " Me.Controls(\"ComboBox1\").|", true},
		{"prefix", "", " Me.ComboBox1.Sh|", true},
		{"complete direct", "", " Me.ComboBox1.|ShowDropButtonWhen = 1", true},
		{"complete literal", "", " Me.Controls(\"ComboBox1\").|ShowDropButtonWhen = 1", true},
		{"complete prefix direct", "", " Me.ComboBox1.Sh|owDropButtonWhen = 1", true},
		{"complete prefix literal", "", " Me.Controls(\"ComboBox1\").Sh|owDropButtonWhen = 1", true},
		{"anonymous missing direct", "", " x = (1\n Me.ComboBox1.|", false},
		{"anonymous missing literal", "", " x = (1\n Me.Controls(\"ComboBox1\").|", false},
		{"other receiver", "", " Dim r As Excel.Range\n r.|", false},
		{"local", "", " Dim ComboBox1 As String\n Me.ComboBox1.|", true},
		{"authored", "Private ComboBox1 As String\n", " Me.ComboBox1.|", false},
		{"authored Controls", "Private Controls As Object\n", " Me.Controls(\"ComboBox1\").|", false},
		{"unknown", "", " Me.Missing.|", false},
		{"SourceOnly", "", " Me.ComboBox1.|", false},
		{"wrong owner", "", " Me.ComboBox1.|", false},
		{"unknown type", "", " Me.ComboBox1.|", false},
		{"computed", "", " Me.Controls(key).|", false},
		{"compound", "", " Me.Controls(\"ComboBox1\" & key).|", false},
		{"malformed elsewhere", "", " Dim x As\n Me.ComboBox1.|", false},
		{"second recovery", "", " Me.Missing.\n Me.ComboBox1.|", false},
		{"Rem", "", " Rem note: Me.ComboBox1.|", false},
		{"apostrophe", "", " ' note: Me.ComboBox1.|", false},
		{"string", "", " Debug.Print \"Me.ComboBox1.|\"", false},
		{"conditional", "", "#If TEST Then\n Me.ComboBox1.|\n#End If", false},
		{"Unicode colon", "", " Debug.Print \"é😀:x\": Me.ComboBox1.|", true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			text := "Attribute VB_Name = \"Dialog\"\nOption Explicit\n" + tc.declarations + "Private Sub Probe()\n" + tc.body + "\nEnd Sub\n"
			marker := strings.Index(text, "|")
			source := strings.Replace(text, "|", "", 1)
			line := strings.Count(text[:marker], "\n")
			column := utf16Len(text[strings.LastIndex(text[:marker], "\n")+1 : marker])
			doc := Document{Path: filepath.Join(root, "src", "forms", "code", "Dialog.bas"), ModuleKind: "form", Source: source, Version: 1}
			if tc.name == "wrong owner" {
				doc.Path = filepath.Join(root, "outside", "Dialog.bas")
			}
			snapshot := NewAnalysisSnapshot(doc)
			defer snapshot.Retire()
			doc.Snapshot = snapshot
			a := Analyzer{RootDir: root, Config: config.Default(), DB: db}
			if tc.name == "SourceOnly" {
				a.SourceOnly = true
				a.ReadFormSource = func(string) ([]byte, error) { t.Fatal("SourceOnly read sidecar"); return nil, nil }
			}
			if tc.name == "unknown type" {
				a.DB = vbadb.New()
			}
			before := a.Diagnostics(doc)
			hoverBefore, err := a.Hover(doc, Position{Line: line, Character: column - 2}, nil)
			if err != nil {
				t.Fatal(err)
			}
			items, err := a.Completions(doc, Position{Line: line, Character: column}, nil)
			if err != nil {
				t.Fatal(err)
			}
			found := false
			calculate := false
			for _, item := range items {
				if item.Label == "Calculate" && item.Kind == "method" {
					calculate = true
				}
				if item.Label == "ShowDropButtonWhen" {
					found = true
					if item.Kind != "property" {
						t.Fatalf("kind=%q", item.Kind)
					}
					if tc.name != "prefix" && !strings.HasPrefix(tc.name, "complete") && (item.ReplaceRange == nil || *item.ReplaceRange != (Range{Start: Position{Line: line, Character: column}, End: Position{Line: line, Character: column}})) {
						t.Fatalf("range=%+v", item.ReplaceRange)
					}
					if strings.HasPrefix(tc.name, "complete") {
						start := column
						if strings.Contains(tc.name, "prefix") {
							start -= 2
						}
						want := Range{Start: Position{Line: line, Character: start}, End: Position{Line: line, Character: start + len("ShowDropButtonWhen")}}
						if item.ReplaceRange == nil || *item.ReplaceRange != want {
							t.Fatalf("complete range=%+v want=%+v", item.ReplaceRange, want)
						}
					}
				}
			}
			if found != tc.want {
				t.Fatalf("found=%v want=%v items=%+v", found, tc.want, items)
			}
			if tc.name == "other receiver" && !calculate {
				t.Fatal("existing typed local completion lost")
			}
			if !reflect.DeepEqual(before, a.Diagnostics(doc)) {
				t.Fatal("diagnostics changed")
			}
			hoverAfter, err := a.Hover(doc, Position{Line: line, Character: column - 2}, nil)
			if err != nil || !reflect.DeepEqual(hoverBefore, hoverAfter) {
				t.Fatal("hover changed")
			}
		})
	}
}
