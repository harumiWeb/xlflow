package lspserver

import (
	"encoding/json"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
	formsedit "github.com/harumiWeb/xlflow/internal/vba/userforms/spec/edit"
)

func TestObservedBoundaryLSPDiagnosticsAndRetention(t *testing.T) {
	server := &Server{opts: Options{RootDir: t.TempDir(), Config: config.Default()}}
	for _, test := range []struct {
		name, prog, block, path, code string
		valid, retained               bool
		line                          int
	}{
		{"whitespace", " ", "    observed:\n      multiLine: false\n", "", "", true, true, 0},
		{"legacy-custom", "Vendor.Custom.1", "    observed:\n      textAlign: 2\n", "", "", true, true, 0},
		{"mixed-custom", "Vendor.Custom.1", "    observed:\n      textAlign: 2\n      multiLine: false\n", "controls[0].observed.multiLine", "UFV005", false, false, 11},
		{"parent-case", "", "    Observed:\n      multiLine: false\n      bogus: 1\n", "controls[0].Observed", "UFV001", false, false, 9},
		{"parent-null", "", "    Observed: null\n", "controls[0].Observed", "UFV001", false, false, 9},
		{"parent-coexist", "", "    observed: null\n    Observed: {multiLine: false}\n", "controls[0].Observed", "UFV001", false, false, 10},
		{"child-case", "Vendor.Custom.1", "    observed:\n      MultiLine: null\n", "controls[0].observed.MultiLine", "UFV001", false, false, 10},
		{"unknown", "", "    observed:\n      bogus: 1\n", "controls[0].observed.bogus", "UFV001", false, false, 10},
		{"canonical-null", "", "    observed: null\n", "", "", true, false, 0},
		{"tracked-null", "", "    observed:\n      multiLine: null\n", "", "", true, true, 0},
	} {
		t.Run(test.name, func(t *testing.T) {
			source := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform: {name: Main}\ncontrols:\n  - id: text\n    name: Text1\n    type: TextBox\n    progId: '" + test.prog + "'\n" + test.block
			diagnostics := userFormYAMLDiagnostics(intel.Document{Path: "Main.yaml", Source: source})
			uri := pathToFileURI(filepath.Join(server.opts.RootDir, "src/forms/specs/Main.yaml"))
			preview := server.userFormPreview(userFormPreviewParams{URI: uri, Version: 1, Text: source, PropertyEditorVersion: 1})
			if test.valid {
				if len(diagnostics) != 0 || preview.Error != nil || preview.Document == nil || preview.PropertyGrid == nil {
					t.Fatalf("valid snapshot rejected: %+v %+v", diagnostics, preview)
				}
				if (preview.Document.Controls[0].Observed != nil) != test.retained {
					t.Fatal("snapshot presence changed")
				}
				for _, field := range []string{"multiLine", "textAlign"} {
					if preview.PropertyGrid.Controls["text"].Values[field].Present {
						t.Fatal("snapshot promoted into Property Grid")
					}
				}
				result := server.userFormEdit(userFormEditParams{URI: uri, Version: 1, Text: source, Operations: []formsedit.Operation{{Type: formsedit.SetControlProperty, ControlID: "text", Field: "text", Value: "changed", ValuePresent: true}}})
				if result.Error != nil {
					t.Fatalf("unrelated source edit failed: %+v", result.Error)
				}
				updated, err := applyLSPTextEdits(source, result.Edits)
				if err != nil {
					t.Fatal(err)
				}
				doc, err := forms.ParseFormSpec(forms.SpecInput{Format: "yaml"}, []byte(updated))
				if err != nil {
					t.Fatal(err)
				}
				before, _ := json.Marshal(preview.Document.Controls[0].Observed)
				after, _ := json.Marshal(doc.Controls[0].Observed)
				if string(before) != string(after) {
					t.Fatal("source edit changed snapshot metadata")
				}
			} else {
				if preview.Error == nil {
					t.Fatal("preview accepted invalid snapshot")
				}
				issues, err := forms.ValidateFormSpecSource(forms.SpecInput{Format: "yaml"}, []byte(source))
				if err != nil {
					t.Fatal(err)
				}
				found := false
				for _, issue := range issues {
					found = found || issue.Field == test.path && issue.Code == test.code
				}
				if !found {
					t.Fatalf("exact source issue missing: %+v", issues)
				}
				found = false
				for _, d := range diagnostics {
					if d.Code == test.code && d.Range.Start.Line == test.line {
						found = true
						if test.code == "UFV001" && strings.Contains(test.name, "case") && !strings.Contains(d.Message, "canonical") {
							t.Fatalf("canonical explanation lost: %+v", d)
						}
					}
				}
				if !found {
					t.Fatalf("exact LSP range missing: %+v", diagnostics)
				}
			}
		})
	}
}
