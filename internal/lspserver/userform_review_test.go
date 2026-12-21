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

func TestReviewCustomProgIDRawDiagnosticsMatchPreview(t *testing.T) {
	server := &Server{opts: Options{RootDir: t.TempDir(), Config: config.Default()}}
	for _, prog := range []string{"Vendor.Custom.1", "Forms.TextBox.1", ""} {
		source := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform: {name: Main}\ncontrols:\n  - id: text\n    name: Text1\n    type: TextBox\n    progId: '" + prog + "'\n    multiLine: false\n"
		diagnostics := userFormYAMLDiagnostics(intel.Document{Path: "Main.yaml", Source: source})
		preview := server.userFormPreview(userFormPreviewParams{URI: pathToFileURI(filepath.Join(server.opts.RootDir, "src/forms/specs/Main.yaml")), Text: source, PropertyEditorVersion: 1})
		if prog == "Vendor.Custom.1" {
			found := false
			for _, d := range diagnostics {
				if d.Severity == "error" && strings.Contains(d.Message, "controls[0].multiLine") && d.Range.Start.Line == 9 {
					found = true
				}
			}
			if !found || preview.Error == nil {
				t.Fatalf("raw diagnostic/typed preview disagreement: %+v %+v", diagnostics, preview.Error)
			}
		} else if len(diagnostics) != 0 || preview.Error != nil {
			t.Fatalf("valid ProgID rejected: %+v %+v", diagnostics, preview.Error)
		}
	}
}

func TestReviewObservedValuesRetainedByLSPAndSemanticEdits(t *testing.T) {
	server := &Server{opts: Options{RootDir: t.TempDir(), Config: config.Default()}}
	for _, format := range []string{"json", "yaml"} {
		body := []byte(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"text","type":"TextBox","name":"Text1","text":"","observed":{"multiLine":false,"enterKeyBehavior":null,"wordWrap":false,"scrollBars":0,"textAlign":1,"properties":{"Vendor":"keep"}}},{"id":"combo","type":"ComboBox","name":"Combo1","observed":{"showDropButtonWhen":0}}]}`)
		if format == "yaml" {
			doc, err := forms.ParseFormSpec(forms.SpecInput{Format: "json"}, body)
			if err != nil {
				t.Fatal(err)
			}
			body, err = forms.MarshalSnapshot(format, doc)
			if err != nil {
				t.Fatal(err)
			}
		}
		uri := pathToFileURI(filepath.Join(server.opts.RootDir, "src/forms/specs/Main."+format))
		preview := server.userFormPreview(userFormPreviewParams{URI: uri, Text: string(body), PropertyEditorVersion: 1})
		if preview.Error != nil || preview.PropertyGrid == nil || preview.Document == nil {
			t.Fatalf("preview: %+v", preview)
		}
		for id, fields := range map[string][]string{"text": {"multiLine", "enterKeyBehavior", "wordWrap", "scrollBars", "textAlign"}, "combo": {"showDropButtonWhen"}} {
			for _, field := range fields {
				if preview.PropertyGrid.Controls[id].Values[field].Present {
					t.Fatalf("observed %s.%s promoted to editor", id, field)
				}
			}
		}
		result := server.userFormEdit(userFormEditParams{URI: uri, Text: string(body), Operations: []formsedit.Operation{{Type: formsedit.SetControlProperty, ControlID: "text", Field: "text", Value: "changed", ValuePresent: true}}})
		if result.Error != nil {
			t.Fatalf("edit: %+v", result.Error)
		}
		updated, err := applyLSPTextEdits(string(body), result.Edits)
		if err != nil {
			t.Fatal(err)
		}
		doc, err := forms.ParseFormSpec(forms.SpecInput{Format: format}, []byte(updated))
		if err != nil {
			t.Fatal(err)
		}
		for i := range doc.Controls {
			before, _ := json.Marshal(preview.Document.Controls[i].Observed)
			after, _ := json.Marshal(doc.Controls[i].Observed)
			if string(before) != string(after) {
				t.Fatalf("observations lost on unrelated edit: %s -> %s", before, after)
			}
		}
	}
}

func TestFollowupLSPObservedContract(t *testing.T) {
	server := &Server{opts: Options{RootDir: t.TempDir(), Config: config.Default()}}
	for _, test := range []struct {
		key, value, prog string
		valid            bool
	}{
		{"MultiLine", "null", "", false}, {"MULTILINE", "false", "Forms.TextBox.1", false},
		{"multiLine", "false", "Vendor.Custom.1", false}, {"multiLine", "null", "Vendor.Custom.1", true},
		{"multiLine", "false", "Forms.TextBox.1", true}, {"multiLine", "null", "", true},
	} {
		source := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform: {name: Main}\ncontrols:\n  - id: text\n    name: Text1\n    type: TextBox\n    progId: '" + test.prog + "'\n    observed:\n      " + test.key + ": " + test.value + "\n"
		diagnostics := userFormYAMLDiagnostics(intel.Document{Path: "Main.yaml", Source: source})
		preview := server.userFormPreview(userFormPreviewParams{URI: pathToFileURI(filepath.Join(server.opts.RootDir, "src/forms/specs/Main.yaml")), Text: source, PropertyEditorVersion: 1})
		if test.valid {
			if len(diagnostics) != 0 || preview.Error != nil || preview.Document == nil || preview.Document.Controls[0].Observed == nil {
				t.Fatalf("valid observation rejected/lost: %+v %+v", diagnostics, preview)
			}
			if preview.Document.Controls[0].MultiLine != nil {
				t.Fatal("observation promoted to native intent")
			}
		} else {
			found := false
			for _, d := range diagnostics {
				found = found || d.Severity == "error" && d.Range.Start.Line == 10
			}
			if !found || preview.Error == nil {
				t.Fatalf("invalid observation not rejected consistently: %+v %+v", diagnostics, preview.Error)
			}
		}
	}
}
