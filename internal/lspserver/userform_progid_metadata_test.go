package lspserver

import (
	"encoding/json"
	"path/filepath"
	"reflect"
	"slices"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
	formsedit "github.com/harumiWeb/xlflow/internal/vba/userforms/spec/edit"
	"gopkg.in/yaml.v3"
)

func TestProgIDMetadataMatchesValidationAndEditing(t *testing.T) {
	server := &Server{opts: Options{RootDir: t.TempDir(), Config: config.Default()}}
	for _, kind := range []string{"TextBox", "ComboBox"} {
		for _, prog := range []struct {
			name, value string
			present     bool
			editable    bool
		}{
			{"omitted", "", false, true}, {"empty", "", true, true},
			{"space", " ", true, true}, {"whitespace", " \t\r\n ", true, true},
			{"matching", "Forms." + kind + ".1", true, true},
			{"padded-matching", " forms." + kind + ".1 \t", true, true},
			{"custom", "Vendor.Custom.1", true, false},
		} {
			for _, format := range []string{"json", "yaml"} {
				t.Run(kind+"/"+prog.name+"/"+format, func(t *testing.T) {
					control := map[string]any{"id": "control", "name": "Control1", "type": kind}
					if prog.present {
						control["progId"] = prog.value
					}
					input := map[string]any{"schemaVersion": 1, "kind": "xlflow.userform", "basis": "designer", "form": map[string]any{"name": "Main"}, "controls": []any{control}}
					var source []byte
					var err error
					if format == "json" {
						source, err = json.Marshal(input)
					} else {
						source, err = yaml.Marshal(input)
					}
					if err != nil {
						t.Fatal(err)
					}
					uri := pathToFileURI(filepath.Join(server.opts.RootDir, "src/forms/specs/Main."+format))
					preview := server.userFormPreview(userFormPreviewParams{URI: uri, Version: 1, Text: string(source), PropertyEditorVersion: 1})
					if preview.Error != nil || preview.PropertyError != nil || preview.PropertyGrid == nil {
						t.Fatalf("preview: %+v", preview)
					}
					grid, err := formsedit.PropertyGrid(forms.SpecInput{Format: format}, source, 1)
					if err != nil || !reflect.DeepEqual(grid, *preview.PropertyGrid) {
						t.Fatalf("spec metadata/LSP mismatch: %v", err)
					}
					// Check the actual wire payload consumed by Designer as well as the Go DTO.
					wire, err := json.Marshal(preview.PropertyGrid)
					if err != nil {
						t.Fatal(err)
					}
					var delivered formsedit.PropertyGridData
					if err := json.Unmarshal(wire, &delivered); err != nil {
						t.Fatal(err)
					}
					fields := []string{"multiLine", "enterKeyBehavior", "wordWrap", "scrollBars"}
					if kind == "ComboBox" {
						fields = []string{"showDropButtonWhen"}
					}
					for _, field := range append(slices.Clone(fields), "font", "textAlign") {
						found := slices.IndexFunc(delivered.Controls["control"].Descriptors, func(d formsedit.PropertyDescriptor) bool { return d.Field == field })
						state, exists := delivered.Controls["control"].Values[field]
						if (found >= 0) != prog.editable || exists != prog.editable {
							t.Fatalf("%s descriptor/value presence: %d/%v, want %v", field, found, exists, prog.editable)
						}
						if !prog.editable {
							continue
						}
						if state.Present || state.Value != nil {
							t.Fatalf("metadata invented an authored default: %s %+v", field, state)
						}
						d := delivered.Controls["control"].Descriptors[found]
						if !d.Nullable || d.Required || d.Editor == "" {
							t.Fatalf("editor contract changed: %+v", d)
						}
						if field == "scrollBars" || field == "showDropButtonWhen" {
							want := []string{"0", "1", "2"}
							if field == "scrollBars" {
								want = append(want, "3")
							}
							if d.Editor != "enum" || !slices.Equal(d.AllowedValues, want) || len(d.Suggestions) != len(want) {
								t.Fatalf("enum options lost: %+v", d)
							}
						} else if slices.Contains(fields, field) && (d.Editor != "boolean" || d.ValueType != forms.ValueTypeBoolean) {
							t.Fatalf("boolean editor lost: %+v", d)
						}
					}
					for _, field := range fields {
						value := any(false)
						if field == "scrollBars" || field == "showDropButtonWhen" {
							value = json.Number("0")
						}
						for _, authored := range []any{value, nil} {
							result := server.userFormEdit(userFormEditParams{URI: uri, Version: 1, Text: string(source), Operations: []formsedit.Operation{{Type: formsedit.SetControlProperty, ControlID: "control", Field: field, Value: authored, ValuePresent: true}}})
							if (result.Error == nil) != prog.editable {
								t.Fatalf("%s=%v editability: %+v", field, authored, result.Error)
							}
							if !prog.editable {
								if len(result.Edits) != 0 {
									t.Fatal("rejected custom edit emitted patches")
								}
								continue
							}
							updated, err := applyLSPTextEdits(string(source), result.Edits)
							if err != nil {
								t.Fatal(err)
							}
							again := server.userFormPreview(userFormPreviewParams{URI: uri, Version: 2, Text: updated, PropertyEditorVersion: 1})
							if again.Error != nil || again.PropertyError != nil || again.PropertyGrid == nil {
								t.Fatalf("edited preview: %+v", again)
							}
							state := again.PropertyGrid.Controls["control"].Values[field]
							got, _ := json.Marshal(state.Value)
							want, _ := json.Marshal(authored)
							if !state.Present || string(got) != string(want) || again.Document.Controls[0].ProgID != prog.value {
								t.Fatalf("authored state or source ProgID changed: %+v", state)
							}
						}
					}
					legacy, err := formsedit.PropertyGrid(forms.SpecInput{Format: format}, source)
					if err != nil {
						t.Fatal(err)
					}
					for _, d := range legacy.Controls["control"].Descriptors {
						if slices.Contains(fields, d.Field) {
							t.Fatal("old client gained unnegotiated typed editors")
						}
					}
				})
			}
		}
	}
}
