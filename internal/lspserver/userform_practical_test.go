package lspserver

import (
	"encoding/json"
	"path/filepath"
	"slices"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	formsedit "github.com/harumiWeb/xlflow/internal/vba/userforms/spec/edit"
)

func TestPracticalLSPMetadataAndSourceTransactions(t *testing.T) {
	server := &Server{opts: Options{RootDir: t.TempDir(), Config: config.Default()}}
	source := `{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"text","type":"TextBox","name":"Text1","multiLine":null,"wordWrap":false,"scrollBars":0,"text":""},{"id":"combo","type":"ComboBox","name":"Combo1"},{"id":"button","type":"CommandButton","name":"Button1"}]}`
	uri := pathToFileURI(filepath.Join(server.opts.RootDir, "src/forms/specs/Main.json"))
	preview := server.userFormPreview(userFormPreviewParams{URI: uri, Version: 1, Text: source, PropertyEditorVersion: 1})
	if preview.Error != nil || preview.PropertyError != nil || preview.PropertyGrid == nil {
		t.Fatalf("preview: %+v", preview)
	}
	text := preview.PropertyGrid.Controls["text"]
	if !text.Values["multiLine"].Present || text.Values["multiLine"].Value != nil || text.Values["enterKeyBehavior"].Present || text.Values["wordWrap"].Value != false || text.Values["text"].Value != "" {
		t.Fatalf("source states changed: %+v", text.Values)
	}
	for _, field := range []string{"multiLine", "enterKeyBehavior", "wordWrap", "scrollBars"} {
		if !slices.ContainsFunc(text.Descriptors, func(d formsedit.PropertyDescriptor) bool { return d.Field == field }) {
			t.Fatalf("missing descriptor %s", field)
		}
	}
	combo := preview.PropertyGrid.Controls["combo"]
	if !slices.ContainsFunc(combo.Descriptors, func(d formsedit.PropertyDescriptor) bool {
		return d.Field == "showDropButtonWhen" && slices.Equal(d.AllowedValues, []string{"0", "1", "2"}) && len(d.Suggestions) == 3
	}) {
		t.Fatal("ComboBox enum metadata missing")
	}
	for _, control := range []string{"combo", "button"} {
		if slices.ContainsFunc(preview.PropertyGrid.Controls[control].Descriptors, func(d formsedit.PropertyDescriptor) bool { return d.Field == "multiLine" || d.Field == "scrollBars" }) {
			t.Fatal("wrong control applicability")
		}
	}
	for _, test := range []struct {
		id, field string
		value     any
		valid     bool
	}{
		{"text", "multiLine", false, true}, {"text", "enterKeyBehavior", true, true}, {"text", "scrollBars", json.Number("3"), true}, {"text", "wordWrap", nil, true}, {"combo", "showDropButtonWhen", json.Number("0"), true},
		{"text", "scrollBars", json.Number("4"), false}, {"text", "wordWrap", "false", false}, {"combo", "showDropButtonWhen", json.Number("3"), false}, {"button", "multiLine", true, false},
	} {
		result := server.userFormEdit(userFormEditParams{URI: uri, Version: 1, Text: source, Operations: []formsedit.Operation{{Type: formsedit.SetControlProperty, ControlID: test.id, Field: test.field, Value: test.value, ValuePresent: true}}})
		if (result.Error == nil) != test.valid {
			t.Fatalf("%s.%s=%v: %+v", test.id, test.field, test.value, result.Error)
		}
		if test.valid {
			updated, err := applyLSPTextEdits(source, result.Edits)
			if err != nil {
				t.Fatal(err)
			}
			again := server.userFormPreview(userFormPreviewParams{URI: uri, Version: 2, Text: updated, PropertyEditorVersion: 1})
			if again.Error != nil || again.PropertyGrid == nil {
				t.Fatalf("updated preview: %+v", again)
			}
			state := again.PropertyGrid.Controls[test.id].Values[test.field]
			want, _ := json.Marshal(test.value)
			got, _ := json.Marshal(state.Value)
			if !state.Present || string(want) != string(got) {
				t.Fatalf("authored value lost: %+v", state)
			}
		} else if len(result.Edits) != 0 {
			t.Fatal("invalid edit was not atomic")
		}
	}
}
