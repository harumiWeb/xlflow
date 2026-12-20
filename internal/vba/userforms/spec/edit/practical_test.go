package edit

import (
	"bytes"
	"encoding/json"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

func TestPracticalSourceEditsPreserveStatesAndNeighbors(t *testing.T) {
	for _, format := range []string{"yaml", "json"} {
		source := "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform: {name: Main}\ncontrols:\n  - id: text\n    type: TextBox\n    name: Text1\n    multiLine: null # preserve null\n    enterKeyBehavior: false\n    text: '' # preserve empty\n    scrollBars: 0\n    left: 1e1 # preserve geometry\n  - {id: combo, type: ComboBox, name: Combo1}\n"
		neighbor := "left: 1e1 # preserve geometry"
		if format == "json" {
			source = `{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"text","type":"TextBox","name":"Text1","multiLine":null,"enterKeyBehavior":false,"text":"","scrollBars":0,"left":1e1},{"id":"combo","type":"ComboBox","name":"Combo1"}]}`
			neighbor = `"left":1e1`
		}
		for _, op := range []Operation{
			{Type: SetControlProperty, ControlID: "text", Field: "wordWrap", Value: false, ValuePresent: true},
			{Type: SetControlProperty, ControlID: "combo", Field: "showDropButtonWhen", Value: json.Number("0"), ValuePresent: true},
		} {
			result := applyFormatOK(t, format, source, op)
			if !bytes.Contains(result.Source, []byte(neighbor)) {
				t.Fatal("neighbor syntax changed")
			}
			grid, err := PropertyGrid(spec.SpecInput{Format: format}, result.Source, 1)
			if err != nil {
				t.Fatal(err)
			}
			state := grid.Controls["text"].Values
			if !state["multiLine"].Present || state["multiLine"].Value != nil || state["enterKeyBehavior"].Value != false || state["text"].Value != "" {
				t.Fatalf("source states lost: %+v", state)
			}
			if format == "yaml" && !strings.Contains(string(result.Source), "multiLine: null # preserve null") {
				t.Fatal("null/comment rewritten")
			}
			if repeated := applyFormatOK(t, format, string(result.Source), op); len(repeated.Edits) != 0 {
				t.Fatal("unchanged confirmation was not no-op")
			}
		}
	}
}

func TestPracticalCustomProgIDDoesNotGainBuiltInEditors(t *testing.T) {
	source := `{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"text","name":"Text1","type":"TextBox","progId":"Vendor.Custom.1"}]}`
	grid, err := PropertyGrid(spec.SpecInput{Format: "json"}, []byte(source), 1)
	if err != nil {
		t.Fatal(err)
	}
	for _, field := range []string{"multiLine", "enterKeyBehavior", "wordWrap", "scrollBars"} {
		if _, exists := grid.Controls["text"].Values[field]; exists {
			t.Fatalf("custom editor exposed %s", field)
		}
		if _, err := Apply(spec.SpecInput{Format: "json"}, []byte(source), []Operation{{Type: SetControlProperty, ControlID: "text", Field: field, Value: false, ValuePresent: true}}); err == nil {
			t.Fatalf("custom edit accepted %s", field)
		}
	}
}
