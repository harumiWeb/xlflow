package lspserver

import (
	"encoding/json"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vba/userforms/compiler"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
	formsedit "github.com/harumiWeb/xlflow/internal/vba/userforms/spec/edit"
	"gopkg.in/yaml.v3"
)

func TestDesignerProgIDSourceAndRawRPC(t *testing.T) {
	rpc := newUserFormParentRPC(t)
	for _, role := range []string{"add", "subject", "destination", "current-parent"} {
		kind := "TextBox"
		if role == "destination" || role == "current-parent" {
			kind = "Frame"
		}
		matching := "Forms." + kind + ".1"
		for _, variant := range []struct {
			name, progID string
			present      bool
			validSource  bool
			validRPC     bool
		}{
			{"omitted", "", false, true, true}, {"empty", "", true, true, true},
			{"space", " ", true, true, true}, {"whitespace", " \t\r\n ", true, true, true},
			{"matching", matching, true, true, true},
			{"padded-casefold", " \t" + strings.ToLower(matching) + " \r\n", true, true, true},
			{"casefold", strings.ToLower(matching), true, true, true},
			{"custom", "Vendor.Custom.1", true, true, false},
			{"wrong-kind", "Forms.CommandButton.1", true, false, false},
		} {
			for _, format := range []string{"json", "yaml"} {
				t.Run(role+"/"+variant.name+"/"+format, func(t *testing.T) {
					frames := []map[string]any{{"id": "from", "name": "From", "type": "Frame"}, {"id": "to", "name": "To", "type": "Frame"}}
					control := map[string]any{"id": "text", "name": "Text1", "type": "TextBox", "parentId": "from", "text": "", "observed": map[string]any{"textAlign": 2}}
					owner := control
					switch role {
					case "add":
						owner = map[string]any{"id": "added", "name": "Added", "type": "TextBox", "parentId": "to"}
					case "destination":
						owner = frames[1]
					case "current-parent":
						owner = frames[0]
					}
					if variant.present {
						owner["progId"] = variant.progID
					}
					input := map[string]any{"schemaVersion": 1, "kind": "xlflow.userform", "basis": "designer", "form": map[string]any{"name": "Main"}, "controls": []any{frames[0], frames[1], control}}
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
					op := formsedit.Operation{Type: formsedit.SetParent, ControlID: "text", ParentID: "to", Left: new(float64(12)), Top: new(float64(18))}
					payload := map[string]any{"type": "setParent", "controlId": "text", "parentId": "to", "left": 12, "top": 18}
					if role == "add" {
						encoded, _ := json.Marshal(owner)
						var added spec.FormSpecControl
						if err := json.Unmarshal(encoded, &added); err != nil {
							t.Fatal(err)
						}
						op = formsedit.Operation{Type: formsedit.AddControl, Control: &added}
						payload = map[string]any{"type": "addControl", "control": owner}
					}
					semantic, err := formsedit.Apply(spec.SpecInput{Format: format}, source, []formsedit.Operation{op})
					if (err == nil) != variant.validSource {
						t.Fatalf("source semantic edit: %v", err)
					}
					encoded, err := json.Marshal(payload)
					if err != nil {
						t.Fatal(err)
					}
					result := rpc.call(t, format, string(source), encoded)
					if (result.Error == nil) != variant.validRPC {
						t.Fatalf("RPC expected valid=%v: %+v", variant.validRPC, result)
					}
					if !variant.validRPC {
						if len(result.Edits) != 0 || result.Error == nil {
							t.Fatalf("invalid RPC emitted edits: %+v", result)
						}
						if variant.name == "custom" && result.Error.Code != compiler.Unsupported {
							t.Fatalf("custom boundary changed: %+v", result.Error)
						}
						if variant.name == "wrong-kind" && !strings.Contains(result.Error.Message, "ProgID") && !strings.Contains(result.Error.Message, "progId") && result.Error.Code != compiler.Unsupported {
							t.Fatalf("wrong-kind diagnostic lost: %+v", result.Error)
						}
						return
					}
					updated, err := applyLSPTextEdits(string(source), result.Edits)
					if err != nil || updated != string(semantic.Source) {
						t.Fatalf("source/RPC patches differ: %v", err)
					}
					document, err := spec.ParseFormSpec(spec.SpecInput{Format: format}, []byte(updated))
					if err != nil {
						t.Fatal(err)
					}
					moved := controlByID(t, document, "text")
					if role == "add" {
						moved = controlByID(t, document, "added")
					}
					if moved.ParentID != "to" {
						t.Fatalf("parent not applied: %+v", moved)
					}
					id := owner["id"].(string)
					if got := controlByID(t, document, id).ProgID; got != variant.progID {
						t.Fatalf("source ProgID rewritten: %q", got)
					}
					text := controlByID(t, document, "text")
					if text.Text == nil || *text.Text != "" || text.Observed == nil || text.Observed.TextAlign == nil || *text.Observed.TextAlign != 2 || text.TextAlign != nil {
						t.Fatal("empty text or snapshot-only alignment changed")
					}
				})
			}
		}
	}
}
