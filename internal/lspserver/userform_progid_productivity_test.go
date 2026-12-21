package lspserver

import (
	"encoding/json"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
	formsedit "github.com/harumiWeb/xlflow/internal/vba/userforms/spec/edit"
	"gopkg.in/yaml.v3"
)

func TestFormseditProgIDProductivityRPC(t *testing.T) {
	rpc := newUserFormParentRPC(t)
	for _, role := range []string{"control", "parent"} {
		kind := "TextBox"
		if role == "parent" {
			kind = "Frame"
		}
		for _, variant := range []struct {
			name, progID   string
			present, valid bool
		}{
			{"omitted", "", false, true}, {"empty", "", true, true},
			{"space", " ", true, true}, {"whitespace", " \t\r\n ", true, true},
			{"matching", "Forms." + kind + ".1", true, true},
			{"padded-casefold", " forms." + kind + ".1 \t", true, true},
			{"casefold", strings.ToLower("Forms." + kind + ".1"), true, true},
			{"custom", "Vendor.Custom.1", true, false},
			{"wrong-kind", "Forms.CommandButton.1", true, false},
			{"unknown", "Vendor.Control.1", true, false},
		} {
			for _, format := range []string{"json", "yaml"} {
				t.Run(role+"/"+variant.name+"/"+format, func(t *testing.T) {
					frame := map[string]any{"id": "frame", "name": "Frame1", "type": "Frame", "left": 10, "top": 10, "width": 200, "height": 150}
					text := map[string]any{"id": "a", "name": "Text1", "type": "TextBox", "parentId": "frame", "left": 10, "top": 10, "width": 30, "height": 18, "text": "", "visible": false, "tabIndex": 0, "multiLine": nil, "observed": map[string]any{"textAlign": 2, "properties": map[string]any{"Vendor": "keep"}}}
					owner := text
					if role == "parent" {
						owner = frame
					}
					if variant.present {
						owner["progId"] = variant.progID
					}
					if variant.name == "unknown" {
						owner["type"] = "VendorControl"
						delete(owner, "observed")
					}
					input := map[string]any{"schemaVersion": 1, "kind": "xlflow.userform", "basis": "designer", "form": map[string]any{"name": "Main", "width": 400, "height": 300}, "controls": []any{frame, text, map[string]any{"id": "b", "name": "Text2", "type": "TextBox", "parentId": "frame", "left": 80, "top": 20, "width": 30, "height": 18}}}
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
					specInput := spec.SpecInput{Format: format}
					for _, op := range []formsedit.Operation{
						{Type: formsedit.MoveControls, Moves: []formsedit.ControlMove{{ControlID: "a", Left: 18, Top: 10}, {ControlID: "b", Left: 88, Top: 20}}},
						{Type: formsedit.AlignControls, ControlIDs: []string{"a", "b"}, AnchorID: "a", Alignment: "left"},
						{Type: formsedit.PasteControls, Snapshot: &formsedit.ClipboardSnapshot{Format: format, Text: string(source), ControlIDs: []string{"frame"}}, Allocations: []formsedit.ControlAllocation{{SourceID: "frame", ID: "newFrame", Name: "NewFrame"}, {SourceID: "a", ID: "newA", Name: "NewA"}, {SourceID: "b", ID: "newB", Name: "NewB"}}, Offset: &formsedit.GeometryOffset{Left: 8, Top: 8}},
					} {
						t.Run(string(op.Type), func(t *testing.T) {
							semantic, err := formsedit.Apply(specInput, source, []formsedit.Operation{op})
							if (err == nil) != variant.valid {
								t.Errorf("semantic edit: %v", err)
							}
							raw, _ := json.Marshal(op)
							if op.Type == formsedit.PasteControls {
								// The wire API requires the explicit root parent, even when empty.
								var payload map[string]json.RawMessage
								_ = json.Unmarshal(raw, &payload)
								payload["parentId"] = json.RawMessage(`""`)
								raw, _ = json.Marshal(payload)
							}
							result := rpc.call(t, format, string(source), raw)
							if (result.Error == nil) != variant.valid || (!variant.valid && len(result.Edits) != 0) {
								t.Fatalf("RPC error=%+v, edits=%+v", result.Error, result.Edits)
							}
							if !variant.valid {
								return
							}
							updated, err := applyLSPTextEdits(string(source), result.Edits)
							if err != nil || updated != string(semantic.Source) {
								t.Fatalf("semantic/RPC patch mismatch: %v", err)
							}
							ownerID, textID := owner["id"].(string), "a"
							if op.Type == formsedit.PasteControls {
								textID = "newA"
								ownerID = "newA"
								if role == "parent" {
									ownerID = "newFrame"
								}
							}
							assertProductivitySnapshotState(t, specInput, []byte(updated), ownerID, textID, variant.progID)
						})
					}
					// Copy uses its own RPC method; copying the parent also exercises descendant classification.
					t.Run("copy", func(t *testing.T) {
						snapshot, _, err := formsedit.CopyControls(specInput, source, []string{"frame"})
						if (err == nil) != variant.valid {
							t.Errorf("semantic copy: %v", err)
						}
						uri := pathToFileURI(filepath.Join(rpc.root, "src/forms/specs/Main."+format))
						var copied userFormCopyResult
						if err := rpc.client.Call(rpc.ctx, userFormCopyMethod, userFormCopyParams{URI: uri, Version: 23, Text: string(source), ControlIDs: []string{"frame"}}, &copied); err != nil {
							t.Fatal(err)
						}
						if (copied.Error == nil) != variant.valid || (!variant.valid && copied.Snapshot != nil) {
							t.Fatalf("copy RPC result: %+v", copied)
						}
						if variant.valid {
							if copied.Snapshot == nil || copied.Snapshot.Text != snapshot.Text {
								t.Fatal("copy source/RPC snapshot mismatch")
							}
							assertProductivitySnapshotState(t, specInput, []byte(snapshot.Text), owner["id"].(string), "a", variant.progID)
						}
					})
				})
			}
		}
	}
}

func assertProductivitySnapshotState(t *testing.T, input spec.SpecInput, source []byte, ownerID, textID, progID string) {
	t.Helper()
	document, err := spec.ParseFormSpec(input, source)
	if err != nil {
		t.Fatal(err)
	}
	if controlByID(t, document, ownerID).ProgID != progID {
		t.Fatal("source ProgID rewritten")
	}
	text := controlByID(t, document, textID)
	if text.Text == nil || *text.Text != "" || text.Visible == nil || *text.Visible || text.TabIndex == nil || *text.TabIndex != 0 || text.Observed == nil || text.Observed.TextAlign == nil || *text.Observed.TextAlign != 2 || text.TextAlign != nil || text.Observed.Properties["Vendor"] != "keep" {
		t.Fatal("empty/false/zero/unknown snapshot metadata changed or promoted")
	}
	grid, err := formsedit.PropertyGrid(input, source, 1)
	if err != nil || !grid.Controls[textID].Values["multiLine"].Present || grid.Controls[textID].Values["multiLine"].Value != nil {
		t.Fatalf("explicit null lost: %v", err)
	}
}
