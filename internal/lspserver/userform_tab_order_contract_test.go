package lspserver

import (
	"encoding/json"
	"slices"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
	formsedit "github.com/harumiWeb/xlflow/internal/vba/userforms/spec/edit"
	"gopkg.in/yaml.v3"
)

func TestUserFormTabOrderMetadataCustomContractRPC(t *testing.T) {
	rpc := newUserFormParentRPC(t)
	for _, format := range []string{"json", "yaml"} {
		t.Run(format, func(t *testing.T) {
			input := map[string]any{"schemaVersion": 1, "kind": "xlflow.userform", "basis": "designer", "form": map[string]any{"name": "Main"}, "controls": []any{
				map[string]any{"id": "custom", "name": "Custom", "type": "VendorWidget", "progId": "Vendor.Widget.1", "tabIndex": nil, "visible": false},
				map[string]any{"id": "ordinary", "name": "Ordinary", "type": "Label", "tabIndex": 8},
				map[string]any{"id": "frame", "name": "Frame1", "type": "Frame", "tabIndex": 9},
				map[string]any{"id": "child", "name": "Child", "type": "VendorWidget", "progId": "Vendor.Widget.1", "parentId": "frame", "tabIndex": 4},
			}}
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
			grid, err := formsedit.PropertyGrid(specInput, source, 1)
			if err != nil {
				t.Fatal(err)
			}
			for _, id := range []string{"custom", "child"} {
				if !slices.ContainsFunc(grid.Controls[id].Descriptors, func(d formsedit.PropertyDescriptor) bool { return d.Field == "tabIndex" }) {
					t.Fatalf("custom %s is missing eligible metadata", id)
				}
				if _, exists := grid.Controls[id].Values["multiLine"]; exists {
					t.Fatal("tab-order eligibility granted typed built-in editors")
				}
			}
			for _, test := range []struct {
				name, parent string
				ids          []string
				valid        bool
			}{
				{"root-full", "", []string{"custom", "ordinary", "frame"}, true},
				{"root-missing-custom", "", []string{"ordinary", "frame"}, false},
				{"root-wrong-level", "", []string{"custom", "ordinary", "child"}, false},
				{"frame-full", "frame", []string{"child"}, true},
				{"frame-missing-custom", "frame", []string{}, false},
			} {
				t.Run(test.name, func(t *testing.T) {
					op := formsedit.Operation{Type: formsedit.SetTabOrder, ParentID: test.parent, ControlIDs: test.ids}
					semantic, err := formsedit.Apply(specInput, source, []formsedit.Operation{op})
					if (err == nil) != test.valid {
						t.Fatalf("semantic tab order: %v", err)
					}
					raw, _ := json.Marshal(map[string]any{"type": "setTabOrder", "parentId": test.parent, "controlIds": test.ids})
					result := rpc.call(t, format, string(source), raw)
					if (result.Error == nil) != test.valid {
						t.Fatalf("tab-order RPC: %+v", result.Error)
					}
					if !test.valid {
						if len(result.Edits) != 0 || len(result.Error.Diagnostics) == 0 || result.Error.Diagnostics[0].Code != "UFE003" {
							t.Fatalf("incomplete/wrong-level list contract changed: %+v", result)
						}
						return
					}
					updated, err := applyLSPTextEdits(string(source), result.Edits)
					if err != nil || updated != string(semantic.Source) {
						t.Fatalf("tab-order source/RPC mismatch: %v", err)
					}
					for id, want := range map[string]int{"custom": 0, "ordinary": 1, "frame": 2, "child": 4} {
						if test.parent == "frame" {
							if id == "custom" {
								if controlByID(t, semantic.Document, id).TabIndex != nil {
									t.Fatal("unrelated root null became an authored index")
								}
								continue
							}
							want = map[string]int{"ordinary": 8, "frame": 9, "child": 0}[id]
						}
						control := controlByID(t, semantic.Document, id)
						if control.TabIndex == nil || *control.TabIndex != want {
							t.Fatalf("%s tabIndex=%v, want %d", id, control.TabIndex, want)
						}
					}
				})
			}
		})
	}
}
