package compiler

import (
	"errors"
	"reflect"
	"slices"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vba/userforms/oforms"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/projection"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

func TestPracticalPropertiesPersistEveryValueAndInteraction(t *testing.T) {
	for combination := range 8 {
		for bars := range 4 {
			for drop := range 3 {
				input := newSpec()
				input.Controls = []spec.FormSpecControl{
					{ID: "text", Name: "Text1", Type: "TextBox", Text: new("one\r\ntwo"), MultiLine: new(combination&1 != 0), EnterKeyBehavior: new(combination&2 != 0), WordWrap: new(combination&4 != 0), ScrollBars: new(bars), Enabled: new(false)},
					{ID: "combo", Name: "Combo1", Type: "ComboBox", ShowDropButtonWhen: new(drop), Value: ""},
				}
				model, err := CompileNew(input, 932)
				if err != nil {
					t.Fatal(err)
				}
				for cycle := range 3 {
					serialized, err := oforms.SerializeForm(model, 932)
					if err != nil {
						t.Fatal(err)
					}
					model, err = readSerializedForm(t, serialized, model.Name, 932)
					if err != nil {
						t.Fatal(err)
					}
					got, err := projection.Project(model)
					if err != nil {
						t.Fatal(err)
					}
					text, combo := got.Controls[0], got.Controls[1]
					if !reflect.DeepEqual(text.MultiLine, input.Controls[0].MultiLine) || !reflect.DeepEqual(text.EnterKeyBehavior, input.Controls[0].EnterKeyBehavior) || !reflect.DeepEqual(text.WordWrap, input.Controls[0].WordWrap) || !reflect.DeepEqual(text.ScrollBars, input.Controls[0].ScrollBars) || !reflect.DeepEqual(combo.ShowDropButtonWhen, input.Controls[1].ShowDropButtonWhen) || *text.Enabled || *text.Text != "one\r\ntwo" || combo.Value != "" {
						t.Fatalf("cycle %d combination %d bars %d drop %d lost explicit values: %+v %+v", cycle, combination, bars, drop, text, combo)
					}
					model, err = CompileNew(got, 932)
					if err != nil {
						t.Fatal(err)
					}
					again, err := projection.Project(model)
					if err != nil {
						t.Fatal(err)
					}
					if !reflect.DeepEqual(got, again) {
						t.Fatal("extraction/rebuild is not idempotent")
					}
				}
			}
		}
	}
}

func TestPracticalTemplateOmissionAndNoOpPreserveBytes(t *testing.T) {
	project := excelProject(t, "00-baseline.bin")
	base := project.Forms[0]
	before, err := projection.Project(base)
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"TextMain", "NestedText"} {
		control := findControl(base.Controls, name)
		if control.Record.Values["VariousPropertyBits"] != 0x2c80481b {
			t.Fatalf("unexpected saved TextBox flags: %s", name)
		}
	}
	combo := findControl(base.Controls, "ComboMain")
	if combo.Record.Values["ShowDropButtonWhen"] != 2 {
		t.Fatal("Excel-authored ComboBox must explicitly store Always")
	}
	button := findControl(base.Controls, "ButtonMain")
	if button.Record.TextProps == nil {
		t.Fatal("saved CommandButton is missing TextProps")
	}
	align, alignStored := button.Record.TextProps.Values["ParagraphAlign"]
	t.Logf("Previously committed Excel16 bytes: TextBox flags=0x2c80481b, ComboBox ShowDropButtonWhen=2, CommandButton ParagraphAlign=%d stored=%t (wire omission=Left); no fresh Excel execution", align, alignStored)
	input := newSpec()
	input.Form.Name = before.Form.Name
	for _, control := range before.Controls {
		input.Controls = append(input.Controls, spec.FormSpecControl{ID: control.ID, Name: control.Name, Type: control.Type, ParentID: control.ParentID})
	}
	result, err := CompileTemplate(base, input, 932)
	if err != nil {
		t.Fatal(err)
	}
	original, err := oforms.SerializeForm(base, 932)
	if err != nil {
		t.Fatal(err)
	}
	stored, err := oforms.SerializeForm(result, 932)
	if err != nil {
		t.Fatal(err)
	}
	assertDesignerBytes(t, original, stored)
	after := snapshotCopy(t, before)
	for i := range after.Controls {
		switch after.Controls[i].Type {
		case "TextBox":
			after.Controls[i].MultiLine, after.Controls[i].EnterKeyBehavior, after.Controls[i].WordWrap, after.Controls[i].ScrollBars = new(true), new(true), new(false), new(0)
		case "ComboBox":
			after.Controls[i].ShowDropButtonWhen = new(0)
		}
	}
	result, err = CompileEdits(base, before, after, 932)
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"TextMain", "NestedText"} {
		old := findControl(base.Controls, name).Record.Values["VariousPropertyBits"]
		actual := findControl(result.Controls, name).Record.Values["VariousPropertyBits"]
		if actual != (old|1<<31|1<<20)&^(1<<23) {
			t.Fatalf("unrelated native bits changed: %#x -> %#x", old, actual)
		}
	}
	projected, err := projection.Project(result)
	if err != nil {
		t.Fatal(err)
	}
	noop, err := CompileEdits(result, projected, projected, 932)
	if err != nil {
		t.Fatal(err)
	}
	stored, err = oforms.SerializeForm(result, 932)
	if err != nil {
		t.Fatal(err)
	}
	repeated, err := oforms.SerializeForm(noop, 932)
	if err != nil {
		t.Fatal(err)
	}
	assertDesignerBytes(t, stored, repeated)
}

func TestPracticalUnsupportedListsAndButtonAlignmentHavePaths(t *testing.T) {
	for _, test := range []struct {
		control spec.FormSpecControl
		path    string
	}{
		{spec.FormSpecControl{Type: "ComboBox", Name: "Combo1", List: []string{"alpha"}}, "controls[0].list"},
		{spec.FormSpecControl{Type: "ListBox", Name: "List1", SelectedIndex: new(0)}, "controls[0].selectedIndex"},
		{spec.FormSpecControl{Type: "CommandButton", Name: "Button1", TextAlign: new(2)}, "controls[0].textAlign"},
	} {
		input := newSpec()
		input.Controls = []spec.FormSpecControl{test.control}
		_, err := CompileNew(input, 932)
		if detail, ok := errors.AsType[*Error](err); !ok || detail.Property != test.path {
			t.Fatalf("%s: %#v", test.path, err)
		}
	}
}

func TestPracticalWireOmissionUnknownEnumsAndStaleEdits(t *testing.T) {
	input := newSpec()
	input.Controls = []spec.FormSpecControl{{ID: "text", Name: "Text1", Type: "TextBox"}, {ID: "combo", Name: "Combo1", Type: "ComboBox"}}
	model, err := CompileNew(input, 932)
	if err != nil {
		t.Fatal(err)
	}
	if _, found := model.Controls[0].Record.Values["ScrollBars"]; found {
		t.Fatal("creation synthesized omitted ScrollBars")
	}
	if _, found := model.Controls[1].Record.Values["ShowDropButtonWhen"]; found {
		t.Fatal("creation changed omitted drop-button default")
	}
	if bits := model.Controls[0].Record.Values["VariousPropertyBits"]; bits != 0x2c80481b {
		t.Fatalf("creation flags changed: %#x", bits)
	}
	before, err := projection.Project(model)
	if err != nil {
		t.Fatal(err)
	}
	for _, reset := range []bool{false, true} {
		old, next := snapshotCopy(t, before), snapshotCopy(t, before)
		if reset {
			next.Controls[0].WordWrap = nil
		} else {
			old.Controls[0].MultiLine = new(true)
			next.Controls[0].MultiLine = new(false)
		}
		_, err := CompileEdits(model, old, next, 932)
		detail, ok := errors.AsType[*Error](err)
		if !ok || reset && detail.Code != Unsupported || !reset && detail.Code != Stale {
			t.Fatalf("reset=%t: %v", reset, err)
		}
	}
	// Unknown enum bytes are not promoted into invalid authored fields. They
	// remain opaque binary state and survive an existing-form no-op unchanged.
	opaque, err := oforms.NewForm(oforms.Definition{Name: "Opaque", Size: oforms.Size{Width: 5000, Height: 4000}, Controls: []oforms.ControlDefinition{
		{Name: "Text1", Class: 23, Visible: true, Size: oforms.Size{Width: 1000, Height: 1000}, Properties: map[string]any{"ScrollBars": int64(255)}},
		{Name: "Combo1", Class: 25, Visible: true, Size: oforms.Size{Width: 1000, Height: 1000}, Properties: map[string]any{"ShowDropButtonWhen": int64(255)}},
	}}, 932)
	if err != nil {
		t.Fatal(err)
	}
	projected, err := projection.Project(opaque)
	if err != nil {
		t.Fatal(err)
	}
	if projected.Controls[0].ScrollBars != nil || projected.Controls[1].ShowDropButtonWhen != nil || !slices.Contains(projected.Controls[0].Unsupported, "scrollBars") || !slices.Contains(projected.Controls[1].Unsupported, "showDropButtonWhen") {
		t.Fatal("unknown enum promoted or lost warning")
	}
	noop, err := CompileEdits(opaque, projected, projected, 932)
	if err != nil {
		t.Fatal(err)
	}
	a, err := oforms.SerializeForm(opaque, 932)
	if err != nil {
		t.Fatal(err)
	}
	b, err := oforms.SerializeForm(noop, 932)
	if err != nil {
		t.Fatal(err)
	}
	assertDesignerBytes(t, a, b)
}

func TestNewCommandButtonHorizontalDefaultMatchesSavedNativeEvidence(t *testing.T) {
	input := newSpec()
	input.Controls = []spec.FormSpecControl{{ID: "button", Name: "Button1", Type: "CommandButton", Caption: new("First\nSecond")}, {ID: "label", Name: "Label1", Type: "Label"}, {ID: "toggle", Name: "Toggle1", Type: "ToggleButton"}}
	model, err := CompileNew(input, 932)
	if err != nil {
		t.Fatal(err)
	}
	excel := excelProject(t, "00-baseline.bin")
	want := findControl(excel.Forms[0].Controls, "ButtonMain").Record.TextProps.Values["ParagraphAlign"]
	if want != 3 || model.Controls[0].Record.TextProps.Values["ParagraphAlign"] != want {
		t.Fatal("new button default differs from saved Excel-authored PFA_CENTER")
	}
	for _, control := range model.Controls[1:] {
		if _, stored := control.Record.TextProps.Values["ParagraphAlign"]; stored {
			t.Fatal("unrelated control creation default changed")
		}
	}
	// Existing intentionally different native horizontal state is retained;
	// no new public alignment field or vertical guarantee is inferred.
	existing, err := oforms.ApplyEdits(model, []oforms.Edit{{Control: "Button1", Property: "TextAlign", Value: int64(3)}}, 932)
	if err != nil {
		t.Fatal(err)
	}
	before, err := oforms.SerializeForm(existing, 932)
	if err != nil {
		t.Fatal(err)
	}
	retained, err := CompileTemplate(existing, input, 932)
	if err != nil {
		t.Fatal(err)
	}
	after, err := oforms.SerializeForm(retained, 932)
	if err != nil {
		t.Fatal(err)
	}
	assertDesignerBytes(t, before, after)
}
