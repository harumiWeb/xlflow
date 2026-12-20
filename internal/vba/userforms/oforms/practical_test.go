package oforms

import (
	"errors"
	"reflect"
	"testing"
)

func TestTextBoxBitEditsPreserveUnrelatedAndWireOmissionFlags(t *testing.T) {
	for _, initial := range []int64{-1, 0x6c89481b} {
		properties := map[string]any{}
		if initial >= 0 {
			properties["VariousPropertyBits"] = initial
		}
		form, err := NewForm(Definition{Name: "Native", Size: Size{Width: 5000, Height: 4000}, Controls: []ControlDefinition{{Name: "Text1", Class: 23, Visible: true, Size: Size{Width: 1000, Height: 1000}, Properties: properties}}}, 932)
		if err != nil {
			t.Fatal(err)
		}
		before, err := SerializeForm(form, 932)
		if err != nil {
			t.Fatal(err)
		}
		flags := initial
		if flags < 0 {
			flags, _ = DefaultVariousPropertyBits(23)
		}
		for _, edit := range []struct {
			name string
			bit  int64
		}{{"MultiLine", 1 << 31}, {"EnterKeyBehavior", 1 << 20}, {"WordWrap", 1 << 23}} {
			for _, value := range []bool{true, false} {
				result, err := ApplyEdits(form, []Edit{{Control: "Text1", Property: edit.name, Value: value}}, 932)
				if err != nil {
					t.Fatal(err)
				}
				want := flags &^ edit.bit
				if value {
					want = flags | edit.bit
				}
				if got := result.Controls[0].Record.Values["VariousPropertyBits"]; got != want {
					t.Fatalf("%s=%t: %#x, want %#x", edit.name, value, got, want)
				}
			}
		}
		after, err := SerializeForm(form, 932)
		if err != nil {
			t.Fatal(err)
		}
		if !reflect.DeepEqual(before, after) {
			t.Fatal("edits mutated base")
		}
	}
}

func TestPracticalNativeEditsRejectWrongTypesRangesAndClasses(t *testing.T) {
	form, err := NewForm(Definition{Name: "Native", Size: Size{Width: 5000, Height: 4000}, Controls: []ControlDefinition{{Name: "Text1", Class: 23, Visible: true, Size: Size{Width: 1000, Height: 1000}}, {Name: "Combo1", Class: 25, Visible: true, Size: Size{Width: 1000, Height: 1000}}, {Name: "Button1", Class: 17, Visible: true, Size: Size{Width: 1000, Height: 1000}}}}, 932)
	if err != nil {
		t.Fatal(err)
	}
	for _, test := range []struct {
		edit Edit
		want error
	}{
		{Edit{Control: "Text1", Property: "MultiLine", Value: 0}, ErrInvalidEdit},
		{Edit{Control: "Text1", Property: "ScrollBars", Value: 4}, ErrInvalidEdit},
		{Edit{Control: "Text1", Property: "ScrollBars", Value: -1}, ErrInvalidEdit},
		{Edit{Control: "Combo1", Property: "ShowDropButtonWhen", Value: 3}, ErrInvalidEdit},
		{Edit{Control: "Text1", Property: "ShowDropButtonWhen", Value: 2}, ErrUnsupportedEdit},
		{Edit{Control: "Combo1", Property: "WordWrap", Value: false}, ErrUnsupportedEdit},
		{Edit{Control: "Button1", Property: "EnterKeyBehavior", Value: true}, ErrUnsupportedEdit},
	} {
		result, err := ApplyEdits(form, []Edit{test.edit}, 932)
		if result != nil || !errors.Is(err, test.want) {
			t.Fatalf("%+v: %v", test.edit, err)
		}
	}
}
