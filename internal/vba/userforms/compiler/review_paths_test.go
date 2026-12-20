package compiler

import (
	"errors"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vba/userforms/oforms"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/projection"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

func TestReviewAllCompilerValidationPaths(t *testing.T) {
	input := newSpec()
	input.Controls = []spec.FormSpecControl{{ID: "text", Name: "Text1", Type: "TextBox", ScrollBars: new(0)}}
	base, err := CompileNew(input, 932)
	if err != nil {
		t.Fatal(err)
	}
	before, err := projection.Project(base)
	if err != nil {
		t.Fatal(err)
	}
	invalid := snapshotCopy(t, before)
	invalid.Controls[0].ScrollBars = new(4)
	for _, test := range []struct {
		name string
		run  func(spec.FormSpec) (*oforms.Form, error)
	}{
		{"new", func(s spec.FormSpec) (*oforms.Form, error) { return CompileNew(s, 932) }},
		{"template", func(s spec.FormSpec) (*oforms.Form, error) { return CompileTemplate(base, s, 932) }},
		{"topology-before", func(s spec.FormSpec) (*oforms.Form, error) { return CompileEdits(base, s, before, 932) }},
		{"topology-after", func(s spec.FormSpec) (*oforms.Form, error) { return CompileEdits(base, before, s, 932) }},
		{"property-before", func(s spec.FormSpec) (*oforms.Form, error) { return compilePropertyEdits(base, s, before, 932) }},
		{"property-after", func(s spec.FormSpec) (*oforms.Form, error) { return compilePropertyEdits(base, before, s, 932) }},
	} {
		t.Run(test.name, func(t *testing.T) {
			result, err := test.run(invalid)
			detail, ok := errors.AsType[*Error](err)
			if result != nil || !ok || detail.Property != "controls[0].scrollBars" {
				t.Fatalf("exact field lost: %#v %v", detail, err)
			}
			if result, err := test.run(before); err != nil || result == nil {
				t.Fatalf("valid zero rejected: %v", err)
			}
		})
	}
}

func TestReviewObservedValuesDoNotChangeNativeAuthoring(t *testing.T) {
	desired, err := spec.ParseFormSpec(spec.SpecInput{Format: "json"}, []byte(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"GeneratedForm"},"controls":[{"id":"text","type":"TextBox","name":"Text1","observed":{"multiLine":true,"enterKeyBehavior":null,"wordWrap":false,"scrollBars":3,"textAlign":3}},{"id":"combo","type":"ComboBox","name":"Combo1","observed":{"showDropButtonWhen":2}}]}`))
	if err != nil {
		t.Fatal(err)
	}
	plain := snapshotCopy(t, desired)
	for i := range plain.Controls {
		plain.Controls[i].Observed = nil
	}
	base, err := CompileNew(plain, 932)
	if err != nil {
		t.Fatal(err)
	}
	want, err := oforms.SerializeForm(base, 932)
	if err != nil {
		t.Fatal(err)
	}
	for _, test := range []struct {
		name string
		run  func() (*oforms.Form, error)
	}{
		{"new", func() (*oforms.Form, error) { return CompileNew(desired, 932) }},
		{"template", func() (*oforms.Form, error) { return CompileTemplate(base, desired, 932) }},
		{"edit", func() (*oforms.Form, error) {
			before, err := projection.Project(base)
			if err != nil {
				return nil, err
			}
			after := snapshotCopy(t, before)
			for i := range after.Controls {
				after.Controls[i].Observed = desired.Controls[i].Observed
			}
			return CompileEdits(base, before, after, 932)
		}},
	} {
		t.Run(test.name, func(t *testing.T) {
			result, err := test.run()
			if err != nil {
				t.Fatal(err)
			}
			got, err := oforms.SerializeForm(result, 932)
			if err != nil {
				t.Fatal(err)
			}
			assertDesignerBytes(t, want, got)
		})
	}
}
