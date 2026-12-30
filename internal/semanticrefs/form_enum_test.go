package semanticrefs

import (
	"testing"

	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestFormEnumSpelling(t *testing.T) {
	for _, tc := range []struct {
		name       string
		candidates []string
		want       string
	}{
		{"fmShowDropButtonAlways", []string{"fmShowDropButtonWhenAlways"}, "fmShowDropButtonWhenAlways"},
		{"fmShowDropButtonWhenAlway", []string{"fmShowDropButtonWhenAlways"}, "fmShowDropButtonWhenAlways"},
		{"fmShowDropButtonWhenAlway", []string{"fmShowDropButtonWhenAlways", "fmShowDropButtonWhenAlwayX"}, ""},
		{"fmShowDropButtonAlways", []string{"fmShowDropButtonWhenAlways", "fmShowDropButtonAlways"}, ""},
		{"fmShowDropButtonAlways", []string{"fmShowDropButtonWhenFocus"}, ""},
		{"fmShowAlways", []string{"fmShowDropButtonWhenAlways"}, ""},
	} {
		if got := uniqueSpelling(tc.name, tc.candidates); got != tc.want {
			t.Errorf("%q against %v = %q", tc.name, tc.candidates, got)
		}
	}
}

func TestFormEnumApplicableMetadata(t *testing.T) {
	doc, err := procedureir.BuildSource(procedureir.BuildOptions{ModuleKind: "form", ModuleName: "Dialog", Path: "Dialog.bas"}, []byte("Option Explicit\nPrivate Sub UserForm_Initialize()\n Me.ComboBox1.ShowDropButtonWhen = fmShowDropButtonAlways\nEnd Sub\n"))
	if err != nil {
		t.Fatal(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	resolver := FormValueResolver{ValueResolver: Resolver(procedureir.BuildProjectResolver([]procedureir.DocumentIR{doc}, nil, true), nil), DB: db, Forms: map[string]userforms.Form{"dialog": {Name: "Dialog", Complete: true, Controls: []userforms.Control{{Name: "ComboBox1", Type: "MSForms.ComboBox"}}}}}
	check := func(n int) {
		t.Helper()
		if got := resolver.EnumSuggestions(t.Context(), doc); len(got) != n {
			t.Fatalf("got %+v want %d, IR=%+v", got, n, doc.Procedures)
		}
	}
	check(1)
	if err := db.MergeJSON([]byte(`{"constants":[{"name":"fmShowDropButtonOtherAlways","library":"MSForms","enum_group":"DifferentEnum"}]}`)); err != nil {
		t.Fatal(err)
	}
	check(1)
	if err := db.MergeJSON([]byte(`{"constants":[{"name":"fmShowDropButtonMoreAlways","library":"MSForms","enum_group":"fmShowDropButtonWhen"}]}`)); err != nil {
		t.Fatal(err)
	}
	check(0)
}
