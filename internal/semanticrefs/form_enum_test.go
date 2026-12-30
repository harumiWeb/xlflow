package semanticrefs

import (
	"os"
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/typedb"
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

func TestFormEnumReferenceWinner(t *testing.T) {
	const candidate = "fmShowDropButtonWhenAlways"
	dir := t.TempDir()
	first := typedb.Reference{Name: "First", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	var forms typedb.Reference
	for _, ref := range typedb.PortableReferences() {
		if ref.Name == "MSForms" {
			forms = ref
		}
	}
	if err := os.WriteFile(filepath.Join(dir, "first.generated.json"), []byte(`{"global_values":{"fmShowDropButtonWhenAlways":"String"}}`), 0600); err != nil {
		t.Fatal(err)
	}
	if err := typedb.WriteManifest(dir, typedb.Manifest{Libraries: []typedb.ManifestLibrary{{
		Name: first.Name, LibID: first.LibID, Major: first.Major, Output: "first.generated.json",
	}}}); err != nil {
		t.Fatal(err)
	}
	doc, err := procedureir.BuildSource(procedureir.BuildOptions{ModuleKind: "form", ModuleName: "Dialog", Path: "Dialog.bas"}, []byte("Option Explicit\nPrivate Sub UserForm_Initialize()\n Me.ComboBox1.ShowDropButtonWhen = fmShowDropButtonAlways\nEnd Sub\n"))
	if err != nil {
		t.Fatal(err)
	}
	project := procedureir.BuildProjectResolver([]procedureir.DocumentIR{doc}, nil, true)
	controls := map[string]userforms.Form{"dialog": {Name: "Dialog", Complete: true, Controls: []userforms.Control{{Name: "ComboBox1", Type: "MSForms.ComboBox"}}}}
	for _, tc := range []struct {
		name string
		refs []typedb.Reference
		want int
	}{
		{"global first", []typedb.Reference{first, forms}, 0},
		{"constant first", []typedb.Reference{forms, first}, 1},
		{"constant only", []typedb.Reference{forms}, 1},
		{"global only", []typedb.Reference{first}, 0},
	} {
		t.Run(tc.name, func(t *testing.T) {
			loaded, err := typedb.LoadForProject(dir, typedb.ReferenceInventory{References: tc.refs, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			winner := loaded.Symbols.Resolve(candidate, typedb.SymbolValue)
			if winner.State != typedb.Resolved || winner.Library != tc.refs[0].Name || (winner.Constant != nil) != (tc.want == 1) || (winner.Global != nil) != (tc.want == 0) {
				t.Fatalf("unexpected fixture winner: %+v", winner)
			}
			resolver := NewFormValueResolver(project, loaded.Symbols, loaded.DB, controls)
			if got := resolver.EnumSuggestions(t.Context(), doc); len(got) != tc.want || tc.want == 1 && got[0].Replacement != candidate {
				t.Fatalf("winner %s: got %+v, want %d suggestions", winner.Library, got, tc.want)
			}
		})
	}
}
