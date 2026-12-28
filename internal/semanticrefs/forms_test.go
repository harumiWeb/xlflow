package semanticrefs

import (
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
)

func TestFormValuePositivesNeverProveAbsence(t *testing.T) {
	dir := t.TempDir()
	cfg := refmetadata.Write(t, dir, true)
	loaded, err := Load(dir, cfg)
	if err != nil {
		t.Fatal(err)
	}
	project := procedureir.NewResolverWithCompleteness([]procedureir.ResolverSymbol{
		{Name: "Dialog", Module: "Dialog", ModuleKind: "form", Kind: "module"},
		{Name: "Shadow", Module: "Dialog", ModuleKind: "form", Kind: "variable"},
		{Name: "ProjectShadow", Module: "Globals", ModuleKind: "standard", Kind: "variable", Visibility: "public"},
	}, true)
	r := FormValueResolver{ValueResolver: Resolver(project, loaded.Symbols), Forms: map[string]userforms.Form{"dialog": {Name: "Dialog", Complete: true, Controls: []userforms.Control{{Name: "ComboBox1", Type: "MSForms.ComboBox"}, {Name: "Shadow", Type: "MSForms.ComboBox"}, {Name: "ProjectShadow", Type: "MSForms.ComboBox"}}}}}
	for name, want := range map[string]procedureir.ResolutionStatus{
		"ComboBox1":                  procedureir.ResolutionMatched,
		"Shadow":                     procedureir.ResolutionMatched,
		"ProjectShadow":              procedureir.ResolutionMatched,
		"fmShowDropButtonAlways":     procedureir.ResolutionIncomplete,
		"fmShowDropButtonWhenAlways": procedureir.ResolutionIncomplete,
		"UnknownControl":             procedureir.ResolutionIncomplete,
	} {
		got := r.ResolveSymbol(procedureir.SymbolReference{Name: name, Module: "Dialog"})
		if got.Status != want {
			t.Errorf("%s = %+v, want %s", name, got, want)
		}
		if strings.Contains(name, "Shadow") && got.Scope == procedureir.ScopeModule {
			t.Fatalf("form control displaced source declaration: %+v", got)
		}
	}
	if got := r.ResolveAssignmentTarget(procedureir.SymbolReference{Name: "ComboBox1", Module: "Dialog"}); got.Status == procedureir.ResolutionMatched {
		t.Fatalf("new read positive leaked to assignment lookup: %+v", got)
	}
	// Even a synthetic complete external namespace is insufficient to bypass
	// the independently unproven implicit form namespace.
	if !loaded.Complete {
		t.Fatal("fixture must establish independent external completeness")
	}
}
