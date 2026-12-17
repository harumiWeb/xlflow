package semanticrefs

import (
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

func TestGuardedValueCoverageDoesNotRequireTypeCompleteness(t *testing.T) {
	dir := t.TempDir()
	cfg := refmetadata.WriteGuarded(t, dir)
	loaded, err := Load(dir, cfg)
	if err != nil {
		t.Fatal(err)
	}
	if loaded.Complete || len(loaded.Warnings) == 0 {
		t.Fatal("partial type/guard coverage must remain visible")
	}
	project := procedureir.NewResolverWithCompleteness([]procedureir.ResolverSymbol{{Name: "Main", Module: "Main", ModuleKind: "standard", Kind: "module"}}, true)
	resolver := Resolver(project, loaded.Symbols)
	for name, want := range map[string]procedureir.ResolutionStatus{
		"KnownExternal":     procedureir.ResolutionExternal,
		"GuardOnly":         procedureir.ResolutionIncomplete,
		"UndefinedConstXYZ": procedureir.ResolutionUndeclared,
	} {
		if got := resolver.ResolveSymbol(procedureir.SymbolReference{Name: name, Module: "Main"}).Status; got != want {
			t.Errorf("%s: %s want %s", name, got, want)
		}
	}
}

func TestEmptyCompleteInventoryStillWarnsAndCannotProveAbsence(t *testing.T) {
	result, err := Load(t.TempDir(), config.SemanticConfig{ReferencesComplete: true})
	if err != nil {
		t.Fatal(err)
	}
	if result.Complete || result.Symbols.Resolve("Unknown", typedb.SymbolValue).State != typedb.Incomplete || len(result.Warnings) == 0 {
		t.Fatalf("empty reference inventory: %+v", result)
	}
}

func TestIssue1022PortableValuesResolveWithoutProvingTyposAbsent(t *testing.T) {
	cfg := config.SemanticConfig{ReferencesComplete: true}
	for _, ref := range typedb.PortableReferences() {
		cfg.References = append(cfg.References, config.SemanticReference{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, LCID: ref.LCID})
	}
	loaded, err := Load(t.TempDir(), cfg)
	if err != nil {
		t.Fatal(err)
	}
	project := procedureir.NewResolverWithCompleteness([]procedureir.ResolverSymbol{{Name: "Main", Module: "Main", ModuleKind: "standard", Kind: "module"}}, true)
	resolver := Resolver(project, loaded.Symbols)
	for _, name := range []string{"vbCrLf", "xlUp", "fmShowDropButtonWhenAlways", "Abs", "MsgBox", "Debug", "Err", "Application"} {
		if got := resolver.ResolveSymbol(procedureir.SymbolReference{Name: name, Module: "Main"}).Status; got != procedureir.ResolutionExternal {
			t.Errorf("portable value %s: %s", name, got)
		}
	}
	for _, name := range []string{"fmShowDropButtonAlways", "UndefinedConstXYZ", "AlsoUndefined"} {
		if got := resolver.ResolveSymbol(procedureir.SymbolReference{Name: name, Module: "Main"}).Status; got != procedureir.ResolutionIncomplete {
			t.Errorf("unproved portable miss %s: %s", name, got)
		}
	}
	for i, ref := range cfg.References {
		if ref.Name == "MSForms" {
			cfg.References = append(cfg.References[:i], cfg.References[i+1:]...)
			break
		}
	}
	unreferenced, err := Load(t.TempDir(), cfg)
	if err != nil {
		t.Fatal(err)
	}
	if got := Resolver(project, unreferenced.Symbols).ResolveSymbol(procedureir.SymbolReference{Name: "fmShowDropButtonWhenAlways", Module: "Main"}).Status; got != procedureir.ResolutionIncomplete {
		t.Fatalf("unreferenced MSForms leaked: %s", got)
	}
}
