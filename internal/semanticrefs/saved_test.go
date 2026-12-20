package semanticrefs

import (
	"fmt"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/pack/ovba"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestSavedInventoryWithCoveredMetadataStillCannotProveAbsence(t *testing.T) {
	dir := t.TempDir()
	exact := refmetadata.Write(t, dir, true)
	ref := exact.References[0]
	raw, err := ovba.BuildProjectReferences([]ovba.RegisteredReferenceSpec{{Name: ref.Name, LibID: fmt.Sprintf(`*\G%s#%X.%X#%X#Z:\never-open.tlb#Synthetic`, ref.LibID, ref.Major, ref.Minor, ref.LCID)}}, 1252)
	if err != nil {
		t.Fatal(err)
	}
	p := &vbaproject.Project{Props: vbaproject.ProjectProps{CodePage: 1252}, ReferencesRaw: raw}
	cfg, _, err := ConfigFromSavedInventory(p.ReferenceInventory())
	if err != nil {
		t.Fatal(err)
	}
	for _, control := range []struct {
		cfg     config.SemanticConfig
		missing typedb.ResolutionState
	}{{exact, typedb.Absent}, {cfg, typedb.Incomplete}} {
		loaded, err := Load(dir, control.cfg)
		if err != nil {
			t.Fatal(err)
		}
		if loaded.Symbols.Resolve("KnownExternal", typedb.SymbolValue).State != typedb.Resolved || loaded.Symbols.Resolve("UnknownRead", typedb.SymbolValue).State != control.missing {
			t.Fatal("saved inventory promoted absence or lost independent positive")
		}
	}
}

func TestSavedInventorySelectionIsExactAndAlwaysIncomplete(t *testing.T) {
	raw, err := ovba.BuildProjectReferences([]ovba.RegisteredReferenceSpec{
		{Name: "Office", LibID: `*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#Z:\missing.dll#Synthetic`},
		{Name: "Zero", LibID: `*\G{11111111-2222-3333-4444-555555555555}#0.0#0##`},
		{Name: "Excel", LibID: `*\G{00020813-0000-0000-C000-000000000046}#1.9#0#Z:\missing.exe#Synthetic`},
	}, 1252)
	if err != nil {
		t.Fatal(err)
	}
	p := &vbaproject.Project{Props: vbaproject.ProjectProps{CodePage: 1252}, ReferencesRaw: raw}
	cfg, warnings, err := ConfigFromSavedInventory(p.ReferenceInventory())
	if err != nil || cfg.ReferencesComplete || len(cfg.References) != 2 || len(warnings) < 2 {
		t.Fatalf("config=%+v warnings=%v err=%v", cfg, warnings, err)
	}
	if cfg.References[0].Name != "Office" || cfg.References[0].Minor != 0 || cfg.References[1].Name != "Excel" || cfg.References[1].LCID != 0 {
		t.Fatal("wire identity or order changed")
	}
	loaded, err := Load(t.TempDir(), cfg)
	if err != nil {
		t.Fatal(err)
	}
	if loaded.Symbols.Resolve("Excel.Worksheet", typedb.SymbolType).State != typedb.Resolved {
		t.Fatal("exact known positive lost")
	}
	if loaded.Symbols.Resolve("NotARealExternalValue", typedb.SymbolValue).State != typedb.Incomplete || loaded.Complete {
		t.Fatal("saved references fabricated a negative proof")
	}
	if loaded.Symbols.Resolve("Office.FileDialog", typedb.SymbolType).State != typedb.Incomplete {
		t.Fatal("wire Office 2.0 matched portable 2.8")
	}
}

func TestSavedInventoryDoesNotTurnUnknownGroupsIntoZero(t *testing.T) {
	for _, raw := range [][]byte{nil, {0xFF}} {
		p := &vbaproject.Project{Props: vbaproject.ProjectProps{CodePage: 1252}, ReferencesRaw: raw}
		cfg, warnings, err := ConfigFromSavedInventory(p.ReferenceInventory())
		if err != nil || cfg.ReferencesComplete || len(cfg.References) != 0 || len(warnings) == 0 {
			t.Fatalf("unknown config: %+v %v %v", cfg, warnings, err)
		}
	}
}
