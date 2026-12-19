package semanticrefs

import (
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestReviewExplicitMajorZeroReference(t *testing.T) {
	for _, mode := range []string{"exact zero", "major mismatch", "minor mismatch", "locale mismatch", "broken"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
			semantic := refmetadata.Write(t, dir, true)
			semantic.References[0].Major = 0
			manifest, err := typedb.ReadManifest(dir)
			if err != nil {
				t.Fatal(err)
			}
			manifest.Libraries[0].Major = 0
			if err := typedb.WriteManifest(dir, manifest); err != nil {
				t.Fatal(err)
			}
			switch mode {
			case "major mismatch":
				semantic.References[0].Major = 1
			case "minor mismatch":
				semantic.References[0].Minor = 1
			case "locale mismatch":
				semantic.References[0].LCID = 1
			case "broken":
				semantic.References[0].Broken = true
			}
			cfg := config.Default()
			cfg.Semantic = semantic
			project := t.TempDir()
			if err := config.Write(filepath.Join(project, config.FileName), cfg); err != nil {
				t.Fatal(err)
			}
			decoded, err := config.Load(project)
			if err != nil {
				t.Fatal(err)
			}
			loaded, err := Load(dir, decoded.Semantic)
			if err != nil {
				t.Fatal(err)
			}
			positive, missing := typedb.Incomplete, typedb.Incomplete
			if mode == "exact zero" {
				positive, missing = typedb.Resolved, typedb.Absent
			}
			for name, want := range map[string]typedb.ResolutionState{"KnownExternal": positive, "MissingRead": missing, "TestLib.MissingRead": missing} {
				if got := loaded.Symbols.Resolve(name, typedb.SymbolValue).State; got != want {
					t.Fatalf("%s=%s want %s; warnings=%v", name, got, want, loaded.Warnings)
				}
			}
		})
	}
}

func TestReviewCapturedMajorZeroRemainsIncomplete(t *testing.T) {
	dir, manifest := capturedFixture(t, true, func(input map[string]any) {
		input["references"].([]map[string]any)[0]["major"] = 0
	})
	manifest["libraries"].([]map[string]any)[0]["major"] = 0
	writeCapturedManifest(t, dir, manifest)
	snapshot, err := typedb.LoadCapturedSnapshot(dir)
	if err != nil {
		t.Fatal(err)
	}
	cfg, warnings, err := ConfigFromInventoryJSON(snapshot.InventoryJSON)
	if err != nil || cfg.ReferencesComplete || len(cfg.References) != 0 || len(warnings) == 0 {
		t.Errorf("captured zero must be excluded: cfg=%+v warnings=%v err=%v", cfg, warnings, err)
	}
	converted, err := Load(dir, cfg)
	if err != nil || converted.Symbols.Resolve("MissingRead", typedb.SymbolValue).State != typedb.Incomplete {
		t.Errorf("converted capture gained absence: warnings=%v err=%v", converted.Warnings, err)
	}
	// Capture validation remains stricter than explicitly authored versions.
	// The raw byte adapter must not change the validated snapshot's evidence.
	if snapshot.Inventory.Complete || snapshot.Metadata.Symbols.Resolve("KnownExternal", typedb.SymbolValue).State != typedb.Incomplete || snapshot.Metadata.Symbols.Resolve("MissingRead", typedb.SymbolValue).State != typedb.Incomplete {
		t.Fatalf("capture validation was relaxed: inventory=%+v warnings=%v", snapshot.Inventory, snapshot.Metadata.Warnings)
	}
}
