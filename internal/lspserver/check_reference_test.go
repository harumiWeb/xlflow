package lspserver

import (
	"bytes"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestReviewCheckMatchesStartupWithoutExcelReference(t *testing.T) {
	for _, mode := range []string{"partial", "complete synthetic", "inventory incomplete", "unavailable", "broken"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
			semantic := refmetadata.Write(t, dir, mode == "complete synthetic")
			switch mode {
			case "inventory incomplete":
				semantic.ReferencesComplete = false
			case "unavailable":
				semantic.References[0].Major++
			case "broken":
				semantic.References[0].Broken = true
			}
			cfg := config.Default()
			cfg.Semantic = semantic
			var stderr bytes.Buffer
			opts := Options{RootDir: t.TempDir(), Config: cfg, TypeDBDir: dir, Stderr: &stderr}
			server, cleanup, err := New(opts)
			if err != nil {
				t.Fatalf("startup failed: %v", err)
			}
			defer cleanup()
			if _, found := server.db.ResolveType("Excel.Application"); found {
				t.Fatal("fixture unexpectedly contains Excel.Application")
			}
			if err := Check(opts); err != nil {
				t.Fatalf("pre-launch check rejects accepted startup: %v", err)
			}
			if mode != "complete synthetic" && stderr.Len() == 0 {
				t.Fatal("incomplete reference warnings were lost")
			}
			loaded, err := typedb.LoadForProject(dir, typedb.ReferenceInventory{Complete: semantic.ReferencesComplete, References: []typedb.Reference{{Name: semantic.References[0].Name, LibID: semantic.References[0].LibID, Major: semantic.References[0].Major, Minor: semantic.References[0].Minor, LCID: semantic.References[0].LCID, Broken: semantic.References[0].Broken}}})
			if err != nil {
				t.Fatal(err)
			}
			want := typedb.Incomplete
			if mode == "complete synthetic" {
				want = typedb.Absent
			}
			if loaded.Symbols.Resolve("MissingRead", typedb.SymbolValue).State != want {
				t.Fatalf("check altered optional reference coverage: %+v", loaded)
			}
		})
	}
}
