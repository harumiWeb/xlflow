package lspserver

import (
	"bytes"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestPortableCheckAndStartupIgnoreApplicableCurrentCache(t *testing.T) {
	dir := t.TempDir()
	cfg := config.Default()
	cfg.Semantic = refmetadata.Write(t, dir, true)
	for _, portable := range []bool{false, true} {
		var stderr bytes.Buffer
		opts := Options{RootDir: t.TempDir(), Config: cfg, TypeDBDir: dir, PortableOnly: portable, Stderr: &stderr}
		s, cleanup, err := New(opts)
		if err != nil {
			t.Fatal(err)
		}
		if _, found := s.db.ResolveType("TestLib.Widget"); found == portable {
			t.Fatalf("portable=%t selected generated metadata=%t", portable, found)
		}
		if err := Check(opts); err != nil {
			t.Fatal(err)
		}
		if portable && stderr.Len() == 0 {
			t.Fatal("missing incomplete capability warning")
		}
		want := typedb.Absent
		if portable {
			want = typedb.Incomplete
		}
		if got := s.analyzer.ValueSymbols.Resolve("MissingRead", typedb.SymbolValue); got.State != want {
			t.Fatalf("portable=%t: %+v", portable, got)
		}
		cleanup()
	}
}
