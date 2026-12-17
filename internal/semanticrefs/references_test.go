package semanticrefs

import (
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestEmptyCompleteInventoryStillWarnsAndCannotProveAbsence(t *testing.T) {
	result, err := Load(t.TempDir(), config.SemanticConfig{ReferencesComplete: true})
	if err != nil {
		t.Fatal(err)
	}
	if result.Complete || result.Symbols.Resolve("Unknown", typedb.SymbolValue).State != typedb.Incomplete || len(result.Warnings) == 0 {
		t.Fatalf("empty reference inventory: %+v", result)
	}
}
