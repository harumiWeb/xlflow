package typedb

import (
	"os"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestValueSupersetGuardsAreNotDeclarations(t *testing.T) {
	ref := PortableReferences()[1]
	body := `{"schema_version":2,"symbols":{"constants":[{"name":"Exported","library":"Excel"}],"value_name_guards":[{"name":"GuardOnly","library":"Excel"},{"name":"Exported","library":"Excel"},{"name":"ForeignGuard","library":"Unreferenced"}]}}`
	for _, contract := range []string{"typelib-value-name-superset-v1", "future-contract"} {
		t.Run(contract, func(t *testing.T) {
			dir := t.TempDir()
			writeProjectMetadata(t, dir, ref, body, &NamespaceCoverage{Types: true, Values: true, Contract: contract, Evidence: "synthetic complete name superset"})
			got, err := LoadForProject(dir, ReferenceInventory{Complete: true, References: []Reference{ref}})
			if err != nil {
				t.Fatal(err)
			}
			for _, name := range []string{"GuardOnly", "Excel.GuardOnly"} {
				r := got.Symbols.Resolve(name, SymbolValue)
				if r.State != Incomplete || r.Constant != nil || r.Global != nil {
					t.Fatalf("guard became declaration/absence: %+v", r)
				}
			}
			if got.Symbols.Resolve("Exported", SymbolValue).State != Resolved {
				t.Fatal("positive lost")
			}
			want := Absent
			if contract != "typelib-value-name-superset-v1" {
				want = Incomplete
			}
			if r := got.Symbols.Resolve("ArbitraryMiss", SymbolValue); r.State != want {
				t.Fatalf("miss %+v want %s", r, want)
			}
			if r := got.Symbols.Resolve("ForeignGuard", SymbolValue); r.State != want {
				t.Fatalf("unreferenced guard leaked: %+v", r)
			}
			if got.Symbols.Resolve("ArbitraryMiss", SymbolType).State != Incomplete || got.Complete {
				t.Fatal("value coverage promoted type coverage")
			}
			if got.Symbols.Resolve("xlUp", SymbolValue).State != Resolved {
				t.Fatal("compatible curated positive lost")
			}
			// Changing the exported compatibility DB cannot change the frozen index.
			for i := range got.DB.ValueNameGuards {
				if got.DB.ValueNameGuards[i].Name == "GuardOnly" {
					got.DB.ValueNameGuards[i].Name = "ChangedGuard"
				}
			}
			if got.Symbols.Resolve("GuardOnly", SymbolValue).State != Incomplete {
				t.Fatal("guard index was mutable")
			}
			if got.Symbols.Resolve("ChangedGuard", SymbolValue).State != want {
				t.Fatal("changed compatibility guard leaked into index")
			}
			ref.Minor++
			mismatched, err := LoadForProject(dir, ReferenceInventory{Complete: true, References: []Reference{ref}})
			ref.Minor--
			if err != nil || mismatched.Symbols.Resolve("ArbitraryMiss", SymbolValue).State != Incomplete {
				t.Fatal("unknown version proved absence")
			}
		})
	}
}

func TestGeneratedEnvelopeVersionAndLegacyFallback(t *testing.T) {
	for _, body := range []string{`{"schema_version":3,"symbols":{}}`, `{"schema_version":2}`} {
		if err := vbadb.New().MergeJSON([]byte(body)); err == nil {
			t.Fatal("unsupported envelope accepted")
		}
	}
	dir := t.TempDir()
	ref := PortableReferences()[1]
	body := `{"schema_version":2,"symbols":{"value_name_guards":[{"name":"Protected","library":"Excel"}]}}`
	writeProjectMetadata(t, dir, ref, body, &NamespaceCoverage{Values: true, Contract: "typelib-value-name-superset-v1", Evidence: "synthetic"})
	// Manifest-free project selection cannot adopt raw output guards as coverage.
	if err := os.Remove(ManifestPath(dir)); err != nil {
		t.Fatal(err)
	}
	got, err := LoadForProject(dir, ReferenceInventory{Complete: true, References: []Reference{ref}})
	if err != nil || len(got.GeneratedFiles) != 0 || got.Generated || got.Symbols.Resolve("Miss", SymbolValue).State != Incomplete {
		t.Fatal("missing manifest proved absence")
	}
}

func TestSupersetCoverageNeedsScopedVersionedGuards(t *testing.T) {
	for _, body := range []string{
		`{"value_name_guards":[{"name":"Guard","library":"Excel"}]}`,
		`{"schema_version":2,"symbols":{}}`,
		`{"schema_version":2,"symbols":{"value_name_guards":[{"name":"Guard","library":"Unreferenced"}]}}`,
	} {
		dir := t.TempDir()
		ref := PortableReferences()[1]
		writeProjectMetadata(t, dir, ref, body, &NamespaceCoverage{Values: true, Contract: "typelib-value-name-superset-v1", Evidence: "synthetic"})
		result, err := LoadForProject(dir, ReferenceInventory{Complete: true, References: []Reference{ref}})
		if err != nil || result.Symbols.Resolve("Missing", SymbolValue).State != Incomplete {
			t.Fatalf("invalid guard proof accepted: %+v %v", result, err)
		}
	}
}
