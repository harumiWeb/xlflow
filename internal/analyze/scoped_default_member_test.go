package analyze

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"os"
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/typedb"
	vbaast "github.com/harumiWeb/xlflow/internal/vba/ast"
	vbacfg "github.com/harumiWeb/xlflow/internal/vba/cfg"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

func TestScopedDefaultMemberTypeEvidence(t *testing.T) {
	for _, mode := range []string{"generated", "ambiguous interface", "legacy no digest", "coclass", "bad digest", "missing output", "curated", "incomplete", "legacy incomplete"} {
		t.Run(mode, func(t *testing.T) {
			dir, metadata := t.TempDir(), t.TempDir()
			source, confidence := "typelib", "generated"
			kind := "interface"
			if mode == "coclass" {
				kind = "class"
			}
			if mode == "curated" {
				source, confidence = "xlflow", "curated"
			}
			if mode == "incomplete" {
				confidence = "incomplete"
			}
			ambiguousKind := "class"
			if mode == "ambiguous interface" {
				ambiguousKind = "interface"
			}
			body := []byte(`{"schema_version":2,"symbols":{"types":[{"name":"Fixture.NoDefault","library":"Fixture","kind":"` + kind + `","source":"` + source + `","confidence":"` + confidence + `"},{"name":"Fixture.Known","library":"Fixture","kind":"class","source":"typelib","confidence":"generated","properties":[{"name":"Value","return_type":"String","default":true}]},{"name":"Fixture.Ambiguous","library":"Fixture","kind":"` + ambiguousKind + `","aliases":["AmbiguousAlias"],"source":"typelib","confidence":"generated","properties":[{"name":"One","return_type":"String","default":true},{"name":"Two","return_type":"String","default":true}]}]}}`)
			digest := sha256.Sum256(body)
			coverage := &typedb.NamespaceCoverage{Evidence: "synthetic default-member control", SHA256: hex.EncodeToString(digest[:])}
			if mode == "legacy no digest" {
				coverage = nil
			}
			if mode == "bad digest" {
				coverage.SHA256 = "0000000000000000000000000000000000000000000000000000000000000000"
			}
			ref := config.SemanticReference{Name: "Fixture", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
			manifest := typedb.Manifest{SchemaVersion: 1, Generator: "xlflow", CatalogRevision: typedb.TypeDBCatalogRevision, Libraries: []typedb.ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Output: "fixture.generated.json", NamespaceCoverage: coverage}}}
			encoded, err := json.Marshal(manifest)
			if err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(filepath.Join(metadata, "manifest.json"), encoded, 0600); err != nil {
				t.Fatal(err)
			}
			if mode != "missing output" {
				if err := os.WriteFile(filepath.Join(metadata, "fixture.generated.json"), body, 0600); err != nil {
					t.Fatal(err)
				}
			}
			cfg := config.Default()
			cfg.Analyze.DetectImplicitDefaultMemberAccess = true
			cfg.Semantic = config.SemanticConfig{References: []config.SemanticReference{ref}, ReferencesComplete: false}
			loaded, err := semanticrefs.Load(metadata, cfg.Semantic)
			if err != nil {
				t.Fatal(err)
			}
			if loaded.Complete || loaded.Symbols.Resolve("MissingRead", typedb.SymbolValue).State != typedb.Incomplete {
				t.Fatal("partial inventory must not gain external absence")
			}
			if mode == "generated" || mode == "ambiguous interface" || mode == "legacy no digest" {
				typ := loaded.Symbols.Resolve("Fixture.NoDefault", typedb.SymbolType)
				if typ.Type == nil || typ.Type.Source != "typelib" || typ.Type.Confidence != "generated" {
					t.Fatalf("generated receiver premise failed: %+v", typ)
				}
			}
			if mode == "ambiguous interface" {
				for _, name := range []string{"Fixture.Ambiguous", "AmbiguousAlias"} {
					selected := loaded.Symbols.Resolve(name, typedb.SymbolType)
					typ, ok := loaded.DB.ResolveType(name)
					if !ok || selected.State != typedb.Resolved || selected.Type == nil ||
						selected.Type.Name != "Fixture.Ambiguous" || typ.Name != selected.Type.Name ||
						typ.Kind != "interface" || typ.Confidence != "generated" ||
						len(typ.Properties) != 2 || !typ.Properties[0].Default || !typ.Properties[1].Default {
						t.Fatalf("expected two explicit defaults on the selected interface for %s: %+v", name, selected)
					}
				}
			}
			db := &TypeDatabase{DB: loaded.DB, Complete: loaded.Complete, Symbols: loaded.Symbols}
			if mode == "legacy incomplete" {
				db.Symbols = nil
			}
			src := "Option Explicit\nPublic Sub Example()\n Dim result As Variant\n Dim item As Fixture.NoDefault\n Dim known As Fixture.Known\n Dim ambiguous As Fixture.Ambiguous\n Dim unknown As MissingType\n Set item = New Fixture.NoDefault\n Set known = New Fixture.Known\n Set ambiguous = New Fixture.Ambiguous\n Set unknown = New MissingType\n result = item\n result = known\n result = ambiguous\n result = unknown\n result = MissingRead\n Dim viaAlias As AmbiguousAlias\n Set viaAlias = CreateObject(\"Fixture.Widget\")\n result = viaAlias\nEnd Sub\n"
			writeModule(t, dir, "Main.bas", src)
			batch, err := (Analyzer{RootDir: dir, Config: cfg, TypeDB: db}).RunResultContext(t.Context())
			if err != nil {
				t.Fatal(err)
			}
			path := filepath.Join(dir, "Main.bas")
			parsed, err := vbaast.ParseDocument(path, []byte(src))
			if err != nil {
				t.Fatal(err)
			}
			ir, err := procedureir.BuildParsed(procedureir.BuildOptions{RootDir: dir, Path: path}, parsed)
			if err != nil {
				t.Fatal(err)
			}
			realtime, err := SourceRealtimeFindingsParsedIRCFGWithTypeDB(dir, cfg, parsed, ir, vbacfg.BuildDocument(ir), db)
			if err != nil {
				t.Fatal(err)
			}
			wantInvalid, wantKnown := 0, 1
			if mode == "generated" || mode == "ambiguous interface" || mode == "legacy no digest" {
				wantInvalid = 1
			}
			if mode == "bad digest" || mode == "missing output" {
				wantKnown = 0
			}
			for surface, findings := range map[string][]Finding{"batch": batch.Findings, "realtime": realtime} {
				if got := findingsByCode(findings, "VBA249"); len(got) != wantInvalid || len(got) > 0 && got[0].Line != 12 {
					t.Errorf("%s VBA249=%+v want %d at no-default receiver only", surface, got, wantInvalid)
				}
				if got := len(findingsByCode(findings, "VBA253")); got != wantKnown {
					t.Errorf("%s known default=%d want %d", surface, got, wantKnown)
				}
				if got := findingsByCode(findings, "VB029"); len(got) != 0 {
					t.Errorf("%s partial external VB029=%+v", surface, got)
				}
			}
		})
	}
}
