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

func TestScopedWorksheetFunctionDependencyIsolation(t *testing.T) {
	for _, mode := range []string{"healthy", "partial namespaces", "legacy incomplete", "bad digest", "missing output", "curated", "incomplete type", "missing type"} {
		t.Run(mode, func(t *testing.T) {
			dir, metadata := t.TempDir(), t.TempDir()
			confidence, source := "generated", "typelib"
			if mode == "curated" {
				source, confidence = "xlflow", "curated"
			}
			if mode == "incomplete type" {
				confidence = "incomplete"
			}
			body := []byte(`{"schema_version":2,"symbols":{"types":[{"name":"Excel.Application","library":"Excel","source":"typelib","confidence":"generated","properties":[{"name":"WorksheetFunction","return_type":"Excel.WorksheetFunction"}]},{"name":"Excel.WorksheetFunction","library":"Excel","aliases":["WorksheetFunction"],"source":"` + source + `","confidence":"` + confidence + `","methods":[{"name":"Sum","return_type":"Double"}]}],"global_values":{"Application":"Excel.Application"},"value_name_guards":[{"name":"GuardOnly","library":"Excel"}]}}`)
			if mode == "missing type" {
				body = []byte(`{"schema_version":2,"symbols":{"types":[]}}`)
			}
			digest := sha256.Sum256(body)
			hash := hex.EncodeToString(digest[:])
			if mode == "bad digest" {
				hash = "0000000000000000000000000000000000000000000000000000000000000000"
			}
			ref := config.SemanticReference{Name: "Excel", LibID: "{00020813-0000-0000-C000-000000000046}", Major: 1, Minor: 9}
			manifest := typedb.Manifest{SchemaVersion: 1, Generator: "xlflow", CatalogRevision: typedb.TypeDBCatalogRevision, Libraries: []typedb.ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "excel.generated.json", NamespaceCoverage: &typedb.NamespaceCoverage{Evidence: "synthetic member-isolation control", SHA256: hash}}}}
			encoded, err := json.Marshal(manifest)
			if err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(filepath.Join(metadata, "manifest.json"), encoded, 0600); err != nil {
				t.Fatal(err)
			}
			if mode != "missing output" {
				if err := os.WriteFile(filepath.Join(metadata, "excel.generated.json"), body, 0600); err != nil {
					t.Fatal(err)
				}
			}
			cfg := config.Default()
			cfg.Analyze.DetectApplicationWorksheetFunction = true
			cfg.Semantic = config.SemanticConfig{References: []config.SemanticReference{ref}, ReferencesComplete: false}
			if mode == "partial namespaces" {
				cfg.Semantic.ReferencesComplete = true
			}
			loaded, err := semanticrefs.Load(metadata, cfg.Semantic)
			if err != nil {
				t.Fatal(err)
			}
			if loaded.Complete || loaded.Symbols.Resolve("MissingRead", typedb.SymbolValue).State != typedb.Incomplete {
				t.Fatal("partial inventory must not gain external absence")
			}
			if mode == "healthy" {
				typ := loaded.Symbols.Resolve("Excel.WorksheetFunction", typedb.SymbolType)
				if typ.Type == nil || typ.Type.Source != "typelib" || typ.Type.Confidence != "generated" {
					t.Fatalf("healthy fixture failed to load generated dependency: %+v", typ)
				}
			}
			src := "Option Explicit\nPublic Sub Example()\n Dim result As Variant\n result = Application.WorksheetFunction.Abs(1)\n result = Application.Sum(1)\n result = MissingRead\nEnd Sub\n"
			writeModule(t, dir, "Main.bas", src)
			path := filepath.Join(dir, "Main.bas")
			db := &TypeDatabase{DB: loaded.DB, Complete: loaded.Complete, Symbols: loaded.Symbols}
			if mode == "legacy incomplete" {
				db.Symbols = nil
			}
			batch, err := (Analyzer{RootDir: dir, Config: cfg, TypeDB: db}).RunResultContext(t.Context())
			if err != nil {
				t.Fatal(err)
			}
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
			want := 0
			if mode == "healthy" || mode == "partial namespaces" {
				want = 1
			}
			for surface, findings := range map[string][]Finding{"batch": batch.Findings, "realtime": realtime} {
				for _, code := range []string{"VBA252", "VBA261"} {
					if got := len(findingsByCode(findings, code)); got != want {
						t.Errorf("%s %s=%d want %d", surface, code, got, want)
					}
				}
				if got := findingsByCode(findings, "VB029"); len(got) != 0 {
					t.Errorf("%s partial external VB029=%+v", surface, got)
				}
			}
		})
	}
}
