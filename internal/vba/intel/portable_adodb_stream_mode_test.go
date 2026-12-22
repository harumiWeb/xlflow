package intel

import (
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestADODBStreamModeEditorScopes(t *testing.T) {
	for _, mode := range []string{"unscoped", "NoRef", "unknown ADODB", "unknown version", "LCID mismatch", "broken", "unrelated", "local Object", "local Long", "local String", "local omitted", "portable local"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
			cfg := config.Default()
			cfg.Semantic.ReferencesComplete = mode != "unscoped"
			ref := config.SemanticReference{Name: "ADODB", LibID: "{00000201-0000-0010-8000-00AA006D2EA4}", Major: 2, Minor: 5}
			switch mode {
			case "unscoped", "NoRef":
			case "unknown version":
				ref.Major = 0
				ref.Minor = 0
				cfg.Semantic.References = []config.SemanticReference{ref}
			case "LCID mismatch":
				ref.LCID = 1033
				cfg.Semantic.References = []config.SemanticReference{ref}
			case "broken":
				ref.Broken = true
				cfg.Semantic.References = []config.SemanticReference{ref}
			case "unrelated":
				cfg.Semantic.References = []config.SemanticReference{{Name: "Other", LibID: "{22222222-2222-2222-2222-222222222222}", Major: 1}}
			default:
				cfg.Semantic.References = []config.SemanticReference{ref}
			}
			local := strings.HasPrefix(mode, "local ") || mode == "portable local"
			typ := strings.TrimPrefix(mode, "local ")
			if local {
				props := []map[string]any{}
				if mode != "local omitted" {
					props = append(props, map[string]any{"name": "Mode", "return_type": typ, "read_only": true, "summary": "LOCAL_MODE"})
				}
				b, _ := json.Marshal(map[string]any{"types": []any{map[string]any{"name": "ADODB.Stream", "library": "ADODB", "properties": props}}, "constants": []any{map[string]any{"name": "adModeReadWrite", "library": "ADODB", "type": "Long", "value": "300"}}})
				if e := os.WriteFile(filepath.Join(dir, "ado.generated.json"), b, 0600); e != nil {
					t.Fatal(e)
				}
				if e := typedb.WriteManifest(dir, typedb.Manifest{Libraries: []typedb.ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "ado.generated.json"}}}); e != nil {
					t.Fatal(e)
				}
			}
			loaded, e := semanticrefs.LoadWithPolicy(dir, cfg.Semantic, mode == "portable local")
			if e != nil {
				t.Fatal(e)
			}
			a := Analyzer{Config: cfg, RootDir: t.TempDir(), DB: loaded.DB, ValueSymbols: loaded.Symbols, TypeDBResolutionIncomplete: !loaded.Complete}
			doc := Document{Path: "Main.bas", Source: "Sub Probe(ByVal stm As ADODB.Stream)\n n = stm.Mode\n stm.Mode = adModeReadWrite\n Call stm.WriteText(\"x\", adWriteLine)\n n = stm.MissingPartial\nEnd Sub\n"}
			items, e := a.Completions(doc, Position{Line: 1, Character: len(" n = stm.Mo")}, []Document{doc})
			if e != nil {
				t.Fatal(e)
			}
			hover, e := a.Hover(doc, Position{Line: 1, Character: len(" n = stm.Mo")}, []Document{doc})
			if e != nil {
				t.Fatal(e)
			}
			sig, e := a.SignatureHelp(doc, Position{Line: 3, Character: len(" Call stm.WriteText(")}, []Document{doc})
			if e != nil {
				t.Fatal(e)
			}
			ds := a.Diagnostics(doc)
			ro := diagnosticsByCode(ds, "VB034")
			positive := mode == "unscoped" || (strings.HasPrefix(mode, "local ") && mode != "local omitted")
			if hasCompletion(items, "Mode") != positive {
				t.Fatalf("completion scope %+v", items)
			}
			if positive {
				want := "ADODB.ConnectModeEnum"
				if local {
					want = typ
				}
				if hover == nil || !strings.Contains(hover.Contents, want) {
					t.Fatalf("hover %+v want %s", hover, want)
				}
			} else if hover != nil {
				t.Fatalf("hover leak %+v", hover)
			}
			if mode == "unscoped" {
				if sig == nil || len(sig.Signatures) != 1 {
					t.Fatal("prior A1 signature lost")
				}
			} else if sig != nil && len(sig.Signatures) > 0 {
				t.Fatal("A1 supplemented local or scoped")
			}
			if local && positive {
				if len(ro) != 1 || ro[0].Range != (Range{Start: Position{Line: 2, Character: 5}, End: Position{Line: 2, Character: 9}}) {
					t.Fatalf("local RO authority %+v", ro)
				}
			} else if len(ro) != 0 {
				t.Fatalf("RO leak %+v", ro)
			}
			if len(diagnosticsByCode(ds, "VB033")) != 0 {
				t.Fatal("partial omission promoted")
			}
			b, _ := json.Marshal(map[string]any{"mode": mode, "completion": items, "hover": hover, "signature": sig, "ro": ro})
			t.Log("A2_EDITOR " + string(b))
		})
	}
}
