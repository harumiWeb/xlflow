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
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestScriptingGetFileNameEditorScopes(t *testing.T) {
	for _, mode := range []string{"unscoped", "NoRef", "unknown Scripting", "unknown version", "LCID mismatch", "broken", "unrelated", "local Object", "local Long", "local String", "local omitted", "portable local"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
			cfg := config.Default()
			cfg.Semantic.ReferencesComplete = mode != "unscoped"
			ref := config.SemanticReference{Name: "Scripting", LibID: "{420B2830-E718-11CF-893D-00A0C9054228}", Major: 1}
			switch mode {
			case "unscoped", "NoRef":
			case "unknown version":
				ref.Major = 0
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
			ret := strings.TrimPrefix(mode, "local ")
			if local {
				methods := []map[string]any{}
				if mode != "local omitted" {
					methods = append(methods, map[string]any{"name": "GetFileName", "return_type": ret, "summary": "LOCAL_METHOD", "parameters": []any{map[string]any{"name": "localArg", "type": "String", "optional": true}}})
				}
				body, _ := json.Marshal(map[string]any{"types": []any{map[string]any{"name": "Scripting.FileSystemObject", "library": "Scripting", "methods": methods}}})
				if err := os.WriteFile(filepath.Join(dir, "local.json"), body, 0600); err != nil {
					t.Fatal(err)
				}
				if err := typedb.WriteManifest(dir, typedb.Manifest{Libraries: []typedb.ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, LCID: ref.LCID, Output: "local.json"}}}); err != nil {
					t.Fatal(err)
				}
			}
			loaded, err := semanticrefs.LoadWithPolicy(dir, cfg.Semantic, mode == "portable local")
			if err != nil {
				t.Fatal(err)
			}
			a := Analyzer{Config: cfg, RootDir: t.TempDir(), DB: loaded.DB, ValueSymbols: loaded.Symbols, TypeDBResolutionIncomplete: !loaded.Complete}
			source := "Sub Probe(ByVal fso As Scripting.FileSystemObject)\n n = fso.GetFileName(\"x\")\n n = fso.GetFileName()\n n = fso.MissingPartial\nEnd Sub\n"
			doc := Document{Path: "Main.bas", Source: source}
			pos := Position{Line: 1, Character: len(" n = fso.GetFileNa")}
			items, err := a.Completions(doc, pos, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			hover, err := a.Hover(doc, pos, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			sig, err := a.SignatureHelp(doc, Position{Line: 1, Character: len(" n = fso.GetFileName(")}, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			positive := mode == "unscoped" || (strings.HasPrefix(mode, "local ") && mode != "local omitted")
			if hasCompletion(items, "GetFileName") != positive {
				t.Fatalf("scope completion %+v", items)
			}
			if positive {
				want := "String"
				if local {
					want = ret
				}
				if hover == nil || !strings.Contains(hover.Contents, want) || sig == nil || len(sig.Signatures) != 1 {
					t.Fatalf("hover/sig %+v %+v", hover, sig)
				}
			} else if hover != nil || (sig != nil && len(sig.Signatures) > 0) {
				t.Fatal("hover/signature leak")
			}
			ds := a.Diagnostics(doc)
			args := diagnosticsByCode(ds, "VB045")
			if mode == "unscoped" {
				line := strings.Split(source, "\n")[2]
				want := Range{Start: Position{Line: 2, Character: strings.Index(line, "fso.")}, End: Position{Line: 2, Character: len(line)}}
				if len(args) != 1 || args[0].Range != want {
					t.Fatalf("required full range %+v want%+v", args, want)
				}
			} else if len(args) != 0 {
				t.Fatalf("local/scoped argument contract overwritten %+v", args)
			}
			if len(diagnosticsByCode(ds, "VB033")) != 0 {
				t.Fatal("partial miss promoted")
			}
			t.Logf("C1_EDITOR %s hover=%+v required=%+v", mode, hover, args)
		})
	}
}
func TestScriptingGetFileNameOtherOwnerAndShadow(t *testing.T) {
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	if err = db.MergeJSON([]byte(`{"types":[{"name":"Other.FSO","library":"Other","methods":[{"name":"GetFileName","return_type":"Long"}]}]}`)); err != nil {
		t.Fatal(err)
	}
	a := Analyzer{Config: config.Default(), RootDir: t.TempDir(), DB: db, TypeDBResolutionIncomplete: true}
	doc := Document{Path: "Main.bas", Source: "Sub Probe(ByVal fso As Other.FSO, ByVal late As Object)\n n = fso.GetFileName()\n n = late.GetFileName()\nEnd Sub\n"}
	hover, err := a.Hover(doc, Position{Line: 1, Character: 13}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Long") {
		t.Fatalf("other owner %+v", hover)
	}
	if ds := diagnosticsByCode(a.Diagnostics(doc), "VB045"); len(ds) != 0 {
		t.Fatalf("other/late gained required contract %+v", ds)
	}
	named := Document{Path: "Named.bas", Source: "Sub Probe(ByVal fso As Scripting.FileSystemObject)\n n = fso.GetFileName(pathspec:=\"x\")\n n = fso.GetFileName(42)\nEnd Sub\n"}
	if ds := diagnosticsByCode(a.Diagnostics(named), "VB045"); len(ds) != 0 {
		t.Fatalf("required/named control %+v", ds)
	}
}
