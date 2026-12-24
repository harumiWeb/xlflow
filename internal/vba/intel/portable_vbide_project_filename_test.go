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

func TestVBIDEProjectFileNameEditorScopes(t *testing.T) {
	for _, mode := range []string{"unscoped", "NoRef", "unknown VBIDE", "unknown version", "LCID mismatch", "broken", "unrelated", "local Object", "local Long", "local String", "local omitted", "portable local"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
			cfg := config.Default()
			cfg.Semantic.ReferencesComplete = mode != "unscoped"
			ref := config.SemanticReference{Name: "VBIDE", LibID: "{0002E157-0000-0000-C000-000000000046}", Major: 2, Minor: 5}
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
					props = append(props, map[string]any{"name": "FileName", "return_type": typ, "read_only": false, "summary": "LOCAL_FILENAME"})
				}
				b, _ := json.Marshal(map[string]any{"types": []any{map[string]any{"name": "VBIDE.VBProject", "library": "VBIDE", "properties": props}}, "constants": []any{map[string]any{"name": "vbext_ct_MSForm", "library": "VBIDE", "type": "Long", "value": "300"}}})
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
			doc := Document{Path: "Main.bas", Source: "Sub Probe(ByVal stm As VBIDE.VBProject)\n n = stm.FileName\n stm.FileName = 1\n Call stm.Export(\"x\")\n n = stm.MissingPartial\nEnd Sub\n"}
			items, e := a.Completions(doc, Position{Line: 1, Character: len(" n = stm.FileNa")}, []Document{doc})
			if e != nil {
				t.Fatal(e)
			}
			hover, e := a.Hover(doc, Position{Line: 1, Character: len(" n = stm.FileNa")}, []Document{doc})
			if e != nil {
				t.Fatal(e)
			}
			ds := a.Diagnostics(doc)
			ro := diagnosticsByCode(ds, "VB034")
			positive := mode == "unscoped" || (strings.HasPrefix(mode, "local ") && mode != "local omitted")
			if hasCompletion(items, "FileName") != positive {
				t.Fatalf("completion scope %+v", items)
			}
			if positive {
				want := "String"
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
				if len(ro) != 1 || ro[0].Range != (Range{Start: Position{Line: 2, Character: 5}, End: Position{Line: 2, Character: 13}}) {
					t.Fatalf("local RO authority %+v", ro)
				}
			} else if len(ro) != 0 {
				t.Fatalf("RO leak %+v", ro)
			}
			if len(diagnosticsByCode(ds, "VB033")) != 0 {
				t.Fatal("partial omission promoted")
			}
			b, _ := json.Marshal(map[string]any{"mode": mode, "completion": items, "hover": hover, "ro": ro})
			t.Log("B3_EDITOR " + string(b))
		})
	}
}

func TestVBIDEProjectFileNameLocalShadow(t *testing.T) {
	cfg := config.Default()
	loaded, err := semanticrefs.LoadWithPolicy(t.TempDir(), cfg.Semantic, false)
	if err != nil {
		t.Fatal(err)
	}
	a := Analyzer{Config: cfg, RootDir: t.TempDir(), DB: loaded.DB, ValueSymbols: loaded.Symbols, TypeDBResolutionIncomplete: !loaded.Complete}
	doc := Document{Path: "Main.bas", Source: "Sub Probe(ByVal p As Object)\n p.FileName = 1\nEnd Sub\n"}
	if ds := diagnosticsByCode(a.Diagnostics(doc), "VB034"); len(ds) != 0 {
		t.Fatalf("late-bound shadow promoted %+v", ds)
	}
}

func TestVBIDEProjectFileNameOtherOwner(t *testing.T) {
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	if err = db.MergeJSON([]byte(`{"types":[{"name":"Other.Project","library":"Other","properties":[{"name":"FileName","return_type":"Long","summary":"OTHER_OWNER"}]}]}`)); err != nil {
		t.Fatal(err)
	}
	a := Analyzer{Config: config.Default(), RootDir: t.TempDir(), DB: db, TypeDBResolutionIncomplete: true}
	doc := Document{Path: "Main.bas", Source: "Sub Probe(ByVal p As Other.Project)\n n = p.FileName\n p.FileName = 1\nEnd Sub\n"}
	hover, err := a.Hover(doc, Position{Line: 1, Character: 10}, []Document{doc})
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil || !strings.Contains(hover.Contents, "Long") || strings.Contains(hover.Contents, "As String") {
		t.Fatalf("other owner %+v", hover)
	}
	if ds := diagnosticsByCode(a.Diagnostics(doc), "VB034"); len(ds) != 0 {
		t.Fatalf("other owner became readonly %+v", ds)
	}
}
