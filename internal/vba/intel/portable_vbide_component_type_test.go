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

func TestVBIDEComponentTypeEditorScopes(t *testing.T) {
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
					props = append(props, map[string]any{"name": "Type", "return_type": typ, "read_only": false, "summary": "LOCAL_TYPE"})
				}
				b, _ := json.Marshal(map[string]any{"types": []any{map[string]any{"name": "VBIDE.VBComponent", "library": "VBIDE", "properties": props}}, "constants": []any{map[string]any{"name": "vbext_ct_MSForm", "library": "VBIDE", "type": "Long", "value": "300"}}})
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
			doc := Document{Path: "Main.bas", Source: "Sub Probe(ByVal stm As VBIDE.VBComponent)\n n = stm.Type\n stm.Type = vbext_ct_MSForm\n Call stm.Export(\"x\")\n n = stm.MissingPartial\nEnd Sub\n"}
			items, e := a.Completions(doc, Position{Line: 1, Character: len(" n = stm.Ty")}, []Document{doc})
			if e != nil {
				t.Fatal(e)
			}
			hover, e := a.Hover(doc, Position{Line: 1, Character: len(" n = stm.Ty")}, []Document{doc})
			if e != nil {
				t.Fatal(e)
			}
			sig, e := a.SignatureHelp(doc, Position{Line: 3, Character: len(" Call stm.Export(")}, []Document{doc})
			if e != nil {
				t.Fatal(e)
			}
			ds := a.Diagnostics(doc)
			ro := diagnosticsByCode(ds, "VB034")
			positive := mode == "unscoped" || (strings.HasPrefix(mode, "local ") && mode != "local omitted")
			if hasCompletion(items, "Type") != positive {
				t.Fatalf("completion scope %+v", items)
			}
			if positive {
				want := "VBIDE.vbext_ComponentType"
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
			if mode == "unscoped" {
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
			t.Log("B2_EDITOR " + string(b))
		})
	}
}

func TestVBIDEComponentTypeImportReturnAndOtherOwner(t *testing.T) {
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	if err = db.MergeJSON([]byte(`{"types":[{"name":"Other.Widget","library":"Other","properties":[{"name":"Type","return_type":"String"}]}]}`)); err != nil {
		t.Fatal(err)
	}
	a := Analyzer{Config: config.Default(), RootDir: t.TempDir(), DB: db, TypeDBResolutionIncomplete: true}
	source := "Sub Probe(ByVal cs As VBIDE.VBComponents, ByVal other As Other.Widget)\n n = cs.Import(\"x.bas\").Type\n cs.Import(\"x.bas\").Type = 1\n n = other.Type\nEnd Sub\n"
	doc := Document{Path: "Main.bas", Source: source}
	lines := strings.Split(source, "\n")
	for _, line := range []int{1, 3} {
		pos := Position{Line: line, Character: strings.Index(lines[line], "Type") + 2}
		items, e := a.Completions(doc, pos, []Document{doc})
		if e != nil {
			t.Fatal(e)
		}
		if !hasCompletion(items, "Type") {
			t.Fatalf("chain completion %+v", items)
		}
		hover, e := a.Hover(doc, pos, []Document{doc})
		if e != nil {
			t.Fatal(e)
		}
		want := "VBIDE.vbext_ComponentType"
		if line == 3 {
			want = "String"
		}
		if hover == nil || !strings.Contains(hover.Contents, want) {
			t.Fatalf("owner/chain hover %+v want%s", hover, want)
		}
	}
	ro := diagnosticsByCode(a.Diagnostics(doc), "VB034")
	start := strings.Index(lines[2], "Type")
	want := Range{Start: Position{Line: 2, Character: start}, End: Position{Line: 2, Character: start + 4}}
	if len(ro) != 1 || ro[0].Range != want {
		t.Fatalf("Import return readonly range %+v want%+v", ro, want)
	}
}
