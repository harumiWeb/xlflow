package intel

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
)

func TestTier3EditorMetadataHonorsConfiguredScope(t *testing.T) {
	for _, scoped := range []bool{false, true} {
		cfg := config.SemanticConfig{ReferencesComplete: scoped}
		loaded, err := semanticrefs.Load(t.TempDir(), cfg)
		if err != nil {
			t.Fatal(err)
		}
		a := Analyzer{Config: config.Default(), RootDir: t.TempDir(), DB: loaded.DB, ValueSymbols: loaded.Symbols, TypeDBResolutionIncomplete: !loaded.Complete}
		doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: "Sub Probe()\n    Dim cm As VBIDE.CodeModule\n    Call cm.ReplaceLine(1, \"text\")\n    n = cm.CountOfLines\nEnd Sub\n"}
		items, err := a.Completions(doc, Position{Line: 2, Character: len("    Call cm.Replace")}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if hasCompletion(items, "ReplaceLine") == scoped {
			t.Fatalf("completion applicability scoped=%t: %+v", scoped, items)
		}
		help, err := a.SignatureHelp(doc, Position{Line: 2, Character: len("    Call cm.ReplaceLine(1, ")}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if scoped {
			if help != nil && len(help.Signatures) > 0 {
				t.Fatalf("scoped signature leak: %+v", help)
			}
		} else if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "line As Long, code As String") {
			t.Fatalf("unscoped reviewed signature missing: %+v", help)
		}
		hover, err := a.Hover(doc, Position{Line: 3, Character: len("    n = cm.CountOf")}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if !scoped && (hover == nil || !strings.Contains(hover.Contents, "Long")) {
			t.Fatalf("reviewed property hover missing: %+v", hover)
		}
	}
}
