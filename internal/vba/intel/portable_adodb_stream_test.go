package intel

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
)

func TestADODBStreamEditorMetadataHonorsScope(t *testing.T) {
	for _, scoped := range []bool{false, true} {
		loaded, err := semanticrefs.Load(t.TempDir(), config.SemanticConfig{ReferencesComplete: scoped})
		if err != nil {
			t.Fatal(err)
		}
		a := Analyzer{Config: config.Default(), RootDir: t.TempDir(), DB: loaded.DB, ValueSymbols: loaded.Symbols, TypeDBResolutionIncomplete: !loaded.Complete}
		doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: "Sub Probe()\n    Dim stm As ADODB.Stream\n    Call stm.WriteText(\"text\", adWriteLine)\n    n = stm.Size\nEnd Sub\n"}
		items, err := a.Completions(doc, Position{Line: 2, Character: len("    Call stm.Write")}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if hasCompletion(items, "WriteText") == scoped {
			t.Fatalf("completion scope=%t: %+v", scoped, items)
		}
		help, err := a.SignatureHelp(doc, Position{Line: 2, Character: len("    Call stm.WriteText(\"text\", ")}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if scoped {
			if help != nil && len(help.Signatures) > 0 {
				t.Fatalf("signature leak: %+v", help)
			}
		} else if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "Data As String") || !strings.Contains(help.Signatures[0].Label, "Options As ADODB.StreamWriteEnum") {
			t.Fatalf("reviewed signature missing: %+v", help)
		}
		hover, err := a.Hover(doc, Position{Line: 3, Character: len("    n = stm.Si")}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if !scoped && (hover == nil || !strings.Contains(hover.Contents, "Long")) {
			t.Fatalf("property hover: %+v", hover)
		}
	}
}
