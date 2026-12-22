package intel

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
)

func TestVBIDEComponentsEditorTypedBridgeAndScope(t *testing.T) {
	for _, scoped := range []bool{false, true} {
		loaded, err := semanticrefs.Load(t.TempDir(), config.SemanticConfig{ReferencesComplete: scoped})
		if err != nil {
			t.Fatal(err)
		}
		a := Analyzer{Config: config.Default(), RootDir: t.TempDir(), DB: loaded.DB, ValueSymbols: loaded.Symbols, TypeDBResolutionIncomplete: !loaded.Complete}
		doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: "Sub Probe(ByVal project As VBIDE.VBProject)\n    Dim components As VBIDE.VBComponents\n    Dim component As VBIDE.VBComponent\n    Set components = project.VBComponents\n    Set component = components.Import(\"module.bas\")\n    Call component.Export(\"module.bas\")\n    n = components.Count\n    Call project.VBComponents.Import(\"module.bas\")\nEnd Sub\n"}
		for _, query := range []struct {
			line int
			text string
		}{{4, "    Set component = components.Imp"}, {7, "    Call project.VBComponents.Imp"}} {
			items, err := a.Completions(doc, Position{Line: query.line, Character: len(query.text)}, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			if hasCompletion(items, "Import") == scoped {
				t.Fatalf("bridge completion scope=%t line=%d: %+v", scoped, query.line, items)
			}
		}
		help, err := a.SignatureHelp(doc, Position{Line: 4, Character: len("    Set component = components.Import(")}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if scoped {
			if help != nil && len(help.Signatures) > 0 {
				t.Fatalf("scoped signature leaked: %+v", help)
			}
		} else if help == nil || len(help.Signatures) != 1 || !strings.Contains(help.Signatures[0].Label, "filename As String") || !strings.Contains(help.Signatures[0].Label, "VBIDE.VBComponent") {
			t.Fatalf("required typed Import signature missing: %+v", help)
		}
		hover, err := a.Hover(doc, Position{Line: 6, Character: len("    n = components.Co")}, []Document{doc})
		if err != nil {
			t.Fatal(err)
		}
		if !scoped && (hover == nil || !strings.Contains(hover.Contents, "Long")) {
			t.Fatalf("Count hover missing: %+v", hover)
		}
	}
}

func TestVBIDEComponentsRequiredReadOnlyAndPartialMisses(t *testing.T) {
	for _, scoped := range []bool{false, true} {
		loaded, err := semanticrefs.Load(t.TempDir(), config.SemanticConfig{ReferencesComplete: scoped})
		if err != nil {
			t.Fatal(err)
		}
		a := Analyzer{Config: config.Default(), RootDir: t.TempDir(), DB: loaded.DB, ValueSymbols: loaded.Symbols, TypeDBResolutionIncomplete: !loaded.Complete}
		doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: "Sub Probe(ByVal components As VBIDE.VBComponents, ByVal component As VBIDE.VBComponent)\n    Call components.Import()\n    Call component.Export()\n    components.Count = 1\n    Call components.NotInPartialCatalog()\n    n = components.Count\n    Call component.Export(filename:=\"ok.bas\")\nEnd Sub\n"}
		diagnostics := a.Diagnostics(doc)
		args, ro := diagnosticsByCode(diagnostics, "VB045"), diagnosticsByCode(diagnostics, "VB034")
		if scoped {
			if len(args) != 0 || len(ro) != 0 {
				t.Fatalf("unreferenced metadata produced diagnostics: %+v", diagnostics)
			}
			continue
		}
		if len(args) != 2 || args[0].Range.Start.Line != 1 || args[1].Range.Start.Line != 2 {
			t.Fatalf("required filename contract: %+v", args)
		}
		wantRO := Range{Start: Position{Line: 3, Character: len("    components.")}, End: Position{Line: 3, Character: len("    components.Count")}}
		if len(ro) != 1 || ro[0].Range != wantRO {
			t.Fatalf("read-only contract: %+v", ro)
		}
		if got := diagnosticsByCode(diagnostics, "VB033"); len(got) != 0 {
			t.Fatalf("partial omission became absence proof: %+v", got)
		}
	}
}

func TestVBIDEComponentsLocalReceiverShadowStaysLateBound(t *testing.T) {
	a := newTestAnalyzer(t)
	doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), Source: "Private components As VBIDE.VBComponents\nSub Known()\n    Call components.Import()\n    components.Count = 1\nEnd Sub\nSub Shadow(ByVal components As Object)\n    Call components.Import()\n    components.Count = 1\nEnd Sub\n"}
	diagnostics := a.Diagnostics(doc)
	args, ro := diagnosticsByCode(diagnostics, "VB045"), diagnosticsByCode(diagnostics, "VB034")
	if len(args) != 1 || args[0].Range.Start.Line != 2 || len(ro) != 1 || ro[0].Range.Start.Line != 3 {
		t.Fatalf("local Object receiver did not shadow the module receiver: %+v", diagnostics)
	}
}
