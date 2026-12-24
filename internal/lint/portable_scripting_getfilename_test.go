package lint

import (
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestLintScriptingGetFileNameScopeAndLiteralControl(t *testing.T) {
	for _, mode := range []string{"unscoped", "NoRef", "unknown Scripting", "unknown version", "LCID mismatch", "broken", "unrelated"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv(typedb.EnvDir, t.TempDir())
			cfg := config.Default()
			cfg.Semantic.ReferencesComplete = mode != "unscoped"
			ref := config.SemanticReference{Name: "Scripting", LibID: "{420B2830-E718-11CF-893D-00A0C9054228}", Major: 1}
			switch mode {
			case "unscoped", "NoRef":
			case "unknown version":
				ref.Major, ref.Minor = 0, 0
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
			root := t.TempDir()
			source := "Sub Probe(ByVal p As Scripting.FileSystemObject)\n n = p.GetFileName(\"x\")\n Dim literalControl(0 To -1) As Long\n n = p.MissingPartial\nEnd Sub\n"
			writeLintModule(t, root, "Main.bas", source)
			l := Linter{RootDir: root, Config: cfg}
			metadata, err := l.loadReferenceMetadata()
			if err != nil {
				t.Fatal(err)
			}
			_, found := metadata.DB.ResolveMember("Scripting.FileSystemObject", "GetFileName")
			if found != (mode == "unscoped") {
				t.Fatal("lint metadata scope leak")
			}
			batch, err := l.Run()
			if err != nil {
				t.Fatal(err)
			}
			standalone, err := l.LintSource(filepath.Join(root, "src/modules/Main.bas"), []byte(source))
			if err != nil {
				t.Fatal(err)
			}
			for _, lines := range [][]int{constantRuleLines(batch, "VB061"), constantRuleLines(standalone, "VB061")} {
				if len(lines) != 1 || lines[0] != 3 {
					t.Fatalf("literal control lost: %+v", lines)
				}
			}
		})
	}
}
