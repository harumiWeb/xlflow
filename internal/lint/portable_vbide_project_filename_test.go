package lint

import (
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestLintVBIDEProjectFileNameScopeAndLiteralControl(t *testing.T) {
	for _, mode := range []string{"unscoped", "NoRef", "unknown VBIDE", "unknown version", "LCID mismatch", "broken", "unrelated"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv(typedb.EnvDir, t.TempDir())
			cfg := config.Default()
			cfg.Semantic.ReferencesComplete = mode != "unscoped"
			ref := config.SemanticReference{Name: "VBIDE", LibID: "{0002E157-0000-0000-C000-000000000046}", Major: 2, Minor: 5}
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
			source := "Sub Probe(ByVal p As VBIDE.VBProject)\n n = p.FileName\n Dim literalControl(0 To -1) As Long\n n = p.MissingPartial\nEnd Sub\n"
			writeLintModule(t, root, "Main.bas", source)
			l := Linter{RootDir: root, Config: cfg}
			metadata, err := l.loadReferenceMetadata()
			if err != nil {
				t.Fatal(err)
			}
			_, found := metadata.DB.ResolveMember("VBIDE.VBProject", "FileName")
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
