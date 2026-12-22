package lint

import (
	"path/filepath"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestLintADODBStreamConstantsRespectConfiguredScope(t *testing.T) {
	const source = `Attribute VB_Name = "Main"
Option Explicit
Public Const Projected As Long = ADODB.adReadAll
Public Sub Probe()
    Dim qualified(0 To ADODB.adReadAll) As Long
    Dim bare(0 To adReadAll) As Long
    Dim projectedBound(0 To Projected) As Long
    Dim literalControl(0 To -1) As Long
    ADODB.adReadAll = 0
    adReadAll = 0
End Sub
`
	for _, mode := range []string{"unscoped", "NoRef", "unknown ADODB", "unknown version", "LCID mismatch", "broken", "unrelated"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv(typedb.EnvDir, t.TempDir())
			cfg := config.Default()
			if mode != "unscoped" {
				cfg.Semantic.ReferencesComplete = true
			}
			ref := config.SemanticReference{Name: "ADODB", LibID: "{00000201-0000-0010-8000-00AA006D2EA4}", Major: 2, Minor: 5}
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
				cfg.Semantic.References = []config.SemanticReference{{Name: "Excel", LibID: "{00020813-0000-0000-C000-000000000046}", Major: 1, Minor: 9}}
			default:
				cfg.Semantic.References = []config.SemanticReference{ref}
			}
			dir := t.TempDir()
			writeLintModule(t, dir, "Main.bas", source)
			linter := Linter{RootDir: dir, Config: cfg}
			issues, err := linter.Run()
			if err != nil {
				t.Fatal(err)
			}
			bounds, writes := []int{8}, []int(nil)
			if mode == "unscoped" {
				bounds, writes = []int{5, 6, 7, 8}, []int{9, 10}
			}
			if got := constantRuleLines(issues, "VB061"); !reflect.DeepEqual(got, bounds) {
				t.Errorf("batch bound evidence: %v, want %v", got, bounds)
			}
			if got := constantRuleLines(issues, "VB060"); !reflect.DeepEqual(got, writes) {
				t.Errorf("batch constant writes: %v, want %v", got, writes)
			}
			standalone, err := linter.LintSource(filepath.Join(dir, "src", "modules", "Main.bas"), []byte(source))
			if err != nil {
				t.Fatal(err)
			}
			if got := constantRuleLines(standalone, "VB060"); !reflect.DeepEqual(got, writes) {
				t.Errorf("standalone constant writes: %v, want %v", got, writes)
			}
			if got := constantRuleLines(standalone, "VB061"); !reflect.DeepEqual(got, []int{8}) {
				t.Errorf("standalone numeric evidence widened: %v", got)
			}
		})
	}
}
