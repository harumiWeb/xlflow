package lint

import (
	"context"
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestLintVBIDEComponentTypeConstantsRespectConfiguredScope(t *testing.T) {
	const source = `Attribute VB_Name = "Main"
Option Explicit
Public Const Projected As Long = VBIDE.vbext_ct_MSForm - 4
Public Sub Probe()
    Dim qualified(0 To VBIDE.vbext_ct_MSForm - 4) As Long
    Dim bare(0 To vbext_ct_MSForm - 4) As Long
    Dim projectedBound(0 To Projected) As Long
    Dim literalControl(0 To -1) As Long
    VBIDE.vbext_ct_MSForm = 0
    vbext_ct_MSForm = 0
End Sub
`
	for _, mode := range []string{"unscoped", "NoRef", "unknown VBIDE", "unknown version", "LCID mismatch", "broken", "unrelated"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv(typedb.EnvDir, t.TempDir())
			cfg := config.Default()
			if mode != "unscoped" {
				cfg.Semantic.ReferencesComplete = true
			}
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
				cfg.Semantic.References = []config.SemanticReference{{Name: "Excel", LibID: "{00020813-0000-0000-C000-000000000046}", Major: 1, Minor: 9}}
			default:
				cfg.Semantic.References = []config.SemanticReference{ref}
			}
			dir := t.TempDir()
			writeLintModule(t, dir, "Main.bas", source)
			linter := Linter{RootDir: dir, Config: cfg}
			values := linter.projectConstantValuesContext(context.Background(), []string{filepath.Join(dir, "src/modules/Main.bas")})
			_, qualified := values["vbide.vbext_ct_msform"]
			if qualified != (mode == "unscoped") {
				t.Fatalf("constant fold scope %s %+v", mode, values)
			}
			record, _ := json.Marshal(map[string]any{"mode": mode, "qualifiedFound": qualified, "qualifiedValue": values["vbide.vbext_ct_msform"]})
			t.Log("B2_LINT " + string(record))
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

func TestLintVBIDEComponentTypeLocalAndShadowAuthority(t *testing.T) {
	for _, mode := range []string{"local", "NoRef with cache", "shadow"} {
		t.Run(mode, func(t *testing.T) {
			dbdir := t.TempDir()
			t.Setenv(typedb.EnvDir, dbdir)
			body := `{"types":[{"name":"VBIDE.VBComponent","library":"VBIDE","properties":[{"name":"Type","return_type":"String","read_only":true,"summary":"LOCAL_TYPE"}]}],"constants":[{"name":"vbext_ct_MSForm","library":"VBIDE","enum_group":"vbext_ComponentType","type":"Long","value":"300"}]}`
			if e := os.WriteFile(filepath.Join(dbdir, "ado.generated.json"), []byte(body), 0600); e != nil {
				t.Fatal(e)
			}
			ref := config.SemanticReference{Name: "VBIDE", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 99, Minor: 1, LCID: 1041}
			if e := typedb.WriteManifest(dbdir, typedb.Manifest{Libraries: []typedb.ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, LCID: ref.LCID, Output: "ado.generated.json"}}}); e != nil {
				t.Fatal(e)
			}
			cfg := config.Default()
			cfg.Semantic.ReferencesComplete = true
			if mode == "local" {
				cfg.Semantic.References = []config.SemanticReference{ref}
			}
			source := "Option Explicit\nPublic Const Bound As Long = VBIDE.vbext_ct_MSForm\nSub Probe()\n Dim a(0 To VBIDE.vbext_ct_MSForm - 4) As Long\n Dim b(0 To -1) As Long\n VBIDE.vbext_ct_MSForm = 0\nEnd Sub\n"
			if mode == "shadow" {
				source = "Sub Probe()\n Const vbext_ct_MSForm As Long = 99\n Dim a(0 To vbext_ct_MSForm - 100) As Long\nEnd Sub\n"
			}
			root := t.TempDir()
			writeLintModule(t, root, "Main.bas", source)
			l := Linter{RootDir: root, Config: cfg}
			values := l.projectConstantValuesContext(context.Background(), []string{filepath.Join(root, "src/modules/Main.bas")})
			v, found := values["vbide.vbext_ct_msform"]
			if mode == "local" {
				if !found || v.Integer != 300 {
					t.Fatalf("local value replaced %+v", values)
				}
			} else if found {
				t.Fatalf("unreferenced cached constant leaked %+v", values)
			}
			batch, e := l.Run()
			if e != nil {
				t.Fatal(e)
			}
			standalone, e := l.LintSource(filepath.Join(root, "src/modules/Main.bas"), []byte(source))
			if e != nil {
				t.Fatal(e)
			}
			want := []int{5}
			if mode == "shadow" {
				want = []int{3}
			}
			if !reflect.DeepEqual(constantRuleLines(batch, "VB061"), want) {
				t.Fatalf("local/shadow bounds %+v", batch)
			}
			if mode == "NoRef with cache" && (len(constantRuleLines(batch, "VB060")) != 0 || len(constantRuleLines(standalone, "VB060")) != 0) {
				t.Fatal("constant write leak")
			}
			b, _ := json.Marshal(map[string]any{"mode": mode, "projectValues": values, "batch": batch, "standalone": standalone})
			t.Log("B2_LINT_LOCAL " + string(b))
		})
	}
}
