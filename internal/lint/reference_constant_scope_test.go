package lint

import (
	"context"
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

const scopedConstantSource = `Attribute VB_Name = "Main"
Option Explicit
Public Const Projected As Long = ADODB.ScopeLimit
Public Sub Probe()
    Dim qualified(0 To ADODB.ScopeLimit) As Long
    Dim bare(0 To ScopeLimit) As Long
    Dim projectedBound(0 To Projected) As Long
    Dim literalControl(0 To -1) As Long
    ADODB.ScopeLimit = 0
    ScopeLimit = 0
End Sub
`

func writeScopeConstantMetadata(t *testing.T, dir string, manifest bool) config.SemanticReference {
	t.Helper()
	// Owned fixture, not a claim that this ADODB version/locale is portable.
	ref := config.SemanticReference{Name: "ADODB", LibID: "{11111111-2222-3333-4444-555555555555}", Major: 2, Minor: 5}
	body := `{"constants":[{"name":"ScopeLimit","library":"ADODB","enum_group":"ScopeFixture","type":"Long","value":"-1"}]}`
	if err := os.WriteFile(filepath.Join(dir, "scope.generated.json"), []byte(body), 0o600); err != nil {
		t.Fatal(err)
	}
	if manifest {
		if err := typedb.WriteManifest(dir, typedb.Manifest{Libraries: []typedb.ManifestLibrary{{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "scope.generated.json"}}}); err != nil {
			t.Fatal(err)
		}
	}
	return ref
}

func constantRuleLines(issues []Issue, code string) []int {
	var lines []int
	for _, issue := range issues {
		if issue.Code == code {
			lines = append(lines, issue.Line)
		}
	}
	return lines
}

func TestLintReferenceConstantScope(t *testing.T) {
	for _, mode := range []string{"unscoped", "NoRef", "unknown ADODB", "unknown version", "locale mismatch", "broken", "unrelated", "matching local", "version mismatch local", "locale mismatch local"} {
		t.Run(mode, func(t *testing.T) {
			metadata := t.TempDir()
			local := mode == "matching local" || mode == "version mismatch local" || mode == "locale mismatch local"
			ref := writeScopeConstantMetadata(t, metadata, local)
			t.Setenv(typedb.EnvDir, metadata)
			cfg := config.Default()
			if mode != "unscoped" {
				cfg.Semantic.ReferencesComplete = true
			}
			switch mode {
			case "NoRef", "unscoped":
			case "unknown version":
				ref.Major, ref.Minor = 0, 0
				cfg.Semantic.References = []config.SemanticReference{ref}
			case "locale mismatch", "locale mismatch local":
				ref.LCID = 1033
				cfg.Semantic.References = []config.SemanticReference{ref}
			case "version mismatch local":
				ref.Minor++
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
			writeLintModule(t, dir, "Main.bas", scopedConstantSource)
			linter := Linter{RootDir: dir, Config: cfg}
			known := mode == "unscoped" || mode == "matching local"
			wantBounds, wantWrites := []int{8}, []int(nil)
			if known {
				wantBounds, wantWrites = []int{5, 6, 7, 8}, []int{9, 10}
			}
			issues, err := linter.Run()
			if err != nil {
				t.Fatal(err)
			}
			if got := constantRuleLines(issues, "VB061"); !reflect.DeepEqual(got, wantBounds) {
				t.Errorf("batch bound evidence = %v, want %v", got, wantBounds)
			}
			if got := constantRuleLines(issues, "VB060"); !reflect.DeepEqual(got, wantWrites) {
				t.Errorf("batch const-write evidence = %v, want %v", got, wantWrites)
			}
			// No precomputed constant/declaration table: exercise the standalone
			// fallback separately from the batch's scoped metadata snapshot.
			standalone, err := linter.LintSource(filepath.Join(dir, "src", "modules", "Main.bas"), []byte(scopedConstantSource))
			if err != nil {
				t.Fatal(err)
			}
			if got := constantRuleLines(standalone, "VB060"); !reflect.DeepEqual(got, wantWrites) {
				t.Errorf("standalone const-write evidence = %v, want %v", got, wantWrites)
			}
			if got := constantRuleLines(standalone, "VB061"); !reflect.DeepEqual(got, []int{8}) {
				t.Errorf("standalone must not invent external numeric values: %v", got)
			}
		})
	}
}

func TestLintConstantMetadataFailureStaysLocal(t *testing.T) {
	for _, mode := range []string{"missing", "malformed", "nil database"} {
		t.Run(mode, func(t *testing.T) {
			metadata := t.TempDir()
			t.Setenv(typedb.EnvDir, metadata)
			if mode == "malformed" {
				if err := os.WriteFile(filepath.Join(metadata, "broken.json"), []byte("{"), 0o600); err != nil {
					t.Fatal(err)
				}
			}
			dir := t.TempDir()
			writeLintModule(t, dir, "Main.bas", scopedConstantSource)
			linter := Linter{RootDir: dir, Config: config.Default()}
			if mode == "nil database" {
				linter.referenceMetadata = &typedb.LoadResult{}
			}
			values := linter.projectConstantValuesContext(context.Background(), []string{filepath.Join(dir, "src", "modules", "Main.bas")})
			if _, exists := values["projected"]; exists {
				t.Fatal("unavailable external metadata yielded a constant value")
			}
			issues, err := linter.LintSource(filepath.Join(dir, "src", "modules", "Main.bas"), []byte(scopedConstantSource))
			if err != nil {
				t.Fatal(err)
			}
			if got := constantRuleLines(issues, "VB060"); len(got) != 0 {
				t.Errorf("missing metadata proved a const write: %v", got)
			}
			if got := constantRuleLines(issues, "VB061"); !reflect.DeepEqual(got, []int{8}) {
				t.Errorf("local literal control lost: %v", got)
			}
		})
	}
}

func TestLintScopedConstantLocalShadowing(t *testing.T) {
	metadata := t.TempDir()
	ref := writeScopeConstantMetadata(t, metadata, true)
	t.Setenv(typedb.EnvDir, metadata)
	cfg := config.Default()
	cfg.Semantic.ReferencesComplete = true
	cfg.Semantic.References = []config.SemanticReference{ref}
	dir := t.TempDir()
	writeLintModule(t, dir, "Main.bas", `Attribute VB_Name = "Main"
Option Explicit
Public Const ScopeLimit As Long = 1
Public Const Projected As Long = ScopeLimit
Public Sub Probe()
    Dim good(0 To ScopeLimit) As Long
    Dim projectedGood(0 To Projected) As Long
    Dim externalBad(0 To ADODB.ScopeLimit) As Long
End Sub
Public Sub LocalShadow()
    Dim ScopeLimit As Long
    Dim dynamicBound(0 To ScopeLimit) As Long
    ScopeLimit = 1
End Sub
`)
	issues, err := (Linter{RootDir: dir, Config: cfg}).Run()
	if err != nil {
		t.Fatal(err)
	}
	if got := constantRuleLines(issues, "VB061"); !reflect.DeepEqual(got, []int{8}) {
		t.Fatalf("project/local shadow changed constant bounds: %v", got)
	}
	if got := constantRuleLines(issues, "VB060"); len(got) != 0 {
		t.Fatalf("writable local was classified as external Const: %v", got)
	}
}

func TestLintScopedConstantReferenceOrderAndQualifiedValues(t *testing.T) {
	metadata := t.TempDir()
	ref := writeScopeConstantMetadata(t, metadata, false)
	other := config.SemanticReference{Name: "Other", LibID: "{66666666-7777-8888-9999-000000000000}", Major: 1}
	if err := os.WriteFile(filepath.Join(metadata, "other.generated.json"), []byte(`{"constants":[{"name":"ScopeLimit","library":"Other","type":"Long","value":"1"}]}`), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := typedb.WriteManifest(metadata, typedb.Manifest{Libraries: []typedb.ManifestLibrary{
		{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "scope.generated.json"},
		{Name: other.Name, LibID: other.LibID, Major: other.Major, Output: "other.generated.json"},
	}}); err != nil {
		t.Fatal(err)
	}
	t.Setenv(typedb.EnvDir, metadata)
	for _, refs := range [][]config.SemanticReference{{ref, other}, {other, ref}} {
		cfg := config.Default()
		cfg.Semantic.ReferencesComplete = true
		cfg.Semantic.References = refs
		dir := t.TempDir()
		writeLintModule(t, dir, "Main.bas", `Attribute VB_Name = "Main"
Option Explicit
Public Const FromADODB As Long = ADODB.ScopeLimit
Public Const FromOther As Long = Other.ScopeLimit
Public Sub Probe()
    Dim bad(0 To FromADODB) As Long
    Dim good(0 To FromOther) As Long
    Dim collision(0 To ScopeLimit) As Long
    Dim literalControl(0 To -1) As Long
End Sub
`)
		linter := Linter{RootDir: dir, Config: cfg}
		loaded, err := linter.loadReferenceMetadata()
		if err != nil {
			t.Fatal(err)
		}
		if got := loaded.Symbols.Resolve("ScopeLimit", typedb.SymbolValue); got.State != typedb.Resolved || got.Library != refs[0].Name {
			t.Fatalf("resolver reference order changed: %+v", got)
		}
		// Constant folding deliberately remains conservative for duplicate bare
		// names; it must not confuse their distinct qualified numeric values.
		issues, err := linter.Run()
		if err != nil {
			t.Fatal(err)
		}
		if got := constantRuleLines(issues, "VB061"); !reflect.DeepEqual(got, []int{6, 9}) {
			t.Fatalf("qualified/collision folding changed: %v", got)
		}
	}
}
