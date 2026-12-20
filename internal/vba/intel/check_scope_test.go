package intel

import (
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestReviewAnalyzerCheckKeepsCorePrerequisites(t *testing.T) {
	scoped, err := typedb.LoadForProject(t.TempDir(), typedb.ReferenceInventory{Complete: false})
	if err != nil {
		t.Fatal(err)
	}
	builtin, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	for _, test := range []struct {
		name     string
		analyzer Analyzer
		want     string
	}{
		{"nil legacy", Analyzer{}, "not loaded"},
		{"nil scoped", Analyzer{ValueSymbols: scoped.Symbols}, "not loaded"},
		{"empty legacy", Analyzer{DB: vbadb.New()}, "missing Excel.Application"},
		{"incomplete legacy", Analyzer{DB: vbadb.New(), TypeDBResolutionIncomplete: true}, "missing Excel.Application"},
		{"builtin", Analyzer{DB: builtin}, ""},
		{"scoped optional coverage", Analyzer{DB: scoped.DB, ValueSymbols: scoped.Symbols, TypeDBResolutionIncomplete: !scoped.Complete}, ""},
	} {
		t.Run(test.name, func(t *testing.T) {
			err := test.analyzer.Check()
			if test.want == "" {
				if err != nil {
					t.Fatal(err)
				}
			} else if err == nil || !strings.Contains(err.Error(), test.want) {
				t.Fatalf("error=%v want %q", err, test.want)
			}
		})
	}
}
