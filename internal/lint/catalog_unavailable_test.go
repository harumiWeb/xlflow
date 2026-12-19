package lint

import (
	"context"
	"os"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestCatalogDirectoryUnavailableKeepsLocalLint(t *testing.T) {
	for _, name := range []string{"HOME", "USERPROFILE", "HOMEDRIVE", "HOMEPATH", typedb.EnvDir} {
		t.Setenv(name, "")
		if err := os.Unsetenv(name); err != nil {
			t.Fatal(err)
		}
	}
	if _, err := typedb.ResolveDir(""); err == nil {
		t.Fatal("missing-home premise did not fail directory resolution")
	}
	for _, scoped := range []bool{false, true} {
		name := "legacy"
		if scoped {
			name = "scoped"
		}
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			writeLintModule(t, dir, "Main.bas", "Option Explicit\nPublic Sub Example()\n Dim result As Variant\n result = MissingRead\n y = 1\nEnd Sub\n")
			cfg := config.Default()
			if scoped {
				cfg.Semantic = config.SemanticConfig{ReferencesComplete: true, References: []config.SemanticReference{{Name: "Fixture", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}}}
			}
			result, err := (Linter{RootDir: dir, Config: cfg}).RunResultContext(context.Background())
			if err != nil {
				t.Fatalf("optional catalog aborted local lint: %v", err)
			}
			var found []string
			for _, issue := range result.Issues {
				if issue.Code == "VB029" {
					found = append(found, issue.Message)
				}
			}
			if len(found) != 1 || !strings.Contains(found[0], "Variable y ") {
				t.Fatalf("local target must remain, external absence must not: %v", found)
			}
			warning := false
			for _, item := range result.Warnings {
				message, _ := item["message"].(string)
				warning = warning || item["code"] == "type_db_load_warning" && strings.Contains(message, "directory")
			}
			if !warning {
				t.Fatalf("missing catalog warning: %+v", result.Warnings)
			}
		})
	}
}
