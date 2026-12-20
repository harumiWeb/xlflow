package cli

import (
	"bytes"
	"encoding/json"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestReviewLSPCheckAcceptsNonExcelProjectInventory(t *testing.T) {
	for _, mode := range []string{"partial", "complete synthetic", "inventory incomplete", "unavailable", "broken"} {
		t.Run(mode, func(t *testing.T) {
			metadata := t.TempDir()
			semantic := refmetadata.Write(t, metadata, mode == "complete synthetic")
			switch mode {
			case "inventory incomplete":
				semantic.ReferencesComplete = false
			case "unavailable":
				semantic.References[0].Major++
			case "broken":
				semantic.References[0].Broken = true
			}
			// Check before invoking the CLI: a stale fixture could enter registry
			// bootstrap and would be an invalid control for this environment test.
			status, err := typedb.StatusFor(typedb.Options{Dir: metadata})
			if err != nil || status.Stale || !status.ManifestExists {
				t.Fatalf("current metadata required before command: %+v, %v", status, err)
			}
			t.Setenv(typedb.EnvDir, metadata)
			project := t.TempDir()
			cfg := config.Default()
			cfg.Semantic = semantic
			if err := config.Write(filepath.Join(project, config.FileName), cfg); err != nil {
				t.Fatal(err)
			}
			var stdout, stderr bytes.Buffer
			a := &app{cwd: project, stdout: &stdout, stderr: &stderr, stdoutTerminal: func() bool { return false }, stderrTerminal: func() bool { return false }}
			root := a.rootCommand()
			root.SetArgs([]string{"--json", "lsp", "--check"})
			if err := root.Execute(); err != nil {
				t.Fatalf("valid scoped startup rejected: %v\n%s\n%s", err, stdout.String(), stderr.String())
			}
			var got struct {
				Status string        `json:"status"`
				TypeDB typedb.Status `json:"type_db"`
			}
			if err := json.Unmarshal(stdout.Bytes(), &got); err != nil || got.Status != "ok" || got.TypeDB.Dir != metadata || got.TypeDB.Stale {
				t.Fatalf("check result=%+v err=%v output=%s", got, err, stdout.String())
			}
			if strings.Contains(stderr.String(), "attempting best-effort generation") {
				t.Fatalf("unexpected bootstrap: %s", stderr.String())
			}
			if mode != "complete synthetic" && !strings.Contains(stderr.String(), "type database warning:") {
				t.Fatalf("optional coverage warning lost: %s", stderr.String())
			}
		})
	}
}
