package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
)

// Local fake leases record admission/release and inject a queued cleanup warning.
// No shared namespace, foreign marker, other target or principal is touched.
func TestSavedReferencesApplyCoordination(t *testing.T) {
	for _, scenario := range []string{"missing", "directory", "invalid-toml", "semantic-conflict", "success", "cleanup-success", "cleanup-failure", "identity-change", "bytes-change", "mode-change", "canceled", "acquire-failure"} {
		t.Run(scenario, func(t *testing.T) {
			root := t.TempDir()
			path := filepath.Join(root, config.FileName)
			if err := config.Write(path, config.Default()); err != nil {
				t.Fatal(err)
			}
			workbook := savedReferenceWorkbook(t, root)
			inventory, err := vbaproject.ReadWorkbookReferenceInventory(workbook)
			if err != nil {
				t.Fatal(err)
			}
			body, err := json.Marshal(inventory)
			if err != nil {
				t.Fatal(err)
			}
			review := filepath.Join(root, "review.json")
			if err := os.WriteFile(review, body, 0600); err != nil {
				t.Fatal(err)
			}
			switch scenario {
			case "missing", "directory":
				if err := os.Remove(path); err != nil {
					t.Fatal(err)
				}
				if scenario == "directory" {
					if err := os.Mkdir(path, 0700); err != nil {
						t.Fatal(err)
					}
				}
			case "invalid-toml":
				if err := os.WriteFile(path, []byte("[invalid"), 0600); err != nil {
					t.Fatal(err)
				}
			case "semantic-conflict":
				f, err := os.OpenFile(path, os.O_APPEND|os.O_WRONLY, 0)
				if err != nil {
					t.Fatal(err)
				}
				_, writeErr := f.WriteString("\n[semantic]\nreferences_complete = false\n")
				closeErr := f.Close()
				if err := errors.Join(writeErr, closeErr); err != nil {
					t.Fatal(err)
				}
			}
			original, _ := os.ReadFile(path)
			info, _ := os.Lstat(path)
			var stdout bytes.Buffer
			a := &app{cwd: root, json: true, stdout: &stdout, stderr: &bytes.Buffer{}}
			acquired, released := 0, 0
			ctx, cancel := context.WithCancel(t.Context())
			defer cancel()
			cmd := a.typeDBApplyReferencesCommandWithAcquire(func(cmd *cobra.Command, gotRoot string) (func(), error) {
				acquired++
				if gotRoot != root {
					t.Fatalf("wrong lease target %q", gotRoot)
				}
				if scenario == "acquire-failure" {
					return nil, errors.New("injected acquire failure")
				}
				switch scenario {
				case "identity-change":
					if err := os.Rename(path, path+".previous"); err != nil {
						t.Fatal(err)
					}
					if err := os.WriteFile(path, original, 0600); err != nil {
						t.Fatal(err)
					}
				case "bytes-change":
					if err := os.WriteFile(path, append(original, []byte("\n# concurrent edit\n")...), 0600); err != nil {
						t.Fatal(err)
					}
				case "mode-change":
					if err := os.Chmod(path, 0400); err != nil {
						t.Fatal(err)
					}
					t.Cleanup(func() { _ = os.Chmod(path, 0600) })
				case "canceled", "cleanup-failure":
					cancel()
				}
				return func() {
					released++
					if stdout.Len() != 0 {
						t.Fatal("result rendered before lease release")
					}
					if strings.HasPrefix(scenario, "cleanup-") {
						a.configWarnings = append(a.configWarnings, map[string]any{"code": "coordination_cleanup_failed", "marker": "local-fake-marker", "message": "injected cleanup failure"})
					}
				}, nil
			})
			cmd.SilenceErrors, cmd.SilenceUsage = true, true
			cmd.SetArgs([]string{"--inventory", review, "--config", path})
			err = cmd.ExecuteContext(ctx)
			supported := checkReferenceFileWrites() == nil
			invalid := scenario == "missing" || scenario == "directory" || scenario == "invalid-toml" || scenario == "semantic-conflict"
			wantSuccess := supported && (scenario == "success" || scenario == "cleanup-success")
			if (err == nil) != wantSuccess {
				t.Fatalf("success=%v want %v: %v %s", err == nil, wantSuccess, err, stdout.String())
			}
			wantCode := output.ExitConfig
			if wantSuccess {
				wantCode = output.ExitSuccess
			} else if !supported {
				wantCode = output.ExitEnvironment
			}
			if output.ExitCode(err) != wantCode {
				t.Fatalf("exit=%d want %d", output.ExitCode(err), wantCode)
			}
			wantAcquire, wantRelease := 1, 1
			if invalid || !supported {
				wantAcquire, wantRelease = 0, 0
			} else if scenario == "acquire-failure" {
				wantRelease = 0
			}
			if acquired != wantAcquire || released != wantRelease {
				t.Fatalf("admission/release=%d/%d want %d/%d", acquired, released, wantAcquire, wantRelease)
			}
			var env output.Envelope
			if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
				t.Fatal(err)
			}
			wantStatus := output.StatusFailed
			if wantSuccess {
				wantStatus = output.StatusOK
			}
			if env.Status != wantStatus {
				t.Fatalf("status=%q want %q", env.Status, wantStatus)
			}
			if supported && strings.HasPrefix(scenario, "cleanup-") {
				warnings, _ := json.Marshal(env.Warnings)
				if bytes.Count(warnings, []byte("coordination_cleanup_failed")) != 1 || !bytes.Contains(warnings, []byte("local-fake-marker")) {
					t.Fatalf("cleanup warning missing or duplicated: %s", warnings)
				}
			}
			if !supported && !strings.Contains(stdout.String(), "saved_references_apply_unsupported") {
				t.Fatal(stdout.String())
			}
			after, _ := os.ReadFile(path)
			if wantSuccess {
				cfg, err := config.Load(root)
				if err != nil || len(cfg.Semantic.References) != 2 || cfg.Semantic.ReferencesComplete || bytes.Equal(original, after) {
					t.Fatalf("completed publication lost: %v %s", err, after)
				}
			} else if scenario != "bytes-change" || !supported {
				if !bytes.Equal(original, after) {
					t.Fatal("failed apply changed original bytes")
				}
			} else if !bytes.Equal(after, append(original, []byte("\n# concurrent edit\n")...)) {
				t.Fatal("concurrent edit was overwritten")
			}
			if info != nil && info.Mode().IsRegular() && scenario != "identity-change" {
				afterInfo, err := os.Lstat(path)
				if err != nil || (!wantSuccess && !os.SameFile(info, afterInfo)) {
					t.Fatal("failed apply changed target identity")
				}
			}
			matches, err := filepath.Glob(filepath.Join(root, ".xlflow-references-*.tmp"))
			if err != nil || len(matches) != 0 {
				t.Fatal("temporary sibling leak")
			}
		})
	}
}
