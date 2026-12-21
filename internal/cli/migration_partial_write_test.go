package cli

import (
	"bytes"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

func TestMigrationArtifactWriteFailureRestoresOriginals(t *testing.T) {
	for _, mode := range []string{"frm", "sidecar"} {
		for _, existed := range []bool{false, true} {
			for _, target := range []string{"code", "spec"} {
				for _, fault := range []string{"before-write", "truncate", "partial", "success"} {
					t.Run(fmt.Sprintf("%s/existed=%v/%s/%s", mode, existed, target, fault), func(t *testing.T) {
						a, cfg, original, items := migrationFixture(t, mode)
						oldBody := []byte("prior authored artifact\nretained exact bytes\n")
						oldModes := map[string]os.FileMode{}
						for _, item := range items {
							for _, path := range []string{item.CodePath, item.SpecPath} {
								if existed {
									migrationWrite(t, path, oldBody)
									if err := os.Chmod(path, 0o600); err != nil {
										t.Fatal(err)
									}
									info, err := os.Stat(path)
									if err != nil {
										t.Fatal(err)
									}
									oldModes[path] = info.Mode()
								}
							}
						}
						failPath := items[1].CodePath
						if target == "spec" {
							failPath = items[1].SpecPath
						}
						injected := errors.New("synthetic migration write failure")
						calls := 0
						write := func(path string, body []byte, permission os.FileMode) error {
							if runtime.GOOS == "windows" {
								id, err := coordination.NewWorkbookIdentity(a.cwd, cfg.Excel.Path)
								if err != nil {
									t.Fatal(err)
								}
								if a.activeLeases.Lease(id) == nil {
									t.Fatal("write outside workbook admission")
								}
								other, err := coordination.NewManager(a.coordination.StateDir())
								if err != nil {
									t.Fatal(err)
								}
								grant, err := other.Acquire(t.Context(), coordination.AcquireRequest{Identity: id, Command: "rollback", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceWorkbook})
								if err == nil {
									_ = grant.Release()
									t.Fatal("workbook exclusion lost during write")
								}
								if !errors.Is(err, coordination.ErrWorkbookBusy) {
									t.Fatal(err)
								}
							}
							if path != failPath || fault == "success" {
								return os.WriteFile(path, body, permission)
							}
							calls++
							if fault == "before-write" {
								return injected
							}
							f, err := os.OpenFile(path, os.O_CREATE|os.O_WRONLY|os.O_TRUNC, permission)
							if err != nil {
								t.Fatal(err)
							}
							if fault == "partial" {
								if _, err := f.Write(body[:3]); err != nil {
									_ = f.Close()
									t.Fatal(err)
								}
							}
							if err := f.Close(); err != nil {
								t.Fatal(err)
							}
							return injected
						}
						writeSpec := func(out forms.SnapshotOutput, spec forms.FormSpec) error {
							if err := os.MkdirAll(filepath.Dir(out.Path), 0o755); err != nil {
								return err
							}
							body, err := forms.MarshalSnapshot(out.Format, spec)
							if err != nil {
								return err
							}
							return write(out.Path, body, 0o644)
						}
						var created, updated, skipped []string
						var writeErr error
						cmd := migrationCommand(t)
						if err := a.withMigrationAdmission(cmd, cfg, func() {
							created, updated, skipped, writeErr = a.writeUserFormSidecarMigrationWithWriters(cmd.Context(), mode, items, true, write, writeSpec)
						}); err != nil {
							t.Fatal(err)
						}
						if a.activeLeases != nil {
							t.Fatal("admission leaked")
						}
						after, err := os.ReadFile(filepath.Join(a.cwd, config.FileName))
						if err != nil {
							t.Fatal(err)
						}
						if fault != "success" {
							if !errors.Is(writeErr, injected) || calls != 1 || created != nil || updated != nil || skipped != nil {
								t.Fatal("failure published success bookkeeping", writeErr, calls, created, updated, skipped)
							}
							if !bytes.Equal(after, original) {
								t.Fatal("failed write switched config")
							}
							if !existed {
								migrationNoOutputs(t, items)
								return
							}
						} else {
							if writeErr != nil || calls != 0 || len(skipped) != 0 {
								t.Fatal(writeErr, calls, skipped)
							}
							wantCreated, wantUpdated := 4, 0
							if existed {
								wantCreated, wantUpdated = 0, 4
							}
							if mode == "frm" {
								wantUpdated++
							}
							if len(created) != wantCreated || len(updated) != wantUpdated {
								t.Fatal("wrong success bookkeeping", created, updated)
							}
							loaded, err := config.Load(a.cwd)
							if err != nil || loaded.UserForm.CodeSource != "sidecar" {
								t.Fatal(err, loaded.UserForm.CodeSource)
							}
							if mode == "sidecar" && !bytes.Equal(after, original) {
								t.Fatal("repair rewrote config")
							}
						}
						for _, item := range items {
							for _, path := range []string{item.CodePath, item.SpecPath} {
								body, err := os.ReadFile(path)
								if err != nil {
									t.Fatal(err)
								}
								if fault != "success" && !bytes.Equal(body, oldBody) {
									t.Fatalf("original bytes not restored: %s: %q", path, body)
								}
								if fault == "success" {
									want := []byte(item.Code + "\n")
									if path == item.SpecPath {
										want, err = forms.MarshalSnapshot("yaml", item.Spec)
										if err != nil {
											t.Fatal(err)
										}
									}
									if !bytes.Equal(body, want) {
										t.Fatal("normal write changed", path)
									}
								}
								if existed {
									info, err := os.Stat(path)
									if err != nil || info.Mode() != oldModes[path] {
										t.Fatal("original mode changed", path, err)
									}
								}
							}
						}
					})
				}
			}
		}
	}
}
