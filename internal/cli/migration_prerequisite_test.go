package cli

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"syscall"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/excel"
	"github.com/harumiWeb/xlflow/internal/output"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

func TestMigrationConfigPrerequisitesBeforeCapture(t *testing.T) {
	// Model the supported Excel host with a synthetic Designer. Native Darwin
	// command refusal is covered independently by the execution guard tests.
	useWindowsExcelHostForTest(t)
	for _, mode := range []string{"frm", "sidecar"} {
		for _, linked := range []bool{false, true} {
			for _, overwrite := range []bool{false, true} {
				for _, jsonOutput := range []bool{false, true} {
					t.Run(fmt.Sprintf("%s/link=%t/overwrite=%t/json=%t", mode, linked, overwrite, jsonOutput), func(t *testing.T) {
						a, _, before, items := migrationFixture(t, mode)
						path := filepath.Join(a.cwd, config.FileName)
						target := path
						if linked {
							target = filepath.Join(a.cwd, "config-target.toml")
							if err := os.Rename(path, target); err != nil {
								t.Fatal(err)
							}
							if err := os.Symlink(target, path); err != nil {
								if runtime.GOOS == "windows" && (os.IsPermission(err) || errors.Is(err, syscall.Errno(1314))) {
									t.Skipf("owned config symlink requires unavailable Windows privilege: %v", err)
								}
								t.Fatal(err)
							}
						}
						info, err := os.Stat(target)
						if err != nil {
							t.Fatal(err)
						}
						old := map[string][]byte{}
						oldInfo := map[string]os.FileInfo{}
						if overwrite {
							for _, item := range items {
								for _, name := range []string{item.CodePath, item.SpecPath} {
									old[name] = []byte("private existing output")
									migrationWrite(t, name, old[name])
									oldInfo[name], err = os.Stat(name)
									if err != nil {
										t.Fatal(err)
									}
								}
							}
						}
						var stdout, stderr bytes.Buffer
						a.stdout, a.stderr = &stdout, &stderr
						root := a.rootCommand()
						parent, _, err := root.Find([]string{"form", "migrate"})
						if err != nil {
							t.Fatal(err)
						}
						previous, _, err := root.Find([]string{"form", "migrate", "sidecar"})
						if err != nil {
							t.Fatal(err)
						}
						parent.RemoveCommand(previous)
						captures := 0
						leaf := a.formMigrateSidecarCommandWithInspect(func(_ config.Config, name string, _ bool, _ excel.CommandOptions) (forms.FormSpec, error) {
							captures++
							if len(a.migrationSources) == 0 || a.activeLeases == nil {
								t.Fatal("capture outside existing admission")
							}
							return fakeMigrationDesigner(name)
						})
						parent.AddCommand(leaf)
						a.wrapCoordinatedLeaves(leaf, false)
						args := []string{"form", "migrate", "sidecar"}
						if overwrite {
							args = append(args, "--overwrite")
						}
						if jsonOutput {
							args = append([]string{"--json"}, args...)
						}
						a.rawArgs = args
						root.SetArgs(args)
						err = root.Execute()
						refused := linked && mode == "frm"
						if refused {
							var exit *output.ExitError
							if !errors.As(err, &exit) || exit.Code != output.ExitEnvironment || captures != 0 {
								t.Fatalf("prerequisite not refused before capture: captures=%d error=%v", captures, err)
							}
							text := stdout.String() + stderr.String()
							if !strings.Contains(text, "regular non-symlink") || strings.Contains(text, "generated files retained") {
								t.Fatal("pre-generation refusal confused with uncertain switch", text)
							}
							for _, item := range items {
								for _, name := range []string{item.CodePath, item.SpecPath} {
									body, e := os.ReadFile(name)
									if !overwrite {
										if !os.IsNotExist(e) {
											t.Fatal("created output before refusal", name, e)
										}
									} else {
										current, statErr := os.Stat(name)
										if e != nil || statErr != nil || !bytes.Equal(body, old[name]) || !os.SameFile(oldInfo[name], current) || current.Mode() != oldInfo[name].Mode() {
											t.Fatal("overwritten output before refusal", name, e, statErr)
										}
									}
								}
							}
						} else if err != nil || captures != len(items) {
							t.Fatal("regular migration or artifact-only repair refused", captures, err)
						}
						if jsonOutput {
							var env output.Envelope
							if e := json.Unmarshal(stdout.Bytes(), &env); e != nil {
								t.Fatal(e, stdout.String())
							}
							if refused && (env.Status != output.StatusFailed || env.Error == nil || env.Error.Code != "form_migrate_failed") || !refused && env.Status != output.StatusOK {
								t.Fatal("wrong CLI outcome", env)
							}
						}
						body, e := os.ReadFile(target)
						current, statErr := os.Stat(target)
						want := before
						if !refused && mode == "frm" {
							want = config.WithSidecarCodeSource(before)
						}
						if e != nil || statErr != nil || !bytes.Equal(body, want) || !os.SameFile(info, current) || info.Mode() != current.Mode() {
							t.Fatal("config target changed unexpectedly", e, statErr)
						}
						if len(a.migrationSources) != 0 || a.activeLeases != nil {
							t.Fatal("terminal result retained admission")
						}
					})
				}
			}
		}
	}
}

func TestMigrationConfigPrerequisiteRecheckedAfterCapture(t *testing.T) {
	for _, mode := range []string{"frm", "sidecar"} {
		for _, overwrite := range []bool{false, true} {
			t.Run(fmt.Sprintf("%s/overwrite=%t", mode, overwrite), func(t *testing.T) {
				// migrationFixture has already captured synthetic Designer specs.
				// Only this fixture is changed, sequentially before the commit call.
				a, cfg, before, items := migrationFixture(t, mode)
				path := filepath.Join(a.cwd, config.FileName)
				target := path + ".target"
				if err := os.Rename(path, target); err != nil {
					t.Fatal(err)
				}
				if err := os.Symlink(target, path); err != nil {
					if runtime.GOOS == "windows" && (os.IsPermission(err) || errors.Is(err, syscall.Errno(1314))) {
						t.Skipf("owned config symlink requires unavailable Windows privilege: %v", err)
					}
					t.Fatal(err)
				}
				if overwrite {
					for _, item := range items {
						for _, name := range []string{item.CodePath, item.SpecPath} {
							migrationWrite(t, name, []byte("original output"))
						}
					}
				}
				cmd := migrationCommand(t)
				var failure error
				if err := a.withMigrationAdmission(cmd, cfg, func() {
					_, _, _, failure = a.commitPreparedSidecarsLocked(cmd, before, cfg, "", items, overwrite)
				}); err != nil {
					t.Fatal(err)
				}
				if mode == "frm" {
					if failure == nil || !strings.Contains(failure.Error(), "regular non-symlink") {
						t.Fatal("missing generation-time prerequisite", failure)
					}
					for _, item := range items {
						for _, name := range []string{item.CodePath, item.SpecPath} {
							body, err := os.ReadFile(name)
							if overwrite && (err != nil || string(body) != "original output") || !overwrite && !os.IsNotExist(err) {
								t.Fatal("artifact changed before prerequisite refusal", name, err)
							}
						}
					}
				} else if failure != nil {
					t.Fatal("non-writing repair gained a config prerequisite", failure)
				}
				body, err := os.ReadFile(target)
				if err != nil || !bytes.Equal(body, before) {
					t.Fatal("fixture config target changed", err)
				}
			})
		}
	}
}

type migrationPrerequisiteFault struct {
	*os.File
	statInfo              os.FileInfo
	statError, closeError error
	closes                int
}

func (f *migrationPrerequisiteFault) Stat() (os.FileInfo, error) {
	return f.statInfo, f.statError
}

func (f *migrationPrerequisiteFault) Close() error {
	f.closes++
	return errors.Join(f.File.Close(), f.closeError)
}

func TestMigrationConfigOpeningPrerequisite(t *testing.T) {
	for _, fault := range []string{"open-denied", "stat-error", "other-identity", "stat-and-close-error", "regular"} {
		t.Run(fault, func(t *testing.T) {
			root := t.TempDir()
			path := filepath.Join(root, config.FileName)
			before := []byte("[userform]\ncode_source = \"frm\"\n")
			migrationWrite(t, path, before)
			info, err := os.Stat(path)
			if err != nil {
				t.Fatal(err)
			}
			statError, closeError := errors.New("private stat failure"), errors.New("private close failure")
			f := &migrationPrerequisiteFault{statInfo: info}
			handle, _, failure := openMigrationConfig(path, func(name string) (migrationConfigFile, error) {
				if fault == "open-denied" {
					return nil, os.ErrPermission
				}
				f.File, err = os.OpenFile(name, os.O_RDWR, 0)
				if err != nil {
					t.Fatal(err)
				}
				if fault == "other-identity" {
					other := filepath.Join(root, "other.toml")
					migrationWrite(t, other, before)
					f.statInfo, err = os.Stat(other)
					if err != nil {
						t.Fatal(err)
					}
				}
				if fault == "stat-error" || fault == "stat-and-close-error" {
					f.statInfo, f.statError = nil, statError
				}
				if fault == "stat-and-close-error" {
					f.closeError = closeError
				}
				return f, nil
			})
			if fault == "regular" {
				if failure != nil || handle == nil {
					t.Fatal(failure)
				}
				if err := handle.Close(); err != nil {
					t.Fatal(err)
				}
			} else if failure == nil || handle != nil {
				t.Fatal("unverified open admitted", failure)
			}
			if fault == "open-denied" {
				if !errors.Is(failure, os.ErrPermission) || f.closes != 0 {
					t.Fatal("lost opening cause", failure, f.closes)
				}
			} else if f.closes != 1 {
				t.Fatal("wrong descriptor cleanup", f.closes)
			}
			if (fault == "stat-error" || fault == "stat-and-close-error") && !errors.Is(failure, statError) || fault == "stat-and-close-error" && !errors.Is(failure, closeError) {
				t.Fatal("lost prerequisite cleanup cause", failure)
			}
			body, err := os.ReadFile(path)
			current, statErr := os.Stat(path)
			if err != nil || statErr != nil || !bytes.Equal(body, before) || !os.SameFile(info, current) || current.Mode() != info.Mode() {
				t.Fatal("opening prerequisite mutated config", err, statErr)
			}
		})
	}
}
