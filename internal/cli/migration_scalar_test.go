package cli

import (
	"bytes"
	"context"
	"errors"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

type scalarFaultState struct {
	stage                                   string
	before                                  []byte
	cancel                                  context.CancelFunc
	writes, truncates, syncs, closes, opens int
	fault, recovery                         error
}

type scalarFaultFile struct {
	*os.File
	state *scalarFaultState
}

func (f *scalarFaultFile) WriteAt(body []byte, offset int64) (int, error) {
	s := f.state
	s.writes++
	if s.writes > 1 {
		if s.stage == "restore-write" {
			return 0, s.recovery
		}
		return f.File.WriteAt(body, offset)
	}
	switch s.stage {
	case "before":
		return 0, s.fault
	case "invalid-count":
		return -1, s.fault
	case "unknown-error", "unknown-success":
		if _, err := f.File.WriteAt([]byte("UNKNOWN"), offset); err != nil {
			return 0, err
		}
		if s.stage == "unknown-success" {
			return len(body), nil
		}
		return 0, s.fault
	case "partial", "short", "restore-write", "restore-truncate", "restore-sync", "restore-close":
		i := 0
		for i < len(body) && i < len(s.before) && body[i] == s.before[i] {
			i++
		}
		n, err := f.File.WriteAt(body[:i+1], offset)
		if err != nil {
			return n, err
		}
		if s.stage == "short" {
			return n, nil
		}
		return n, s.fault
	case "full-error":
		n, err := f.File.WriteAt(body, offset)
		if err != nil {
			return n, err
		}
		return n, s.fault
	case "cancel-during":
		s.cancel()
	}
	return f.File.WriteAt(body, offset)
}

func (f *scalarFaultFile) Truncate(size int64) error {
	s := f.state
	s.truncates++
	if s.stage == "restore-truncate" && s.writes > 1 {
		return s.recovery
	}
	if s.stage == "truncate-before" && s.truncates == 1 {
		return s.fault
	}
	err := f.File.Truncate(size)
	if err == nil && s.stage == "truncate-after" && s.truncates == 1 {
		return s.fault
	}
	return err
}

func (f *scalarFaultFile) Sync() error {
	s := f.state
	s.syncs++
	if s.stage == "restore-sync" && s.writes > 1 {
		return s.recovery
	}
	if s.stage == "sync" && s.syncs == 1 {
		return s.fault
	}
	return f.File.Sync()
}

func (f *scalarFaultFile) Close() error {
	s := f.state
	s.closes++
	err := f.File.Close()
	if err == nil && s.stage == "close" && s.closes == 1 {
		return s.fault
	}
	if err == nil && s.stage == "restore-close" && s.writes > 1 {
		return s.recovery
	}
	return err
}

func scalarFaultOpen(state *scalarFaultState) func(string) (migrationConfigFile, error) {
	return func(path string) (migrationConfigFile, error) {
		state.opens++
		f, err := os.OpenFile(path, os.O_RDWR, 0)
		if err != nil {
			return nil, err
		}
		return &scalarFaultFile{File: f, state: state}, nil
	}
}

func TestMigrationScalarVerifiedRecovery(t *testing.T) {
	for _, stage := range []string{"success", "cancel-before", "cancel-during", "before", "partial", "full-error", "short", "invalid-count", "truncate-before", "truncate-after", "sync", "close", "unknown-error", "unknown-success", "restore-write", "restore-truncate", "restore-sync", "restore-close"} {
		t.Run(stage, func(t *testing.T) {
			root := t.TempDir()
			path := filepath.Join(root, config.FileName)
			before := []byte("# private authored configuration\r\n[userform]\r\ncode_source = \"frm\"\r\n[unrelated]\r\nvalue = 0\r\n")
			if err := os.WriteFile(path, before, 0o600); err != nil {
				t.Fatal(err)
			}
			info, err := os.Stat(path)
			if err != nil {
				t.Fatal(err)
			}
			ctx, cancel := context.WithCancel(t.Context())
			defer cancel()
			state := &scalarFaultState{stage: stage, before: before, cancel: cancel, fault: errors.New("scalar operation fault"), recovery: errors.New("scalar recovery fault")}
			if stage == "cancel-before" {
				cancel()
			}
			err = switchMigrationConfigWithOpen(ctx, path, scalarFaultOpen(state))
			got, e := os.ReadFile(path)
			if e != nil {
				t.Fatal(e)
			}
			after, e := os.Stat(path)
			if e != nil || !os.SameFile(info, after) || after.Mode() != info.Mode() {
				t.Fatal("identity/mode changed", e)
			}
			switch {
			case stage == "success" || stage == "cancel-during":
				if err != nil || !bytes.Equal(got, config.WithSidecarCodeSource(before)) || state.writes != 1 {
					t.Fatal(err, state.writes, string(got))
				}
			case stage == "cancel-before":
				if !errors.Is(err, context.Canceled) || state.writes != 0 || !bytes.Equal(got, before) {
					t.Fatal(err, state.writes)
				}
			case strings.HasPrefix(stage, "unknown"):
				if err == nil || !strings.Contains(err.Error(), "unknown contents") || !bytes.HasPrefix(got, []byte("UNKNOWN")) || state.writes != 1 {
					t.Fatal("unknown state overwritten", err, state.writes)
				}
			case strings.HasPrefix(stage, "restore-"):
				if !errors.Is(err, state.fault) || !errors.Is(err, state.recovery) || !strings.Contains(err.Error(), "rollback failed") {
					t.Fatal("lost cause/restoration failure", err)
				}
			case stage == "invalid-count":
				if !errors.Is(err, state.fault) || !strings.Contains(err.Error(), "rollback") || !bytes.Equal(got, before) {
					t.Fatal(err)
				}
			default:
				if stage == "short" {
					if !errors.Is(err, io.ErrShortWrite) {
						t.Fatal(err)
					}
				} else if !errors.Is(err, state.fault) {
					t.Fatal(err)
				}
				if !bytes.Equal(got, before) {
					t.Fatal("original config not restored", string(got))
				}
				if stage == "before" && state.writes != 1 {
					t.Fatal("unnecessary restoration write", state.writes)
				}
				if stage == "close" && state.opens != 2 {
					t.Fatal("close failure did not verify reopened generation", state.opens)
				}
			}
		})
	}
}

func TestMigrationScalarArtifactCommitBoundary(t *testing.T) {
	for _, stage := range []string{"partial", "sync", "close", "restore-write", "success", "repair", "cancel-during"} {
		t.Run(stage, func(t *testing.T) {
			mode := "frm"
			if stage == "repair" {
				mode = "sidecar"
			}
			a, cfg, before, items := migrationFixture(t, mode)
			ctx, cancel := context.WithCancel(t.Context())
			defer cancel()
			state := &scalarFaultState{stage: stage, before: before, cancel: cancel, fault: errors.New("config fault"), recovery: errors.New("restore fault")}
			calls := 0
			configWrite := func(ctx context.Context, path string) error {
				calls++
				return switchMigrationConfigWithOpen(ctx, path, scalarFaultOpen(state))
			}
			var err error
			cmd := migrationCommand(t)
			cmd.SetContext(ctx)
			if admission := a.withMigrationAdmission(cmd, cfg, func() {
				_, _, _, err = a.writeUserFormSidecarMigrationWithConfig(ctx, mode, items, true, os.WriteFile, forms.WriteSnapshot, configWrite)
			}); admission != nil {
				t.Fatal(admission)
			}
			got, e := os.ReadFile(filepath.Join(a.cwd, config.FileName))
			if e != nil {
				t.Fatal(e)
			}
			if stage == "success" || stage == "repair" || stage == "cancel-during" {
				if err != nil {
					t.Fatal(err)
				}
				if stage == "repair" && (calls != 0 || !bytes.Equal(got, before)) {
					t.Fatal("repair changed config")
				}
				for _, item := range items {
					for _, path := range []string{item.CodePath, item.SpecPath} {
						if _, e := os.Stat(path); e != nil {
							t.Fatal("committed artifact rolled back", e)
						}
					}
				}
			} else {
				if !errors.Is(err, state.fault) {
					t.Fatal(err)
				}
				if stage == "restore-write" {
					if !strings.Contains(err.Error(), "configuration state unknown") {
						t.Fatal(err)
					}
					for _, item := range items {
						for _, path := range []string{item.CodePath, item.SpecPath} {
							if _, e := os.Stat(path); e != nil {
								t.Fatal("unknown state lost artifacts", e)
							}
						}
					}
				} else {
					migrationNoOutputs(t, items)
				}
				if stage != "restore-write" && !bytes.Equal(got, before) {
					t.Fatal("failed config not restored")
				}
				if stage == "restore-write" && !errors.Is(err, state.recovery) {
					t.Fatal("restoration failure lost", err)
				}
			}
		})
	}
}

func TestMigrationScalarRejectsDirectory(t *testing.T) {
	if err := switchMigrationConfig(t.Context(), t.TempDir()); err == nil {
		t.Fatal("accepted nonregular config")
	}
}

func TestMigrationScalarShrinkingRecovery(t *testing.T) {
	for _, stage := range []string{"success", "truncate-before", "truncate-after", "sync", "close"} {
		t.Run(stage, func(t *testing.T) {
			path := filepath.Join(t.TempDir(), config.FileName)
			before := []byte("[userform]\ncode_source = \"frm\" # previous scalar comment makes the original longer\n")
			if err := os.WriteFile(path, before, 0o600); err != nil {
				t.Fatal(err)
			}
			state := &scalarFaultState{stage: stage, before: before, fault: errors.New("shrink fault")}
			err := switchMigrationConfigWithOpen(t.Context(), path, scalarFaultOpen(state))
			got, e := os.ReadFile(path)
			if e != nil {
				t.Fatal(e)
			}
			if stage == "success" {
				if err != nil || !bytes.Equal(got, config.WithSidecarCodeSource(before)) {
					t.Fatal(err)
				}
			} else if !errors.Is(err, state.fault) || !bytes.Equal(got, before) {
				t.Fatal("shrinking restoration failed", err)
			}
		})
	}
}
