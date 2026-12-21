package cli

import (
	"bytes"
	"context"
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

type outcomeFault struct {
	*os.File
	stage             string
	primary, recovery error
	writes, syncs     int
}

func (f *outcomeFault) ReadAt(body []byte, offset int64) (int, error) {
	if f.stage == "read-failed" {
		return 0, f.primary
	}
	return f.File.ReadAt(body, offset)
}

func (f *outcomeFault) Truncate(size int64) error {
	if f.stage == "padded" && f.writes == 1 {
		return f.primary
	}
	return f.File.Truncate(size)
}

func (f *outcomeFault) Sync() error {
	f.syncs++
	if f.syncs == 1 && f.stage != "close-reopen" {
		return f.primary
	}
	if f.stage == "restored-sync" {
		return f.recovery
	}
	return f.File.Sync()
}
func (f *outcomeFault) WriteAt(b []byte, off int64) (int, error) {
	f.writes++
	if f.writes == 2 {
		switch f.stage {
		case "retained", "replaced", "padded":
			return 0, f.recovery
		case "other":
			n, e := f.File.WriteAt(append(bytes.Clone(b), []byte("\n# unrelated change\n")...), off)
			return min(n, len(b)), errors.Join(e, f.recovery)
		case "mixed":
			i := bytes.Index(b, []byte("code_source = \"frm\""))
			if i < 0 {
				return 0, errors.New("missing scalar")
			}
			n, e := f.File.WriteAt(b[:i+len("code_source = \"f")], off)
			return n, errors.Join(e, f.recovery)
		}
	}
	return f.File.WriteAt(b, off)
}

func (f *outcomeFault) Close() error {
	e := f.File.Close()
	if e == nil && f.stage == "close-reopen" {
		return f.primary
	}
	if e == nil && f.stage == "replaced" {
		// Same original bytes at a different file identity must not authorize undo.
		path := f.Name()
		if e = os.Rename(path, path+".old"); e == nil {
			e = os.Rename(path+".replacement", path)
		}
	}
	return e
}

func TestMigrationConfigOutcome(t *testing.T) {
	for _, stage := range []string{"retained", "mixed", "other", "replaced", "restored", "restored-sync", "padded", "open-failed", "read-failed", "close-reopen"} {
		t.Run(stage, func(t *testing.T) {
			a, cfg, before, items := migrationFixture(t, "frm")
			p := filepath.Join(a.cwd, config.FileName)
			if stage == "padded" {
				before = bytes.Replace(before, []byte("code_source = \"frm\""), []byte("code_source = \"frm\" # a long private comment removed by rendering"), 1)
				migrationWrite(t, p, before)
				if len(config.WithSidecarCodeSource(before)) >= len(before) {
					t.Fatal("padding fixture did not shrink")
				}
			}
			if stage == "replaced" {
				migrationWrite(t, p+".replacement", before)
			}
			old := []byte("pre-existing code")
			migrationWrite(t, items[0].CodePath, old)
			f := &outcomeFault{stage: stage, primary: errors.New("injected sync failure"), recovery: errors.New("injected recovery failure")}
			generated := map[string][]byte{}
			opens := 0
			change := func(ctx context.Context, path string) error {
				for _, it := range items {
					for _, name := range []string{it.CodePath, it.SpecPath} {
						body, e := os.ReadFile(name)
						if e != nil {
							t.Fatal(e)
						}
						generated[name] = body
					}
				}
				return switchMigrationConfigWithOpen(ctx, path, func(name string) (migrationConfigFile, error) {
					opens++
					if stage == "close-reopen" && opens > 1 {
						return nil, f.recovery
					}
					if stage == "open-failed" {
						return nil, f.primary
					}
					file, e := os.OpenFile(name, os.O_RDWR, 0)
					f.File = file
					return f, e
				})
			}
			var failure error
			cmd := migrationCommand(t)
			if e := a.withMigrationAdmission(cmd, cfg, func() {
				_, _, _, failure = a.writeUserFormSidecarMigrationWithConfig(cmd.Context(), "frm", items, true, os.WriteFile, forms.WriteSnapshot, change)
			}); e != nil {
				t.Fatal(e)
			}
			if !errors.Is(failure, f.primary) || (stage != "restored" && stage != "open-failed" && stage != "read-failed" && !errors.Is(failure, f.recovery)) {
				t.Fatal("missing cause", failure)
			}
			got, e := os.ReadFile(p)
			if e != nil {
				t.Fatal(e)
			}
			restored := stage == "restored" || stage == "restored-sync"
			after := config.WithSidecarCodeSource(before)
			if (stage == "retained" || stage == "close-reopen") != bytes.Equal(got, after) || (restored || stage == "replaced" || stage == "open-failed" || stage == "read-failed") != bytes.Equal(got, before) {
				t.Fatal("wrong fixture state")
			}
			var observed *migrationConfigFailure
			if stage != "open-failed" && stage != "read-failed" {
				if !errors.As(failure, &observed) {
					t.Fatal("missing typed observation", failure)
				}
				want := migrationUnknown
				if restored {
					want = migrationOriginal
				} else if stage == "retained" || stage == "padded" || stage == "close-reopen" {
					want = migrationSidecar
				}
				if observed.observed != want {
					t.Fatal("wrong typed observation", observed.observed, want)
				}
			}
			kept := 0
			for name, body := range generated {
				current, e := os.ReadFile(name)
				if e == nil && bytes.Equal(current, body) {
					kept++
				}
				if restored {
					if name == items[0].CodePath {
						if e != nil || !bytes.Equal(current, old) {
							t.Fatal("old code lost")
						}
					} else if !errors.Is(e, os.ErrNotExist) {
						t.Fatal("unexpected output", name)
					}
				}
			}
			t.Logf("original=%v sidecar=%v kept=%d/%d error=%v", bytes.Equal(got, before), bytes.Equal(got, after), kept, len(generated), failure)
			if !restored {
				if kept != len(generated) || !strings.Contains(failure.Error(), "manual recovery") {
					t.Fatal("unverified rollback or missing recovery guidance")
				}
				if (stage == "retained" || stage == "padded" || stage == "close-reopen") != strings.Contains(failure.Error(), "sidecar observed") {
					t.Fatal("wrong observed state")
				}
			}
		})
	}
}
