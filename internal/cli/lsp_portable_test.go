package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"os"
	"os/exec"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/lspserver"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestLSPPortableStartupNeverAcquiresOrPublishes(t *testing.T) {
	for _, state := range []string{"missing", "empty", "stale", "current"} {
		for _, mode := range []string{"--check", "--stdio"} {
			t.Run(state+mode, func(t *testing.T) {
				t.Setenv("XLFLOW_WSL", "0")
				dir := filepath.Join(t.TempDir(), "cache")
				if state != "missing" {
					if err := os.Mkdir(dir, 0700); err != nil {
						t.Fatal(err)
					}
				}
				if state == "current" {
					writeLSPCheckTypeDB(t, dir)
				}
				if state == "stale" {
					if err := os.WriteFile(filepath.Join(dir, "manifest.json"), []byte(`{"schema_version":0}`), 0600); err != nil {
						t.Fatal(err)
					}
				}
				t.Setenv(typedb.EnvDir, dir)
				before := portableCacheSnapshot(t, dir)
				var stdout, stderr bytes.Buffer
				a := &app{cwd: t.TempDir(), stdout: &stdout, stderr: &stderr,
					lspBootstrap: func() { t.Fatal("portable startup entered native acquisition") },
					lspRunStdio: func(opts lspserver.Options) error {
						if !opts.PortableOnly || opts.BeforeStart == nil {
							t.Fatal("stdio lost startup policy")
						}
						opts.BeforeStart()
						return lspserver.Check(opts) // transport fake: never start a Windows production server.
					},
				}
				root := a.rootCommand()
				root.SetArgs([]string{"--json", "lsp", mode, "--portable-only"})
				if err := root.Execute(); err != nil {
					t.Fatal(err)
				}
				if !reflect.DeepEqual(before, portableCacheSnapshot(t, dir)) {
					t.Fatal("portable startup published cache files")
				}
				if !strings.Contains(stderr.String(), "portable-only") {
					t.Fatalf("missing partial capability warning: %s", &stderr)
				}
				if mode == "--check" {
					var result map[string]any
					if err := json.Unmarshal(stdout.Bytes(), &result); err != nil {
						t.Fatal(err)
					}
					if result["diagnostics"].(map[string]any)["type_database"] != "embedded-only" || result["type_db"] != nil {
						t.Fatalf("cache health presented as used metadata: %s", &stdout)
					}
				}
			})
		}
	}
}

func portableCacheSnapshot(t *testing.T, dir string) map[string]string {
	t.Helper()
	result := map[string]string{}
	err := filepath.WalkDir(dir, func(path string, entry os.DirEntry, err error) error {
		if os.IsNotExist(err) {
			return nil
		}
		if err != nil {
			return err
		}
		if entry.IsDir() {
			result[path] = "directory"
			return nil
		}
		body, err := os.ReadFile(path)
		result[path] = string(body)
		return err
	})
	if err != nil {
		t.Fatal(err)
	}
	return result
}

func TestLSPPortableWSLConflictDoesNotProbe(t *testing.T) {
	for _, platform := range []string{"windows", "linux", "darwin"} {
		for _, tc := range []struct {
			env    string
			flags  []string
			reject bool
		}{
			{"0", nil, false}, {"1", nil, true}, {"0", []string{"--wsl"}, true}, {"1", []string{"--wsl=false"}, false}, {"invalid", nil, true},
		} {
			t.Run(platform+tc.env+strings.Join(tc.flags, ""), func(t *testing.T) {
				t.Cleanup(stubWSLDelegationGlobals(t))
				hostOS = func() string { return platform }
				isWSL = func() bool { t.Fatal("portable startup probed WSL"); return false }
				checkWSLInterop = func() error { t.Fatal("portable startup probed interop"); return nil }
				resolveWindowsExecutable = func(context.Context) (string, string, error) { t.Fatal("Windows executable probe"); return "", "", nil }
				translateWSLPath = func(context.Context, string) (string, error) { t.Fatal("WSL path probe"); return "", nil }
				translateWSLArgs = func(context.Context, []string) ([]string, error) { t.Fatal("WSL args probe"); return nil, nil }
				newDelegatedCommand = func(context.Context, string, ...string) *exec.Cmd { t.Fatal("delegated spawn"); return nil }
				t.Setenv("XLFLOW_WSL", tc.env)
				var stdout, stderr bytes.Buffer
				a := &app{cwd: t.TempDir(), stdout: &stdout, stderr: &stderr, lspBootstrap: func() { t.Fatal("native bootstrap") }}
				root := a.rootCommand()
				root.SetArgs(append([]string{"--json", "lsp", "--check", "--portable-only"}, tc.flags...))
				err := root.Execute()
				if (err != nil) != tc.reject {
					t.Fatalf("reject=%t err=%v output=%s", tc.reject, err, &stdout)
				}
			})
		}
	}
}

func TestLSPDefaultRetainsBootstrapForBothModes(t *testing.T) {
	for _, mode := range []string{"--check", "--stdio"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("XLFLOW_WSL", "0")
			t.Setenv(typedb.EnvDir, t.TempDir())
			var stdout, stderr bytes.Buffer
			calls := 0
			a := &app{cwd: t.TempDir(), stdout: &stdout, stderr: &stderr, lspBootstrap: func() { calls++ }, lspRunStdio: func(opts lspserver.Options) error {
				if opts.PortableOnly {
					t.Fatal("default unexpectedly portable")
				}
				opts.BeforeStart()
				return nil
			}}
			root := a.rootCommand()
			root.SetArgs([]string{"--json", "lsp", mode})
			if err := root.Execute(); err != nil {
				t.Fatal(err)
			}
			if calls != 1 {
				t.Fatalf("bootstrap calls=%d", calls)
			}
		})
	}
}
