package cli

import (
	"bytes"
	"context"
	"errors"
	"os"
	"path/filepath"
	"runtime"
	"testing"

	"github.com/spf13/cobra"
)

func TestSavedReferencesPublicationStatFailureOwnership(t *testing.T) {
	kinds := []string{"owned", "other-file", "missing"}
	if runtime.GOOS == "linux" {
		kinds = append(kinds, "link")
	}
	for _, kind := range kinds {
		t.Run(kind, func(t *testing.T) {
			dir := t.TempDir()
			path := filepath.Join(dir, "xlflow.toml")
			original := []byte("original")
			if err := os.WriteFile(path, original, 0600); err != nil {
				t.Fatal(err)
			}
			info, err := os.Stat(path)
			if err != nil {
				t.Fatal(err)
			}
			cmd := &cobra.Command{}
			cmd.SetContext(context.Background())
			if unsupported := checkReferenceFileWrites(); unsupported != nil {
				if err := publishReferenceConfig(cmd, path, original, []byte("updated"), info); !errors.Is(err, unsupported) {
					t.Fatal(err)
				}
				return // An asserted refusal, not a skipped publication test.
			}
			_, security, err := readReferenceConfig(path, info, readReferenceFile)
			if err != nil {
				t.Fatal(err)
			}
			var sibling, moved string
			failure := errors.New("fixture publication Stat failure")
			err = publishReferenceConfigWithPublicationStat(cmd, path, original, []byte("confidential updated"), info, security, readReferenceFile, func(f *os.File) (os.FileInfo, error) {
				created, err := f.Stat()
				if err != nil || created.Size() != 0 {
					t.Fatalf("body preceded publication Stat: %v", err)
				}
				sibling = f.Name()
				if err := f.Close(); err != nil {
					t.Fatal(err)
				}
				if kind != "owned" {
					moved = sibling + ".moved"
					if err := os.Rename(sibling, moved); err != nil {
						t.Fatal(err)
					}
					switch kind {
					case "other-file":
						if err := os.WriteFile(sibling, []byte("other fixture"), 0600); err != nil {
							t.Fatal(err)
						}
					case "link":
						if err := os.Symlink(path, sibling); err != nil {
							t.Fatal(err)
						}
					}
				}
				return nil, failure
			})
			if !errors.Is(err, failure) {
				t.Fatalf("wrong failure: %v", err)
			}
			body, err := os.ReadFile(path)
			if err != nil || !bytes.Equal(body, original) {
				t.Fatal("original modified", err)
			}
			current, err := os.Stat(path)
			if err != nil || !os.SameFile(info, current) || info.Mode() != current.Mode() {
				t.Fatal("original identity/mode changed", err)
			}
			_, after, err := readReferenceConfig(path, info, readReferenceFile)
			if err != nil || !security.equal(after) {
				t.Fatal("original security changed", err)
			}
			if kind == "owned" || kind == "missing" {
				if _, err := os.Lstat(sibling); !os.IsNotExist(err) {
					t.Fatal("owned empty sibling was not removed", err)
				}
			} else if kind == "other-file" {
				body, err := os.ReadFile(sibling)
				if err != nil || string(body) != "other fixture" {
					t.Fatal("replacement file removed", err)
				}
			} else if target, err := os.Readlink(sibling); err != nil || target != path {
				t.Fatal("replacement link removed", err)
			}
			if moved != "" {
				body, err := os.ReadFile(moved)
				if err != nil || len(body) != 0 {
					t.Fatal("moved empty fixture modified", err)
				}
			}
		})
	}
}

func TestSavedReferencesPublicationPreservesOrdinaryModes(t *testing.T) {
	for _, mode := range []os.FileMode{0600, 0644} {
		path := filepath.Join(t.TempDir(), "xlflow.toml")
		if err := os.WriteFile(path, []byte("original"), mode); err != nil {
			t.Fatal(err)
		}
		if err := os.Chmod(path, mode); err != nil {
			t.Fatal(err)
		}
		info, err := os.Stat(path)
		if err != nil {
			t.Fatal(err)
		}
		cmd := &cobra.Command{}
		cmd.SetContext(context.Background())
		err = publishReferenceConfig(cmd, path, []byte("original"), []byte("updated"), info)
		if unsupported := checkReferenceFileWrites(); unsupported != nil {
			if !errors.Is(err, unsupported) {
				t.Fatal(err)
			}
			continue
		}
		if err != nil {
			t.Fatal(err)
		}
		current, err := os.Stat(path)
		if err != nil || info.Mode() != current.Mode() {
			t.Fatal("ordinary mode changed", err)
		}
		body, err := os.ReadFile(path)
		if err != nil || string(body) != "updated" {
			t.Fatal("ordinary publication failed", err)
		}
	}
}

func TestSavedReferencesFinalFailureCleanupOwnership(t *testing.T) {
	for _, replace := range []bool{false, true} {
		path := filepath.Join(t.TempDir(), "xlflow.toml")
		if err := os.WriteFile(path, []byte("original"), 0600); err != nil {
			t.Fatal(err)
		}
		info, err := os.Stat(path)
		if err != nil {
			t.Fatal(err)
		}
		cmd := &cobra.Command{}
		cmd.SetContext(context.Background())
		failure := errors.New("fixture final read failure")
		var sibling, moved string
		err = publishReferenceConfigWithRead(cmd, path, []byte("original"), []byte("updated fixture"), info, func(*os.File) ([]byte, error) {
			matches, err := filepath.Glob(filepath.Join(filepath.Dir(path), ".xlflow-references-*.tmp"))
			if err != nil || len(matches) != 1 {
				t.Fatal("missing staged fixture", err)
			}
			sibling = matches[0]
			if replace {
				moved = sibling + ".moved"
				if err := os.Rename(sibling, moved); err != nil {
					t.Fatal(err)
				}
				if err := os.WriteFile(sibling, []byte("other fixture"), 0600); err != nil {
					t.Fatal(err)
				}
			}
			return nil, failure
		})
		if unsupported := checkReferenceFileWrites(); unsupported != nil {
			if !errors.Is(err, unsupported) {
				t.Fatal(err)
			}
			continue
		}
		if !errors.Is(err, failure) {
			t.Fatal(err)
		}
		body, err := os.ReadFile(path)
		if err != nil || string(body) != "original" {
			t.Fatal("original changed", err)
		}
		if replace {
			body, err := os.ReadFile(sibling)
			if err != nil || string(body) != "other fixture" {
				t.Fatal("other file deleted", err)
			}
			body, err = os.ReadFile(moved)
			if err != nil || string(body) != "updated fixture" {
				t.Fatal("moved fixture changed", err)
			}
		} else if _, err := os.Lstat(sibling); !os.IsNotExist(err) {
			t.Fatal("owned sibling remains", err)
		}
	}
}
