package cli

import (
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
)

func formPositiveTestRoot(t *testing.T, path string) *os.Root {
	t.Helper()
	root, err := os.OpenRoot(path)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() {
		if err := root.Close(); err != nil {
			t.Error(err)
		}
	})
	return root
}

func TestFormPositiveFileDescriptorSelection(t *testing.T) {
	t.Run("regular", func(t *testing.T) {
		path := filepath.Join(t.TempDir(), "owned.bas")
		if err := os.WriteFile(path, []byte("owned"), 0600); err != nil {
			t.Fatal(err)
		}
		data, info, err := readFormPositiveFile(formPositiveTestRoot(t, filepath.Dir(path)), filepath.Base(path))
		if err != nil || string(data) != "owned" || info == nil || !info.Mode().IsRegular() {
			t.Fatalf("regular input: %q %v %v", data, info, err)
		}
	})
	t.Run("different-descriptor-identity", func(t *testing.T) {
		root := t.TempDir()
		path := filepath.Join(root, "owned.bas")
		if err := os.WriteFile(path, []byte("original"), 0600); err != nil {
			t.Fatal(err)
		}
		var opened *os.File
		files := formPositiveTestRoot(t, root)
		data, _, err := readFormPositiveFileWithOpen(files, filepath.Base(path), func(_ string) (*os.File, error) {
			other := filepath.Join(root, "other.bas")
			if err := os.WriteFile(other, []byte("replacement"), 0600); err != nil {
				return nil, err
			}
			var err error
			opened, err = openFormPositiveFile(files, filepath.Base(other))
			return opened, err
		})
		if err == nil || !strings.Contains(err.Error(), "remain the selected regular file") || data != nil {
			t.Fatalf("replacement accepted: %q %v", data, err)
		}
		if opened == nil {
			t.Fatal("replacement descriptor was not opened")
		}
		if _, err := opened.Stat(); err == nil {
			t.Fatal("rejected descriptor remained open")
		}
	})
}

func TestFormPositiveRootedFileInputs(t *testing.T) {
	dir := t.TempDir()
	if err := os.Mkdir(filepath.Join(dir, "nested"), 0700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "nested", "owned.bas"), []byte("owned"), 0600); err != nil {
		t.Fatal(err)
	}
	root := formPositiveTestRoot(t, dir)
	t.Run("relative-file-and-close", func(t *testing.T) {
		var opened *os.File
		data, info, err := readFormPositiveFileWithOpen(root, "nested/owned.bas", func(name string) (*os.File, error) {
			var err error
			opened, err = openFormPositiveFile(root, name)
			return opened, err
		})
		if err != nil || string(data) != "owned" || info == nil || !info.Mode().IsRegular() {
			t.Fatalf("relative file: %q %v %v", data, info, err)
		}
		// Read uses Go's closed-file I/O check. Windows Stat instead calls
		// GetFileType and can report ERROR_INVALID_HANDLE after Close.
		if n, err := opened.Read(make([]byte, 1)); n != 0 || !errors.Is(err, os.ErrClosed) {
			t.Fatalf("file read after close: n=%d err=%v", n, err)
		}
	})
	for _, path := range []string{"missing.bas", "nested", "../outside.bas", filepath.Join(dir, "nested", "owned.bas")} {
		t.Run(path, func(t *testing.T) {
			if data, _, err := readFormPositiveFile(root, path); err == nil || data != nil {
				t.Fatalf("invalid rooted input accepted: %q %v", data, err)
			}
		})
	}
	t.Run("open-error", func(t *testing.T) {
		want := errors.New("input open failed")
		data, _, err := readFormPositiveFileWithOpen(root, "nested/owned.bas", func(string) (*os.File, error) {
			return nil, want
		})
		if !errors.Is(err, want) || data != nil {
			t.Fatalf("open error lost: %q %v", data, err)
		}
	})
	t.Run("closed-root", func(t *testing.T) {
		closed, err := os.OpenRoot(dir)
		if err != nil {
			t.Fatal(err)
		}
		if err := closed.Close(); err != nil {
			t.Fatal(err)
		}
		if data, _, err := readFormPositiveFile(closed, "nested/owned.bas"); !errors.Is(err, os.ErrClosed) || data != nil {
			t.Fatalf("closed root accepted: %q %v", data, err)
		}
	})
}

func TestFormPositiveRequestClosesRoot(t *testing.T) {
	for _, name := range []string{"success", "invalid-manifest", "missing-input"} {
		t.Run(name, func(t *testing.T) {
			dir, manifest := formPositiveFixture(t, "Me.txtName.Text")
			switch name {
			case "invalid-manifest":
				if err := os.WriteFile(filepath.Join(dir, "pair.json"), []byte("{}"), 0600); err != nil {
					t.Fatal(err)
				}
			case "missing-input":
				if err := os.Remove(filepath.Join(dir, manifest.Designer)); err != nil {
					t.Fatal(err)
				}
			}
			var opened *os.Root
			calls := 0
			_, _, err := loadFormPositivePairWithOpenRoot(dir, config.Default(), "pair.json", func(path string) (*os.Root, error) {
				calls++
				var err error
				opened, err = os.OpenRoot(path)
				return opened, err
			})
			if (name == "success") != (err == nil) || calls != 1 || opened == nil {
				t.Fatalf("load result: calls=%d root=%v err=%v", calls, opened, err)
			}
			// The existing manifest is readable before the request; afterwards
			// both opening it and obtaining metadata must fail specifically closed.
			file, err := opened.Open("pair.json")
			if file != nil {
				_ = file.Close()
			}
			if file != nil || !errors.Is(err, os.ErrClosed) {
				t.Fatalf("request root open after return: file=%v err=%v", file, err)
			}
			if _, err := opened.Lstat("pair.json"); !errors.Is(err, os.ErrClosed) {
				t.Fatalf("request root lstat after return: %v", err)
			}
		})
	}
}
