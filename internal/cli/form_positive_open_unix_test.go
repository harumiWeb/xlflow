//go:build unix

package cli

import (
	"context"
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"golang.org/x/sys/unix"
)

func TestFormPositiveFileFIFOReplacementDoesNotWaitForWriter(t *testing.T) {
	const childEnv = "XLFLOW_FORM_POSITIVE_FIFO_CHILD"
	if path := os.Getenv(childEnv); path != "" {
		var opened *os.File
		files := formPositiveTestRoot(t, filepath.Dir(path))
		data, _, err := readFormPositiveFileWithOpen(files, filepath.Base(path), func(name string) (*os.File, error) {
			// The real Lstat/regular check has completed. Replace only this
			// owned input before invoking the real platform opener, with no writer.
			if err := os.Remove(path); err != nil {
				return nil, err
			}
			if err := unix.Mkfifo(path, 0600); err != nil {
				return nil, err
			}
			var err error
			opened, err = openFormPositiveFile(files, name)
			return opened, err
		})
		if err == nil || !strings.Contains(err.Error(), "remain the selected regular file") || data != nil {
			t.Fatalf("FIFO replacement accepted: %q %v", data, err)
		}
		if opened == nil {
			t.Fatal("FIFO descriptor was not opened")
		}
		if _, err := opened.Stat(); err == nil {
			t.Fatal("FIFO descriptor remained open")
		}
		return
	}
	path := filepath.Join(t.TempDir(), "owned.bas")
	if err := os.WriteFile(path, []byte("owned"), 0600); err != nil {
		t.Fatal(err)
	}
	ctx, cancel := context.WithTimeout(context.Background(), 3*time.Second)
	defer cancel()
	// CommandContext kills and waits for a blocked child. The parent owns the
	// directory cleanup; neither the red nor green case leaves a reader behind.
	cmd := exec.CommandContext(ctx, os.Args[0], "-test.run=^TestFormPositiveFileFIFOReplacementDoesNotWaitForWriter$", "-test.count=1")
	cmd.Env = append(os.Environ(), childEnv+"="+path)
	output, err := cmd.CombinedOutput()
	if errors.Is(ctx.Err(), context.DeadlineExceeded) {
		t.Fatalf("FIFO open waited for a writer; child killed and waited: %v\n%s", err, output)
	}
	if err != nil {
		t.Fatalf("FIFO child failed: %v\n%s", err, output)
	}
}

func TestFormPositiveFileRejectsUnixSymlink(t *testing.T) {
	path := filepath.Join(t.TempDir(), "owned.bas")
	if err := os.WriteFile(path, []byte("owned"), 0600); err != nil {
		t.Fatal(err)
	}
	link := path + ".link"
	if err := os.Symlink(path, link); err != nil {
		t.Fatal(err)
	}
	if data, _, err := readFormPositiveFile(formPositiveTestRoot(t, filepath.Dir(path)), filepath.Base(link)); err == nil || data != nil {
		t.Fatalf("symlink accepted: %q %v", data, err)
	}
	if _, err := formPositivePath(filepath.Dir(path), filepath.Base(link)); err == nil {
		t.Fatal("symlink gained path qualification")
	}
}

func TestFormPositiveFileRejectsUnixRegularReplacement(t *testing.T) {
	root := t.TempDir()
	path := filepath.Join(root, "owned.bas")
	if err := os.WriteFile(path, []byte("original"), 0600); err != nil {
		t.Fatal(err)
	}
	files := formPositiveTestRoot(t, root)
	data, _, err := readFormPositiveFileWithOpen(files, filepath.Base(path), func(name string) (*os.File, error) {
		if err := os.Rename(path, filepath.Join(root, "original.bas")); err != nil {
			return nil, err
		}
		if err := os.WriteFile(path, []byte("replacement"), 0600); err != nil {
			return nil, err
		}
		return openFormPositiveFile(files, name)
	})
	if err == nil || !strings.Contains(err.Error(), "remain the selected regular file") || data != nil {
		t.Fatalf("replacement accepted: %q %v", data, err)
	}
}
