//go:build unix

package cli

import (
	"os"
	"path/filepath"
	"testing"
	"time"

	"golang.org/x/sys/unix"
)

func TestLocalDoctorFIFOIsRejectedWithoutWaitingForWriter(t *testing.T) {
	t.Cleanup(stubWSLDelegationGlobals(t))
	t.Setenv("XLFLOW_WSL", "0")
	root := t.TempDir()
	writePackConfig(t, root)
	path := filepath.Join(root, "build", "Book.xlsm")
	if err := os.MkdirAll(filepath.Dir(path), 0755); err != nil {
		t.Fatal(err)
	}
	if err := unix.Mkfifo(path, 0600); err != nil {
		t.Fatal(err)
	}
	type result struct {
		body string
		err  error
	}
	done := make(chan result, 1)
	go func() {
		body, err := runBuildCommandForTest(root, "doctor", "--workbook", "--wsl=false", "--json")
		done <- result{body, err}
	}()
	select {
	case got := <-done:
		if got.err == nil || jsonErrorCode(t, got.body) != "doctor_saved_workbook_unreadable" {
			t.Fatalf("FIFO accepted: %v %s", got.err, got.body)
		}
	case <-time.After(3 * time.Second):
		// Unblock a regressed blocking reader so no test goroutine leaks.
		fd, err := unix.Open(path, unix.O_RDWR|unix.O_NONBLOCK, 0)
		if err != nil {
			t.Fatal(err)
		}
		<-done
		_ = unix.Close(fd)
		t.Fatal("doctor blocked waiting for a FIFO writer")
	}
}
