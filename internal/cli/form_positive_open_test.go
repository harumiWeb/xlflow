package cli

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestFormPositiveFileDescriptorSelection(t *testing.T) {
	t.Run("regular", func(t *testing.T) {
		path := filepath.Join(t.TempDir(), "owned.bas")
		if err := os.WriteFile(path, []byte("owned"), 0600); err != nil {
			t.Fatal(err)
		}
		data, info, err := readFormPositiveFile(path)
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
		data, _, err := readFormPositiveFileWithOpen(path, func(path string) (*os.File, error) {
			other := filepath.Join(root, "other.bas")
			if err := os.WriteFile(other, []byte("replacement"), 0600); err != nil {
				return nil, err
			}
			var err error
			opened, err = openFormPositiveFile(other)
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
