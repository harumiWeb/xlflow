package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"testing"
)

func TestMigrationScalarRejectsSymlink(t *testing.T) {
	root := t.TempDir()
	target := filepath.Join(root, "owned.toml")
	link := filepath.Join(root, "link.toml")
	before := []byte("[userform]\ncode_source = \"frm\"\n")
	if err := os.WriteFile(target, before, 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.Symlink(target, link); err != nil {
		t.Fatal(err)
	}
	if err := switchMigrationConfig(t.Context(), link); err == nil {
		t.Fatal("accepted symlink configuration")
	}
	after, err := os.ReadFile(target)
	if err != nil || !bytes.Equal(after, before) {
		t.Fatal("symlink target changed", err)
	}
}
