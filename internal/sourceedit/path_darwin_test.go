//go:build darwin

package sourceedit

import (
	"context"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestDarwinSystemTempAliasPreservesStrictUserLinkBoundary(t *testing.T) {
	base := t.TempDir()
	physical, err := filepath.EvalSymlinks(base)
	if err != nil {
		t.Fatal(err)
	}
	file := filepath.Join(physical, "Module.bas")
	if err := os.WriteFile(file, []byte("Option Explicit\n"), 0o600); err != nil {
		t.Fatal(err)
	}
	if strings.HasPrefix(physical, "/private/var/") {
		alias := strings.TrimPrefix(file, "/private")
		captured, err := Capture(context.Background(), alias)
		if err != nil {
			t.Fatal(err)
		}
		if captured.Path != file {
			t.Fatalf("capture retained OS alias: %s", captured.Path)
		}
	}
	link := filepath.Join(physical, "user-link")
	if err := os.Symlink(physical, link); err != nil {
		t.Fatal(err)
	}
	if _, err := Capture(context.Background(), filepath.Join(link, "Module.bas")); err == nil {
		t.Fatal("user-controlled symlink was accepted")
	}
}
