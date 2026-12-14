package cli

import (
	"os"
	"path/filepath"
	"testing"
)

func TestFixFailurePathsRetainProjectRelativeContractThroughRootAlias(t *testing.T) {
	root := t.TempDir()
	physical, err := filepath.EvalSymlinks(root)
	if err != nil {
		t.Fatal(err)
	}
	alias := filepath.Join(t.TempDir(), "project-alias")
	if err := os.Symlink(physical, alias); err != nil {
		t.Skipf("symlink unavailable: %v", err)
	}
	if got := fixProjectPath(alias, filepath.Join(physical, "src", "Module.bas")); got != "src/Module.bas" {
		t.Fatalf("physical source path = %q", got)
	}
	outsideRoot := t.TempDir()
	outside := filepath.Join(outsideRoot, "recovery.bas")
	if got := fixProjectPath(alias, outside); got != filepath.ToSlash(outside) {
		t.Fatalf("external recovery path was relativized: %q", got)
	}
	if got := fixProjectPath(alias, ""); got != "" {
		t.Fatalf("empty recovery path = %q", got)
	}
}
