package coordination

import (
	"errors"
	"os"
	"path/filepath"
	"testing"
)

func TestTypeDBLocationCannotTreatFileAsMissingDirectoryAncestor(t *testing.T) {
	file := filepath.Join(t.TempDir(), "file")
	if err := os.WriteFile(file, []byte("owned"), 0600); err != nil {
		t.Fatal(err)
	}
	if canonical, _, _, err := TypeDBLocation(filepath.Join(file, "child")); err == nil {
		t.Fatalf("invalid ancestor resolved successfully: %s", canonical)
	}
}

func TestTypeDBStrictResolverPropagatesPermissionWithoutAncestorFallback(t *testing.T) {
	calls := 0
	_, err := resolveTypeDBAncestor(filepath.Join(t.TempDir(), "child"), func(string) (string, error) { calls++; return "", os.ErrPermission })
	if !errors.Is(err, os.ErrPermission) || calls != 1 {
		t.Fatalf("permission fallback: err=%v calls=%d", err, calls)
	}
}
