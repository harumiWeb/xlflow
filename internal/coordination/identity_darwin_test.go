//go:build darwin

package coordination

import (
	"path/filepath"
	"testing"
)

func TestDarwinCoordinationCaseAndUnicodeAliases(t *testing.T) {
	base := t.TempDir()
	a, err := NewWorkbookIdentity(base, "Café.xlsm")
	if err != nil {
		t.Fatal(err)
	}
	b, err := NewWorkbookIdentity(base, "CAFE\u0301.XLSM")
	if err != nil {
		t.Fatal(err)
	}
	if a.LockID != b.LockID {
		t.Fatalf("alias keys differ: %v %v", a, b)
	}
	physicalBase, err := filepath.EvalSymlinks(base)
	if err != nil {
		t.Fatal(err)
	}
	if a.CanonicalPath != filepath.Join(physicalBase, "Café.xlsm") {
		t.Fatalf("IO spelling changed: %s", a.CanonicalPath)
	}
}
