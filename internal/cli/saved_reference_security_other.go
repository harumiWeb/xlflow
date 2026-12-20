//go:build !windows && !linux

package cli

import (
	"os"
	"path/filepath"
)

// Preserve the previous path on other OSes pending the owner decision on the
// Darwin ACL boundary. This mode-only behavior is NOT accepted ACL protection.
type referenceFileSecurity struct{ mode os.FileMode }

func captureReferenceSecurity(f *os.File) (referenceFileSecurity, error) {
	info, err := f.Stat()
	if err != nil {
		return referenceFileSecurity{}, err
	}
	return referenceFileSecurity{info.Mode()}, nil
}
func (s referenceFileSecurity) equal(other referenceFileSecurity) bool { return s.mode == other.mode }
func createPrivateReferenceReview(path string) (*os.File, error) {
	return os.OpenFile(path, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0600)
}
func (s referenceFileSecurity) newSibling(path string) (*os.File, error) {
	f, err := os.CreateTemp(filepath.Dir(path), ".xlflow-references-*.tmp")
	if err != nil {
		return nil, err
	}
	if err := f.Chmod(s.mode.Perm()); err != nil {
		_ = f.Close()
		_ = os.Remove(f.Name())
		return nil, err
	}
	return f, nil
}
