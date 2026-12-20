//go:build !windows && !linux && !darwin

package cli

import (
	"os"
	"path/filepath"
)

// Other OSes retain legacy mode-only behavior. This is not verified ACL
// preservation/private output protection; supported security is Windows/Linux.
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
func (s referenceFileSecurity) newSibling(path string) (*referenceOwnedFile, error) {
	f, err := os.CreateTemp(filepath.Dir(path), ".xlflow-references-*.tmp")
	if err != nil {
		return nil, err
	}
	info, err := f.Stat()
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	if err := f.Chmod(s.mode.Perm()); err != nil {
		_ = f.Close()
		removeOwnedReferenceFile(f.Name(), info)
		return nil, err
	}
	return &referenceOwnedFile{File: f, owned: info}, nil
}
