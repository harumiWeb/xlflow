//go:build darwin

package cli

import (
	"errors"
	"os"
)

var errReferenceFileWritesUnsupported = errors.New("saved-reference file writes are unsupported on Darwin: Pure Go cannot verify file ACL protection; use inspect references --json without --out to review full inventory/preview on stdout, manage that output privately, and manually edit the existing configuration")

func checkReferenceFileWrites() error { return errReferenceFileWritesUnsupported }

// No metadata inference from mode bits and no file creation is permitted here.
// Ordinary ACL-free files are refused too: ACL absence cannot be established.
type referenceFileSecurity struct{}

func captureReferenceSecurity(*os.File) (referenceFileSecurity, error) {
	return referenceFileSecurity{}, checkReferenceFileWrites()
}
func (referenceFileSecurity) equal(referenceFileSecurity) bool { return false }
func createPrivateReferenceReview(string) (*os.File, error) {
	return nil, checkReferenceFileWrites()
}
func (referenceFileSecurity) newSibling(string) (*referenceOwnedFile, error) {
	return nil, checkReferenceFileWrites()
}
