//go:build darwin

package coordination

import (
	"path/filepath"

	"golang.org/x/text/cases"
	"golang.org/x/text/unicode/norm"
)

func normalizePlatformPath(path string) string { return filepath.Clean(path) }

// APFS volumes can be case-sensitive or case-insensitive and can resolve
// canonically equivalent Unicode names. Fold only coordination keys, never
// filenames used for IO. On case-sensitive volumes this can conservatively
// serialize distinct names; it cannot admit overlapping writers.
func platformComparisonKey(path string) string {
	return cases.Fold().String(norm.NFD.String(normalizePlatformPath(path)))
}

func resolvePlatformPath(path string) (string, error) { return filepath.EvalSymlinks(path) }
