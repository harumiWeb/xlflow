//go:build !windows

package coordination

import "os"

func createCommonMarker(path string) (*os.File, error) {
	return os.OpenFile(path, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
}

func validateCommonVolume(string) error { return nil }
