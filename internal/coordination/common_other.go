//go:build !windows

package coordination

import (
	"errors"
	"os"
)

func createCommonMarker(path string) (*os.File, error) {
	return os.OpenFile(path, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
}

func probeCommonWriter(path string) error {
	_, err := os.Lstat(path)
	if err == nil {
		return &CommonBusyError{Marker: path}
	}
	if errors.Is(err, os.ErrNotExist) {
		return nil
	}
	return err
}

func validateCommonVolume(string) error { return nil }
