//go:build unix

package cli

import (
	"os"

	"golang.org/x/sys/unix"
)

func openDoctorWorkbook(path string) (*os.File, error) {
	return os.OpenFile(path, os.O_RDONLY|unix.O_NONBLOCK, 0)
}
