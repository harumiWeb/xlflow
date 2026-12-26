//go:build unix

package cli

import (
	"os"

	"golang.org/x/sys/unix"
)

const formPositiveRootSupported = true

func openFormPositiveFile(root *os.Root, path string) (*os.File, error) {
	// A regular path can become a FIFO after Lstat. Do not wait for its writer
	// before the caller can validate the opened descriptor's type and identity.
	return root.OpenFile(path, os.O_RDONLY|unix.O_NONBLOCK, 0)
}
