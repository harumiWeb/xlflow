//go:build !unix

package cli

import (
	"fmt"
	"os"
	"runtime"
)

const formPositiveRootSupported = runtime.GOOS == "windows"

func openFormPositiveFile(root *os.Root, path string) (*os.File, error) {
	if !formPositiveRootSupported {
		return nil, fmt.Errorf("form-positive rooted input reading is unsupported on %s", runtime.GOOS)
	}
	return root.Open(path)
}
