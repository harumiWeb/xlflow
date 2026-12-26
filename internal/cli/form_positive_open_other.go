//go:build !unix

package cli

import "os"

func openFormPositiveFile(path string) (*os.File, error) { return os.Open(path) }
