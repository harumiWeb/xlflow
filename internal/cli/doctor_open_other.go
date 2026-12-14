//go:build !unix

package cli

import "os"

func openDoctorWorkbook(path string) (*os.File, error) { return os.Open(path) }
