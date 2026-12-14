//go:build !darwin

package sourceedit

func platformCapturePath(path string) string { return path }
