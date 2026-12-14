//go:build !windows

package coordination

func validateCommonVolume(string) error { return nil }
