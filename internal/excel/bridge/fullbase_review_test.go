package bridge

import (
	"errors"
	"os"
	"path/filepath"
	"testing"
)

func TestExistingDLLWithoutHostSelectsLaterApphost(t *testing.T) {
	beforeCandidates, beforeLookPath := dotNetBridgeCandidatesFunc, dotNetLookPath
	t.Cleanup(func() { dotNetBridgeCandidatesFunc, dotNetLookPath = beforeCandidates, beforeLookPath })
	dir := t.TempDir()
	dll, exe := filepath.Join(dir, "bridge.dll"), filepath.Join(dir, "bridge.exe")
	for _, path := range []string{dll, exe} {
		if err := os.WriteFile(path, []byte("not executed"), 0600); err != nil {
			t.Fatal(err)
		}
	}
	dotNetBridgeCandidatesFunc = func() []string { return []string{dll, exe} }
	dotNetLookPath = func(string) (string, error) { return "", errors.New("host unavailable") }
	command, args, err := DotNetBridgeCommand()
	if err != nil || command != exe || len(args) != 0 {
		t.Fatalf("later apphost not selected: %s %v %v", command, args, err)
	}
}
