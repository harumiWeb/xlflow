package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"testing"
)

func TestIssue1022CLIBaseline(t *testing.T) {
	dir := t.TempDir()
	if err := os.MkdirAll(filepath.Join(dir, "src", "modules"), 0700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "xlflow.toml"), []byte("[source]\nmodules = \"src/modules\"\n"), 0600); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "src", "modules", "Main.bas"), []byte(`Attribute VB_Name = "Main"
Option Explicit
Public Sub Example()
    Dim x As Variant
    x = fmShowDropButtonAlways
    x = UndefinedConstXYZ
    Debug.Print AlsoUndefined
    y = 1
End Sub
`), 0600); err != nil {
		t.Fatal(err)
	}
	for _, command := range []string{"lint", "analyze"} {
		var stdout bytes.Buffer
		a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}, stdoutTerminal: func() bool { return false }, stderrTerminal: func() bool { return false }}
		root := a.rootCommand()
		root.SetArgs([]string{"--json", command})
		err := root.Execute()
		t.Logf("%s err=%v output=%s", command, err, stdout.String())
	}
}
