package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
)

func TestIssue1022CLIReferenceCoverage(t *testing.T) {
	for _, mode := range []string{"no inventory", "partial", "synthetic exhaustive"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
			metadata := t.TempDir()
			t.Setenv("XLFLOW_TYPE_DB_DIR", metadata)
			semantic := refmetadata.Write(t, metadata, mode != "partial")
			cfg := config.Default()
			if mode != "no inventory" {
				cfg.Semantic = semantic
			}
			if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
				t.Fatal(err)
			}
			path := filepath.Join(dir, cfg.Src.Modules, "Main.bas")
			if err := os.MkdirAll(filepath.Dir(path), 0700); err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(path, []byte(`Attribute VB_Name = "Main"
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
				if err := root.Execute(); err == nil {
					t.Fatalf("%s must reject undeclared y", command)
				}
				var got struct {
					Issues   []map[string]any `json:"issues"`
					Analysis []map[string]any `json:"analysis"`
					Warnings []map[string]any `json:"warnings"`
				}
				if err := json.Unmarshal(stdout.Bytes(), &got); err != nil {
					t.Fatal(err)
				}
				rows := got.Issues
				if command == "analyze" {
					rows = got.Analysis
				}
				count := 0
				for _, row := range rows {
					if row["code"] == "VB029" {
						count++
						if row["severity"] != "error" {
							t.Fatalf("non-error VB029: %+v", row)
						}
					}
				}
				want := 1
				if mode == "synthetic exhaustive" {
					want = 4
				}
				if count != want {
					t.Fatalf("%s %s count=%d want=%d output=%s", mode, command, count, want, stdout.String())
				}
				if mode != "synthetic exhaustive" {
					found := false
					for _, warning := range got.Warnings {
						message, _ := warning["message"].(string)
						if strings.Contains(strings.ToLower(message), "incomplete") || strings.Contains(strings.ToLower(message), "partial") {
							found = true
						}
					}
					if !found {
						t.Fatalf("incomplete resolution warning missing: %s", stdout.String())
					}
				}
				t.Logf("%s %s: %s", mode, command, stdout.String())
			}
		})
	}
}
