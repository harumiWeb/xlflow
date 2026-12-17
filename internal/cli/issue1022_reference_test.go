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
	for _, mode := range []string{"no inventory", "partial", "synthetic exhaustive", "synthetic guarded"} {
		t.Run(mode, func(t *testing.T) {
			dir := t.TempDir()
			metadata := t.TempDir()
			t.Setenv("XLFLOW_TYPE_DB_DIR", metadata)
			semantic := refmetadata.Write(t, metadata, mode != "partial")
			if mode == "synthetic guarded" {
				semantic = refmetadata.WriteGuarded(t, metadata)
			}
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
			source := `Attribute VB_Name = "Main"
Option Explicit
Public Sub Example()
    Dim x As Variant
    x = fmShowDropButtonAlways
    x = UndefinedConstXYZ
    Debug.Print AlsoUndefined
    y = 1
End Sub
`
			if mode == "synthetic guarded" {
				source = strings.Replace(source, "    y = 1", "    Debug.Print GuardOnly\n    y = 1", 1)
			}
			if err := os.WriteFile(path, []byte(source), 0600); err != nil {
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
				if mode == "synthetic exhaustive" || mode == "synthetic guarded" {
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

func TestIssue1022CLIUnicodeTokenRanges(t *testing.T) {
	dir, metadata := t.TempDir(), t.TempDir()
	t.Setenv("XLFLOW_TYPE_DB_DIR", metadata)
	cfg := config.Default()
	cfg.Semantic = refmetadata.Write(t, metadata, true)
	if err := config.Write(filepath.Join(dir, config.FileName), cfg); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(dir, cfg.Src.Modules, "Main.bas")
	if err := os.MkdirAll(filepath.Dir(path), 0700); err != nil {
		t.Fatal(err)
	}
	source := "Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Example()\n    Debug.Print \"日本語\", 未宣言\n    Debug.Print _\n        \"文字\", OtherMissing\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(source), 0600); err != nil {
		t.Fatal(err)
	}
	for _, command := range []string{"lint", "analyze"} {
		var stdout bytes.Buffer
		a := &app{cwd: dir, stdout: &stdout, stderr: &bytes.Buffer{}, stdoutTerminal: func() bool { return false }, stderrTerminal: func() bool { return false }}
		root := a.rootCommand()
		root.SetArgs([]string{"--json", command})
		if err := root.Execute(); err == nil {
			t.Fatalf("%s must report the missing reads", command)
		}
		var got struct {
			Issues []struct {
				Code         string
				Line, Column int
			} `json:"issues"`
			Analysis []struct {
				Code         string
				Line, Column int
			} `json:"analysis"`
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
			if row.Code != "VB029" {
				continue
			}
			count++
			name := "未宣言"
			if row.Line == 6 {
				name = "OtherMissing"
			} else if row.Line != 4 {
				t.Fatalf("unexpected row: %+v", row)
			}
			line := strings.Split(source, "\n")[row.Line-1]
			if want := strings.Index(line, name) + 1; row.Column != want {
				t.Fatalf("%s line=%d column=%d want byte column=%d", command, row.Line, row.Column, want)
			}
		}
		if count != 2 {
			t.Fatalf("%s: %s", command, stdout.String())
		}
	}
}
