package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/excel"
	"github.com/harumiWeb/xlflow/internal/output"
)

func TestOrdinaryFormCLIOriginalPairRemainsHonest(t *testing.T) {
	t.Setenv("XLFLOW_TYPE_DB_DIR", t.TempDir())
	fixture := filepath.Join("..", "..", "testdata", "userform-normal-workflow")
	for _, name := range []string{"fmShowDropButtonWhenAlways", "fmShowDropButtonAlways"} {
		t.Run(name, func(t *testing.T) {
			root := t.TempDir()
			if err := os.CopyFS(root, os.DirFS(fixture)); err != nil {
				t.Fatal(err)
			}
			path := filepath.Join(root, "src", "forms", "code", "Dialog.bas")
			body, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}
			body = []byte(strings.ReplaceAll(string(body), "fmShowDropButtonWhenAlways", name))
			if err := os.WriteFile(path, body, 0644); err != nil {
				t.Fatal(err)
			}
			for _, command := range []string{"lint", "analyze"} {
				var out, stderr bytes.Buffer
				a := &app{cwd: root, stdout: &out, stderr: &stderr}
				cmd := a.rootCommand()
				cmd.SetArgs([]string{command, "--json"})
				err := cmd.Execute()
				var env map[string]any
				if e := json.Unmarshal(out.Bytes(), &env); e != nil {
					t.Fatalf("%s decode: %v %s", command, e, out.String())
				}
				if err != nil || env["status"] == "failed" {
					t.Fatalf("%s %s false blocking: %v %s stderr=%s", command, name, err, out.String(), stderr.String())
				}
				encoded, _ := json.Marshal(env["warnings"])
				if !strings.Contains(string(encoded), "instance/control reference(s) resolved") || !strings.Contains(string(encoded), "absence are unproven") {
					t.Fatalf("%s missing positive/incomplete boundary: %s", command, out.String())
				}
				if strings.Contains(out.String(), `"code":"VB029"`) || strings.Contains(out.String(), `"code": "VB029"`) {
					t.Fatalf("%s typo received unjustified VB029: %s", command, out.String())
				}
			}
		})
	}
}

func TestOrdinaryFormCLIConservativeControls(t *testing.T) {
	t.Setenv("XLFLOW_TYPE_DB_DIR", t.TempDir())
	for _, control := range []string{"missing Designer", "unknown references", "computed Controls", "local shadow", "project shadow", "conditional", "recovery"} {
		t.Run(control, func(t *testing.T) {
			root := t.TempDir()
			if err := os.CopyFS(root, os.DirFS(filepath.Join("..", "..", "testdata", "userform-normal-workflow"))); err != nil {
				t.Fatal(err)
			}
			path := filepath.Join(root, "src", "forms", "code", "Dialog.bas")
			body, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}
			source := string(body)
			switch control {
			case "missing Designer":
				if err := os.Remove(filepath.Join(root, "src", "forms", "specs", "Dialog.yaml")); err != nil {
					t.Fatal(err)
				}
			case "unknown references":
				configPath := filepath.Join(root, "xlflow.toml")
				body, err := os.ReadFile(configPath)
				if err != nil {
					t.Fatal(err)
				}
				body = append(body, []byte("\n[semantic]\nreferences_complete = false\n[[semantic.references]]\nname = \"UnknownLib\"\nlibid = \"{11111111-1111-1111-1111-111111111111}\"\nmajor = 1\nminor = 0\n")...)
				if err := os.WriteFile(configPath, body, 0644); err != nil {
					t.Fatal(err)
				}
			case "computed Controls":
				source = strings.ReplaceAll(source, "Me.ComboBox1", `Me.Controls("ComboBox" & "1")`)
			case "local shadow":
				source = strings.ReplaceAll(source, "    Me.ComboBox1", "    Dim ComboBox1 As Object\n    Me.ComboBox1")
			case "project shadow":
				if err := os.MkdirAll(filepath.Join(root, "src", "modules"), 0755); err != nil {
					t.Fatal(err)
				}
				if err := os.WriteFile(filepath.Join(root, "src", "modules", "Globals.bas"), []byte("Attribute VB_Name = \"Globals\"\nOption Explicit\nPublic Const fmShowDropButtonAlways As Long = 2\nPublic Const ComboBox1 As Long = 1\n"), 0644); err != nil {
					t.Fatal(err)
				}
				source = strings.ReplaceAll(source, "fmShowDropButtonWhenAlways", "fmShowDropButtonAlways")
			case "conditional":
				source = "#If UnconfiguredFlag Then\n" + source + "#End If\n"
			case "recovery":
				source = strings.ReplaceAll(source, "Private Sub UserForm_Initialize()", "Private Sub UserForm_Initialize(")
			}
			if err := os.WriteFile(path, []byte(source), 0644); err != nil {
				t.Fatal(err)
			}
			for _, command := range []string{"lint", "analyze"} {
				var out bytes.Buffer
				a := &app{cwd: root, stdout: &out, stderr: &bytes.Buffer{}}
				cmd := a.rootCommand()
				cmd.SetArgs([]string{command, "--json"})
				err := cmd.Execute()
				if control != "recovery" && err != nil {
					t.Fatalf("%s false blocking: %v %s", command, err, out.String())
				}
				if strings.Contains(out.String(), `"code": "VB029"`) {
					t.Fatalf("unsupported control became undeclared: %s", out.String())
				}
			}
		})
	}
}

func TestOrdinaryFormWarningIdentityAcrossCommands(t *testing.T) {
	t.Setenv("XLFLOW_TYPE_DB_DIR", t.TempDir())
	for _, twoForms := range []bool{false, true} {
		t.Run(map[bool]string{false: "one form", true: "two forms"}[twoForms], func(t *testing.T) {
			root := t.TempDir()
			if err := os.CopyFS(root, os.DirFS(filepath.Join("..", "..", "testdata", "userform-normal-workflow"))); err != nil {
				t.Fatal(err)
			}
			want := 1
			if twoForms {
				want = 2
				for _, part := range []string{"code/Dialog.bas", "specs/Dialog.yaml"} {
					path := filepath.Join(root, "src", "forms", filepath.FromSlash(part))
					body, err := os.ReadFile(path)
					if err != nil {
						t.Fatal(err)
					}
					if err := os.WriteFile(strings.ReplaceAll(path, "Dialog", "Second"), []byte(strings.ReplaceAll(string(body), "Dialog", "Second")), 0644); err != nil {
						t.Fatal(err)
					}
				}
			}
			var combined []map[string]any
			for _, command := range []string{"lint", "analyze", "check"} {
				if command == "check" {
					useWindowsExcelHostForTest(t)
				}
				var out bytes.Buffer
				a := &app{cwd: root, stdout: &out, stderr: &bytes.Buffer{}, checkDoctor: func(config.Config, excel.CommandOptions) (output.Envelope, int, error) {
					return output.New("doctor"), output.ExitSuccess, nil
				}}
				cmd := a.rootCommand()
				cmd.SetArgs([]string{command, "--json"})
				if err := cmd.Execute(); err != nil {
					t.Fatalf("%s: %v %s", command, err, out.String())
				}
				var env struct {
					Warnings []map[string]any `json:"warnings"`
				}
				if err := json.Unmarshal(out.Bytes(), &env); err != nil {
					t.Fatal(err)
				}
				files := map[string]bool{}
				count := 0
				for _, warning := range env.Warnings {
					if warning["capability"] != "implicit_value_references" {
						continue
					}
					count++
					file, _ := warning["file"].(string)
					if file != "src/forms/code/Dialog.bas" && (!twoForms || file != "src/forms/code/Second.bas") {
						t.Fatalf("%s warning file=%q", command, file)
					}
					files[file] = true
					if command != "check" {
						combined = append(combined, warning)
					}
				}
				if count != want || len(files) != want {
					t.Fatalf("%s: got %d warnings/%d files, want %d", command, count, len(files), want)
				}
			}
			// check and preflight use this same merger. The lint/analyze forms
			// retain distinct files while identical files coalesce exactly once.
			if got := len(mergeWarningsUnique(combined, combined)); got != want {
				t.Fatalf("preflight warning merge=%d, want %d", got, want)
			}
		})
	}
}
