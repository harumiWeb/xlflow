package main

import (
	"flag"
	"fmt"
	"io"
	"os"
	"reflect"
	"strings"
	"testing"
)

// The test binary provides version responses only in a child test process.
func TestMain(m *testing.M) {
	if response := os.Getenv("CATALOGMETRICS_PYTHON_TEST_RESPONSE"); response != "" {
		if len(os.Args) != 2 || os.Args[1] != "--version" {
			os.Exit(4)
		}
		if _, err := fmt.Fprint(os.Stdout, response); err != nil {
			os.Exit(5)
		}
		if _, err := fmt.Fprint(os.Stderr, os.Getenv("CATALOGMETRICS_PYTHON_TEST_STDERR")); err != nil {
			os.Exit(5)
		}
		if os.Getenv("CATALOGMETRICS_PYTHON_TEST_FAIL") == "1" {
			os.Exit(3)
		}
		os.Exit(0)
	}
	os.Exit(m.Run())
}

func TestPythonExecutableFlag(t *testing.T) {
	flags := flag.NewFlagSet("test", flag.ContinueOnError)
	flags.SetOutput(io.Discard)
	p := pythonFlag(flags)
	if p.executable != "python3" || p.explicit {
		t.Fatalf("legacy default changed: %+v", p)
	}
	path := `C:\Program Files\Python 3\python.exe`
	if err := flags.Parse([]string{"--python-executable", path}); err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(p.command().Args, []string{path, "--version"}) {
		t.Fatalf("path split or shell quoting added: %q", p.command().Args)
	}
	for _, args := range [][]string{{"--python-executable="}, {"--python-executable", "   "}, {"--python-executable", "bad\x00path"}, {"--python-executable"}} {
		if err := runBounded(args); err == nil || !strings.Contains(err.Error(), "python-executable") {
			t.Fatalf("bad explicit argument accepted: %q: %v", args, err)
		}
	}
}

func TestPythonExplicitVersionProbe(t *testing.T) {
	executable, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	for _, value := range []string{"Python 3.12.10\n", "Python 3.14.0rc1\n", "Python 2.7.18\n", "Python 3.x\n", "Not Python\n"} {
		t.Run(strings.TrimSpace(value), func(t *testing.T) {
			t.Setenv("CATALOGMETRICS_PYTHON_TEST_RESPONSE", value)
			p := &pythonInterpreter{executable: executable, explicit: true}
			got, err := p.version(false)
			valid := strings.HasPrefix(value, "Python 3.12.") || strings.HasPrefix(value, "Python 3.14.")
			if valid {
				if err != nil || got != strings.TrimSpace(value) {
					t.Fatalf("valid Python 3: %q %v", got, err)
				}
				t.Setenv("CATALOGMETRICS_PYTHON_TEST_FAIL", "1")
				if cached, err := p.version(true); err != nil || cached != got {
					t.Fatalf("prepared version not reused: %q %v", cached, err)
				}
			} else if err == nil || !strings.Contains(err.Error(), "must report a Python 3 version") {
				t.Fatalf("invalid version accepted: %q %v", got, err)
			}
		})
	}
	t.Setenv("CATALOGMETRICS_PYTHON_TEST_RESPONSE", "Python 3.12.10")
	t.Setenv("CATALOGMETRICS_PYTHON_TEST_FAIL", "1")
	if _, err := (&pythonInterpreter{executable: executable, explicit: true}).version(false); err == nil {
		t.Fatal("nonzero interpreter exit accepted")
	}
	if _, err := (&pythonInterpreter{executable: executable + " --version", explicit: true}).version(false); err == nil {
		t.Fatal("command string treated as executable and arguments")
	}
}

func TestPythonLegacyVersionStreams(t *testing.T) {
	executable, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	t.Setenv("CATALOGMETRICS_PYTHON_TEST_RESPONSE", "legacy stdout\n")
	t.Setenv("CATALOGMETRICS_PYTHON_TEST_STDERR", "legacy stderr\n")
	p := &pythonInterpreter{executable: executable}
	if err := p.prepare(); err != nil || p.prepared != "" {
		t.Fatalf("default preflight changed: %+v %v", p, err)
	}
	if got, err := p.version(false); err != nil || got != "legacy stdout" {
		t.Fatalf("bounded default output changed: %q %v", got, err)
	}
	if got, err := p.version(true); err != nil || got != "legacy stdout\nlegacy stderr" {
		t.Fatalf("full default combined output changed: %q %v", got, err)
	}
}
