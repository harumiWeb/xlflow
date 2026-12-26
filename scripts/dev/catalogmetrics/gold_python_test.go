package main

import (
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/staticanalysis/corpus"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestGoldUsesSelectedPython(t *testing.T) {
	executable, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	repo := filepath.Join(t.TempDir(), "owned repo with spaces")
	root := filepath.Join(repo, "owned workspace with spaces")
	body := []byte("Option Explicit\nPublic Sub Main()\nEnd Sub\n")
	for _, path := range []string{filepath.Join(root, "src/modules/Main.bas"), filepath.Join(repo, "testdata/static-analysis-corpus/projects/third_party/fixture/Main.bas"), filepath.Join(repo, "scripts/dev/catalogmetrics/lsp_probe.py")} {
		if err := os.MkdirAll(filepath.Dir(path), 0700); err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(path, body, 0600); err != nil {
			t.Fatal(err)
		}
	}
	if err := config.Write(filepath.Join(root, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}
	metadata := t.TempDir()
	t.Setenv(typedb.EnvDir, metadata)
	t.Setenv("CATALOGMETRICS_PYTHON_TEST_RESPONSE", "Python 3.12.10\n")
	record := filepath.Join(t.TempDir(), "observed-python-calls.jsonl")
	t.Setenv("CATALOGMETRICS_PYTHON_TEST_RECORD", record)
	p := &pythonInterpreter{executable: executable, explicit: true}
	version, err := p.version(true)
	if err != nil || version != "Python 3.12.10" {
		t.Fatalf("selected preflight: %q %v", version, err)
	}
	// Isolate child lookup; the selected absolute executable must suffice.
	// This changes only this test process, not machine configuration.
	t.Setenv("PATH", "")
	ws := corpus.MaterializedWorkspace{Root: root, ProjectID: "third_party/fixture", Mappings: map[string]string{"src/modules/Main.bas": "Main.bas"}}
	site := goldSite{ID: "owned", Project: "fixture", File: "Main.bas", SourceRange: span{2, 12, 2, 16}, Diagnostics: map[string]expectation{}}
	for _, surface := range []string{"lint", "analyze", "lsp"} {
		site.Diagnostics[surface] = expectation{Verdict: "inconclusive", Code: "VB029"}
	}
	results, err := evaluateGold(repo, ws, profiles()[0], metadata, []goldSite{site}, p)
	if err != nil || len(results) != 3 {
		t.Fatalf("selected interpreter did not reach the owned probe: %v, rows=%d", err, len(results))
	}
	for _, r := range results {
		if r.Inconclusive != 1 || r.TP != 0 || r.FP != 0 || r.FN != 0 {
			t.Fatalf("owned process fixture became accuracy evidence: %+v", r)
		}
	}
	data, err := os.ReadFile(record)
	if err != nil {
		t.Fatal(err)
	}
	lines := strings.Split(strings.TrimSpace(string(data)), "\n")
	t.Logf("selected version=%q; observed child processes=%s", version, data)
	if len(lines) != 2 {
		t.Fatalf("want one preflight and one owned probe, got %s", data)
	}
	for i, line := range lines {
		var observed struct {
			Executable string   `json:"executable"`
			Args       []string `json:"args"`
		}
		if err := json.Unmarshal([]byte(line), &observed); err != nil {
			t.Fatal(err)
		}
		want := []string{"--version"}
		if i == 1 {
			want = []string{filepath.Join(repo, "scripts/dev/catalogmetrics/lsp_probe.py"), filepath.Join(root, "metrics-lsp-request.json")}
		}
		if observed.Executable != executable || !reflect.DeepEqual(observed.Args, want) {
			t.Fatalf("recorded interpreter/argument mismatch: %+v want %s %q", observed, executable, want)
		}
	}
}
