package cli

import (
	"bytes"
	"encoding/json"
	"slices"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/output"
)

func TestDocsHelpLinks(t *testing.T) {
	for command, link := range map[string]string{
		"":           "xlflow docs list",
		"pack":       "xlflow docs show release-artifacts",
		"pull":       "xlflow docs show sync-workbook",
		"push":       "xlflow docs show sync-workbook",
		"form apply": "Replace the existing UserForm component through VBIDE import.",
	} {
		t.Run(command, func(t *testing.T) {
			args := append(strings.Fields(command), "--help")
			if got, err := executeDocsTestCommand(t, args...); err != nil || !strings.Contains(got, link) {
				t.Fatalf("help missing %q: %v\n%s", link, err, got)
			}
		})
	}
}

func TestDocsCatalogAndGuides(t *testing.T) {
	text, err := executeDocsTestCommand(t, "docs", "list")
	if err != nil {
		t.Fatal(err)
	}
	var textOrder []string
	for _, line := range strings.Split(text, "\n") {
		if topic, ok := strings.CutPrefix(line, "  "); ok {
			name, _, _ := strings.Cut(topic, " ")
			textOrder = append(textOrder, name)
		}
	}
	catalog := docsTestPayload[struct {
		Topics []docsTopic `json:"topics"`
	}](t, "docs list", "--json", "docs", "list")
	wantOrder := []string{"start-project", "linux-saved-workbook", "validate-source", "trace-impact", "sync-workbook", "run-and-test", "inspect-workbook", "release-artifacts", "recover-workbook"}
	var jsonOrder []string
	var guides strings.Builder
	for _, topic := range catalog.Topics {
		jsonOrder = append(jsonOrder, topic.Topic)
		if topic.Description == "" || !strings.Contains(text, topic.Description) {
			t.Errorf("missing description for %q", topic.Topic)
		}
		body, err := executeDocsTestCommand(t, "docs", "show", topic.Topic)
		if err != nil || !strings.HasPrefix(body, "# ") || !strings.Contains(body, "xlflow capabilities --json") {
			t.Fatalf("guide %q = %q, %v", topic.Topic, body, err)
		}
		guide := docsTestPayload[struct {
			docsTopic
			Markdown string `json:"markdown"`
		}](t, "docs show", "docs", "show", topic.Topic, "--json")
		if guide.docsTopic != topic || guide.Markdown != body {
			t.Errorf("JSON guide %q differs from catalog or Markdown output", topic.Topic)
		}
		guides.WriteString(body)
	}
	if !slices.Equal(textOrder, wantOrder) || !slices.Equal(jsonOrder, wantOrder) {
		t.Fatalf("catalog order = text %v, JSON %v, want %v", textOrder, jsonOrder, wantOrder)
	}
	for command := range strings.FieldsSeq("new init status doctor fmt lint analyze rules fix check architecture graph impact pull push diff session save macros run test list inspect form pack build backup rollback recovery") {
		if !strings.Contains(guides.String(), "`xlflow "+command+" --help`") {
			t.Errorf("no guide points to %s help", command)
		}
	}
}

func TestDocsUnknownTopic(t *testing.T) {
	const name = "../start-project"
	body, err := executeDocsTestCommand(t, "docs", "show", name, "--json")
	if output.ExitCode(err) != output.ExitConfig {
		t.Fatalf("unknown topic error = %v, want exit %d", err, output.ExitConfig)
	}
	var env output.Envelope
	if err := json.Unmarshal([]byte(body), &env); err != nil {
		t.Fatalf("decode failure: %v\n%s", err, body)
	}
	if env.Command != "docs show" || env.Status != output.StatusFailed || env.Error == nil || env.Error.Code != "docs_topic_unknown" || env.Docs != nil {
		t.Fatalf("unexpected failure envelope: %s", body)
	}
	body, err = executeDocsTestCommand(t, "docs", "show", name)
	if output.ExitCode(err) != output.ExitConfig || !strings.Contains(body, "xlflow docs list") {
		t.Fatalf("unexpected text failure: %v\n%s", err, body)
	}
}

func executeDocsTestCommand(t *testing.T, args ...string) (string, error) {
	t.Helper()
	var stdout, stderr bytes.Buffer
	a := &app{cwd: t.TempDir(), stdout: &stdout, stderr: &stderr}
	root := a.rootCommand()
	root.SetOut(&stdout)
	root.SetErr(&stderr)
	root.SetArgs(args)
	err := a.executeRoot(root)
	if stderr.Len() != 0 {
		t.Errorf("unexpected stderr: %s", &stderr)
	}
	return stdout.String(), err
}

func docsTestPayload[T any](t *testing.T, command string, args ...string) T {
	t.Helper()
	body, err := executeDocsTestCommand(t, args...)
	if err != nil {
		t.Fatal(err)
	}
	var env struct {
		Status  string `json:"status"`
		Command string `json:"command"`
		Docs    T      `json:"docs"`
	}
	if err := json.Unmarshal([]byte(body), &env); err != nil {
		t.Fatalf("decode %s: %v\n%s", command, err, body)
	}
	if env.Status != output.StatusOK || env.Command != command {
		t.Fatalf("unexpected %s envelope: %s", command, body)
	}
	return env.Docs
}
