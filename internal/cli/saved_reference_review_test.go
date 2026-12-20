package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
	"github.com/spf13/cobra"
)

func TestSavedReferencesCancellationDuringFinalRead(t *testing.T) {
	for _, cancelRead := range []bool{false, true} {
		dir := t.TempDir()
		path := filepath.Join(dir, "xlflow.toml")
		original, updated := []byte("# authored\n"), []byte("# updated\n")
		if err := os.WriteFile(path, original, 0600); err != nil {
			t.Fatal(err)
		}
		info, err := os.Stat(path)
		if err != nil {
			t.Fatal(err)
		}
		ctx, cancel := context.WithCancel(t.Context())
		defer cancel()
		cmd := &cobra.Command{}
		cmd.SetContext(ctx)
		read := func(file *os.File) ([]byte, error) {
			body, err := io.ReadAll(file)
			if cancelRead {
				cancel()
			}
			return body, err
		}
		err = publishReferenceConfigWithRead(cmd, path, original, updated, info, read)
		want := updated
		if unsupported := checkReferenceFileWrites(); unsupported != nil {
			want = original
			if !errors.Is(err, unsupported) {
				t.Errorf("unsupported publication was not refused: %v", err)
			}
		} else if cancelRead {
			want = original
			if !errors.Is(err, context.Canceled) {
				t.Errorf("cancellation during final read was ignored: %v", err)
			}
		} else if err != nil {
			t.Fatal(err)
		}
		got, err := os.ReadFile(path)
		if err != nil {
			t.Fatal(err)
		}
		if !bytes.Equal(got, want) {
			t.Errorf("unexpected config publication, canceled=%t: %s", cancelRead, got)
		}
		if leaked, err := filepath.Glob(filepath.Join(dir, ".xlflow-references-*.tmp")); err != nil || len(leaked) != 0 {
			t.Fatal("temporary file leaked")
		}
	}
}

func TestSavedReferencesReviewProducerConsumerLimit(t *testing.T) {
	dir := t.TempDir()
	// Real formatted review bytes with a tiny injected bound exercise the same
	// producer/consumer code without allocating a >192 MiB production fixture.
	inventory, err := vbaproject.ReadWorkbookReferenceInventory(savedReferenceWorkbook(t, dir))
	if err != nil {
		t.Fatal(err)
	}
	body, err := json.MarshalIndent(inventory, "", "  ")
	if err != nil {
		t.Fatal(err)
	}
	body = append(body, '\n')
	limit := int64(len(body))
	path := filepath.Join(dir, "accepted.json")
	if err := writeNewReviewFileWithinLimit(path, body, limit); checkReferenceFileWrites() != nil {
		if !errors.Is(err, checkReferenceFileWrites()) {
			t.Fatalf("unsupported output not refused: %v", err)
		}
		if _, err := os.Lstat(path); !os.IsNotExist(err) {
			t.Fatal("unsupported output created a file")
		}
		// The consumer bound remains independently testable without publishing.
		if got, err := readSavedReferenceReview(bytes.NewReader(body), limit); err != nil || !bytes.Equal(got, body) {
			t.Fatal("exact consumer bound changed")
		}
		if _, err := readSavedReferenceReview(bytes.NewReader(body), limit-1); err == nil {
			t.Fatal("oversized consumer input accepted")
		}
		return
	} else if err != nil {
		t.Fatal(err)
	}
	f, err := os.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	got, readErr := readSavedReferenceReview(f, limit)
	_ = f.Close()
	if readErr != nil || !bytes.Equal(got, body) {
		t.Fatalf("exact-bound handoff failed: %v", readErr)
	}
	if _, err := vbaproject.DecodeReviewedInventory(got); err != nil {
		t.Fatal(err)
	}
	rejected := filepath.Join(dir, "rejected.json")
	if err := writeNewReviewFileWithinLimit(rejected, body, limit-1); err == nil {
		t.Error("producer published JSON rejected by consumer")
	}
	if _, err := os.Stat(rejected); !os.IsNotExist(err) {
		t.Error("oversized review was published")
	}
	if _, err := readSavedReferenceReview(bytes.NewReader(body), limit-1); err == nil {
		t.Fatal("consumer accepted oversized JSON")
	}
}

func TestSavedReferencesHintLiteralPaths(t *testing.T) {
	original := hostOS
	t.Cleanup(func() { hostOS = original })
	for _, tc := range []struct{ os, path, want string }{
		{"windows", "a'b $HOME;[]", "'a''b $HOME;[]'"},
		{"windows", "a\u2019b", "'a\u2019\u2019b'"},
		{"linux", "a'b $HOME;[]", "'a'\"'\"'b $HOME;[]'"},
		{"darwin", "a b", "'a b'"},
	} {
		hostOS = func() string { return tc.os }
		if got := quoteReferenceHintPath(tc.path); got != tc.want {
			t.Errorf("%s: %q want %q", tc.os, got, tc.want)
		}
		got := savedReferencesInspectHint(tc.path)
		if tc.os == "darwin" {
			if !strings.Contains(got, "--path "+tc.want+" --json") || strings.Contains(got, "--out") || !strings.Contains(got, "privately") {
				t.Fatal(got)
			}
		} else if !strings.Contains(got, "--path "+tc.want+" --out 'references.json'") {
			t.Fatal(got)
		}
	}
}

func TestSavedReferencesPrintedInventoryArgument(t *testing.T) {
	t.Setenv("XLFLOW_WSL", "0")
	dir := t.TempDir()
	path := savedReferenceWorkbook(t, dir)
	out, err := savedReferenceCommand(t, dir, "inspect", "references", "--path", path, "--out", "my refs.json", "--json")
	if checkReferenceFileWrites() != nil {
		if err == nil || !strings.Contains(out, "saved_references_output_unsupported") || !strings.Contains(out, "manually") {
			t.Fatalf("unsupported output guidance missing: %s %v", out, err)
		}
		return
	}
	if err != nil {
		t.Fatalf("%s %v", out, err)
	}
	var payload struct {
		Logs []string `json:"logs"`
	}
	if err := json.Unmarshal([]byte(out), &payload); err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(strings.Join(payload.Logs, "\n"), "--inventory 'my refs.json'") {
		t.Fatal("printed inventory path has no shell argument boundary")
	}
}
