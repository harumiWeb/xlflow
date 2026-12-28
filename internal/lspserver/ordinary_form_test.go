package lspserver

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
	"unicode/utf16"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/tliron/glsp"
	protocol "github.com/tliron/glsp/protocol_3_16"
)

func TestOrdinaryFormDesignerOverlayLifecycle(t *testing.T) {
	for _, rootKind := range []string{"relative", "absolute inside", "absolute outside"} {
		t.Run(rootKind, func(t *testing.T) { testOrdinaryFormDesignerOverlayLifecycle(t, rootKind) })
	}
}

func testOrdinaryFormDesignerOverlayLifecycle(t *testing.T, rootKind string) {
	root := t.TempDir()
	if err := os.CopyFS(root, os.DirFS(filepath.Join("..", "..", "testdata", "userform-normal-workflow"))); err != nil {
		t.Fatal(err)
	}
	cfg := config.Default()
	formsRoot := filepath.Join(root, "src", "forms")
	if rootKind == "absolute outside" {
		outside := filepath.Join(t.TempDir(), "forms")
		if err := os.Rename(formsRoot, outside); err != nil {
			t.Fatal(err)
		}
		formsRoot = outside
	}
	if rootKind != "relative" {
		cfg.Src.Forms = formsRoot
	}
	s, cleanup, err := New(Options{RootDir: root, Config: cfg, PortableOnly: true, TypeDBDir: t.TempDir()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	if _, err := s.initialize(nil, &protocol.InitializeParams{}); err != nil {
		t.Fatal(err)
	}
	if err := s.initialized(nil, nil); err != nil {
		t.Fatal(err)
	}
	if err := s.analysis.waitReady(); err != nil {
		t.Fatal(err)
	}
	codePath := filepath.Join(formsRoot, "code", "Dialog.bas")
	specPath := filepath.Join(formsRoot, "specs", "Dialog.yaml")
	codeURI, specURI := pathToFileURI(codePath), pathToFileURI(specPath)
	code, err := os.ReadFile(codePath)
	if err != nil {
		t.Fatal(err)
	}
	spec, err := os.ReadFile(specPath)
	if err != nil {
		t.Fatal(err)
	}
	line := " Debug.Print \"é😀\": Me.ComboBox1.ShowDropButtonWhen = fmShowDropButtonWhenAlways"
	source := "Option Explicit\nPrivate Sub UserForm_Initialize()\n" + line + "\nEnd Sub\n"
	if _, err := s.docs.open(codeURI, source, 1); err != nil {
		t.Fatal(err)
	}
	start := len(utf16.Encode([]rune(line[:strings.Index(line, "ShowDropButtonWhen")])))
	params := protocol.TextDocumentPositionParams{TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(codeURI)}, Position: protocol.Position{Line: 2, Character: protocol.UInteger(start + 2)}}
	hover := func(want bool) {
		t.Helper()
		h, err := s.hover(nil, &protocol.HoverParams{TextDocumentPositionParams: params})
		if err != nil || (h != nil) != want {
			t.Fatalf("hover=%+v err=%v want=%v", h, err, want)
		}
		if want && (h.Range.Start.Character != protocol.UInteger(start) || h.Range.End.Character != protocol.UInteger(start+len("ShowDropButtonWhen"))) {
			t.Fatalf("UTF16 hover range = %+v", h.Range)
		}
	}
	hover(true)
	ctx := &glsp.Context{Notify: func(string, any) {}}
	s.refreshFormDependents(ctx, specPath)
	s.diagMu.Lock()
	dependentScheduled := s.diagStates[codeURI] != nil
	s.diagMu.Unlock()
	if !dependentScheduled {
		t.Fatal("Designer refresh did not schedule the open sidecar")
	}
	result, err := s.completion(nil, &protocol.CompletionParams{TextDocumentPositionParams: params})
	if err != nil || !hasCompletionLabel(result.(protocol.CompletionList).Items, "ShowDropButtonWhen") {
		t.Fatalf("ordinary completion=%+v err=%v", result, err)
	}
	// Current Designer changes take effect without saving or hashes/manifests.
	changed := strings.ReplaceAll(string(spec), "type: ComboBox", "type: TextBox")
	if _, err := s.docs.open(specURI, changed, 1); err != nil {
		t.Fatal(err)
	}
	hover(false)
	if _, err := s.docs.change(specURI, string(spec), 2); err != nil {
		t.Fatal(err)
	}
	hover(true)
	if _, err := s.docs.change(specURI, "invalid: [", 3); err != nil {
		t.Fatal(err)
	}
	hover(false)
	s.docs.close(specURI)
	hover(true)
	// A saved Designer watcher update uses the same configured absolute root,
	// and closing an overlay does not retain stale control types.
	for _, saved := range []string{changed, string(spec)} {
		if err := os.WriteFile(specPath, []byte(saved), 0644); err != nil {
			t.Fatal(err)
		}
		if err := s.didChangeWatchedFiles(ctx, &protocol.DidChangeWatchedFilesParams{Changes: []protocol.FileEvent{{URI: protocol.DocumentUri(specURI), Type: protocol.FileChangeTypeChanged}}}); err != nil {
			t.Fatal(err)
		}
		hover(saved == string(spec))
	}
	if _, err := s.docs.open(specURI, changed, 1); err != nil {
		t.Fatal(err)
	}
	hover(false)
	s.docs.close(specURI)
	s.docs.close(codeURI)
	if _, err := s.docs.open(codeURI, string(code), 1); err != nil {
		t.Fatal(err)
	}
	params.Position = protocol.Position{Line: 3, Character: 25}
	h, err := s.hover(nil, &protocol.HoverParams{TextDocumentPositionParams: params})
	if err != nil || h == nil || !strings.Contains(h.Contents.(protocol.MarkupContent).Value, "ShowDropButtonWhen") {
		t.Fatalf("reopen=%+v,%v", h, err)
	}
}
