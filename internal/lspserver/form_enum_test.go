package lspserver

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"
	"unicode/utf16"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/tliron/glsp"
	protocol "github.com/tliron/glsp/protocol_3_16"
)

func TestOrdinaryFormEnumPublishedLifecycle(t *testing.T) {
	root := t.TempDir()
	if err := os.CopyFS(root, os.DirFS(filepath.Join("..", "..", "testdata", "userform-normal-workflow"))); err != nil {
		t.Fatal(err)
	}
	helper := filepath.Join(root, "src", "modules", "Globals.bas")
	const globals = "Attribute VB_Name = \"Globals\"\nOption Explicit\n"
	if err := os.MkdirAll(filepath.Dir(helper), 0755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(helper, []byte(globals), 0644); err != nil {
		t.Fatal(err)
	}
	cfg := config.Default()
	cfg.Analyze.DetectErrorSuppressionPropagation = false // VBA237 cannot gate VB093 refresh.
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
	base := filepath.Join(root, "src", "forms")
	uri := protocol.DocumentUri(pathToFileURI(filepath.Join(base, "code", "Dialog.bas")))
	specPath := filepath.Join(base, "specs", "Dialog.yaml")
	specURI := protocol.DocumentUri(pathToFileURI(specPath))
	spec, err := os.ReadFile(specPath)
	if err != nil {
		t.Fatal(err)
	}
	results := make(chan protocol.PublishDiagnosticsParams, 64)
	ctx := &glsp.Context{Notify: func(method string, params any) {
		if method == string(protocol.ServerTextDocumentPublishDiagnostics) {
			results <- params.(protocol.PublishDiagnosticsParams)
		}
	}}
	const typo = "fmShowDropButtonAlways"
	prefix := " Debug.Print \"é😀\": Me.ComboBox1.ShowDropButtonWhen = "
	source := "Option Explicit\nPrivate Sub UserForm_Initialize()\n" + prefix + typo + "\nEnd Sub\n"
	wait := func(want bool) {
		t.Helper()
		timer := time.NewTimer(15 * time.Second)
		defer timer.Stop()
		var latest []protocol.Diagnostic
		for {
			select {
			case p := <-results:
				if p.URI != uri {
					continue
				}
				latest = p.Diagnostics
				count := 0
				for _, d := range latest {
					if d.Code == nil {
						continue
					}
					if d.Code.Value == "VB029" {
						t.Fatalf("unexpected VB029: %+v", d)
					}
					if d.Code.Value != "VB093" {
						continue
					}
					count++
					start := uint32(len(utf16.Encode([]rune(prefix))))
					if d.Range.Start.Line != 2 || d.Range.Start.Character != start || d.Range.End.Character != start+uint32(len(typo)) || d.Severity == nil || *d.Severity != protocol.DiagnosticSeverityWarning || !strings.Contains(d.Message, "fmShowDropButtonWhenAlways") {
						t.Fatalf("suggestion: %+v", d)
					}
				}
				if count > 1 {
					t.Fatalf("duplicates: %+v", latest)
				}
				if (count == 1) == want {
					return
				}
			case <-timer.C:
				t.Fatalf("want VB093=%v, got %+v", want, latest)
			}
		}
	}
	open := func(u protocol.DocumentUri, text string) {
		t.Helper()
		if err := s.didOpen(ctx, &protocol.DidOpenTextDocumentParams{TextDocument: protocol.TextDocumentItem{URI: u, LanguageID: "vba", Version: 1, Text: text}}); err != nil {
			t.Fatal(err)
		}
	}
	checkAction := func(want bool) {
		t.Helper()
		start := uint32(len(utf16.Encode([]rune(prefix))))
		rng := protocol.Range{Start: protocol.Position{Line: 2, Character: start}, End: protocol.Position{Line: 2, Character: start + uint32(len(typo))}}
		all, err := s.codeAction(ctx, &protocol.CodeActionParams{TextDocument: protocol.TextDocumentIdentifier{URI: uri}, Range: rng, Context: protocol.CodeActionContext{Only: []protocol.CodeActionKind{"source.fixAll"}}})
		if err != nil {
			t.Fatal(err)
		}
		for _, action := range all.([]protocol.CodeAction) {
			if action.Title == "Replace with fmShowDropButtonWhenAlways" {
				t.Fatal("VB093 offered in Fix All")
			}
		}
		result, err := s.codeAction(ctx, &protocol.CodeActionParams{TextDocument: protocol.TextDocumentIdentifier{URI: uri}, Range: rng, Context: protocol.CodeActionContext{Only: []protocol.CodeActionKind{protocol.CodeActionKindQuickFix}}})
		if err != nil {
			t.Fatal(err)
		}
		count := 0
		for _, action := range result.([]protocol.CodeAction) {
			if action.Title != "Replace with fmShowDropButtonWhenAlways" {
				continue
			}
			count++
			edits := action.Edit.Changes[uri]
			if len(edits) != 1 || edits[0].Range != rng || edits[0].NewText != "fmShowDropButtonWhenAlways" {
				t.Fatalf("edits: %+v", edits)
			}
		}
		if (count == 1) != want {
			t.Fatalf("want enum action %v, got %+v", want, result)
		}
	}
	helperURI := protocol.DocumentUri(pathToFileURI(helper))
	open(helperURI, globals)
	open(uri, source)
	wait(true)
	checkAction(true)
	open(specURI, strings.ReplaceAll(string(spec), "type: ComboBox", "type: TextBox"))
	wait(false)
	checkAction(false)
	if err := s.didClose(ctx, &protocol.DidCloseTextDocumentParams{TextDocument: protocol.TextDocumentIdentifier{URI: specURI}}); err != nil {
		t.Fatal(err)
	}
	wait(true)
	checkAction(true)
	change := func(version int32, text string) {
		t.Helper()
		if err := s.didChange(ctx, &protocol.DidChangeTextDocumentParams{
			TextDocument:   protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: helperURI}, Version: version},
			ContentChanges: []any{protocol.TextDocumentContentChangeEventWhole{Text: text}},
		}); err != nil {
			t.Fatal(err)
		}
	}
	change(2, globals+"Public Const "+typo+" As Long = 1\n")
	checkAction(false)
	wait(false)
	checkAction(false)
	change(3, globals)
	wait(true)
	checkAction(true)
}
