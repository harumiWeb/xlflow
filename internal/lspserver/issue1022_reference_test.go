package lspserver

import (
	"context"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/tliron/glsp"
	protocol "github.com/tliron/glsp/protocol_3_16"
)

func TestIssue1022PublishedReferencesAndUnsavedSibling(t *testing.T) {
	root := t.TempDir()
	metadata := t.TempDir()
	cfg := config.Default()
	cfg.Semantic = refmetadata.WriteGuarded(t, metadata)
	cfg.Analyze.DetectErrorSuppressionPropagation = false
	mainPath := filepath.Join(root, cfg.Src.Modules, "Main.bas")
	helperPath := filepath.Join(root, cfg.Src.Modules, "Helper.bas")
	mainSource := `Attribute VB_Name = "Main"
Option Explicit
Public Sub Example()
    Dim x As Variant
    x = fmShowDropButtonAlways
    x = UndefinedConstXYZ
    Debug.Print "日本語", AlsoUndefined
    Debug.Print GuardOnly
    y = 1
End Sub
`
	helperSource := "Attribute VB_Name = \"Helper\"\nOption Explicit\n"
	if err := os.MkdirAll(filepath.Dir(mainPath), 0700); err != nil {
		t.Fatal(err)
	}
	for path, source := range map[string]string{mainPath: mainSource, helperPath: helperSource} {
		if err := os.WriteFile(path, []byte(source), 0600); err != nil {
			t.Fatal(err)
		}
	}
	s, cleanup, err := New(Options{RootDir: root, Config: cfg, TypeDBDir: metadata})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	if err := s.analysis.waitReady(); err != nil {
		t.Fatal(err)
	}
	s.diagnosticsDebounce = time.Millisecond
	mainURI := protocol.DocumentUri(pathToFileURI(mainPath))
	helperURI := protocol.DocumentUri(pathToFileURI(helperPath))
	results := make(chan protocol.PublishDiagnosticsParams, 64)
	ctx := &glsp.Context{Notify: func(method string, params any) {
		if method == string(protocol.ServerTextDocumentPublishDiagnostics) {
			select {
			case results <- params.(protocol.PublishDiagnosticsParams):
			case <-t.Context().Done():
			}
		}
	}}
	wait := func(want int) {
		t.Helper()
		deadline, cancel := context.WithTimeout(t.Context(), time.Minute)
		defer cancel()
		var latest []protocol.Diagnostic
		for {
			select {
			case params := <-results:
				if params.URI != mainURI {
					continue
				}
				latest = params.Diagnostics
				count := 0
				for _, d := range latest {
					if d.Code != nil && d.Code.Value == "VB029" {
						count++
						if d.Severity == nil || *d.Severity != protocol.DiagnosticSeverityError {
							t.Fatalf("non-error VB029=%+v", d)
						}
						if strings.Contains(d.Message, "Variable AlsoUndefined ") {
							wantStart := len([]rune("    Debug.Print \"日本語\", "))
							if d.Range.Start.Line != 6 || d.Range.Start.Character != uint32(wantStart) || d.Range.End.Character != uint32(wantStart+len("AlsoUndefined")) {
								t.Fatalf("Unicode range drift: %+v", d)
							}
						}
					}
				}
				if count == want {
					return
				}
			case <-deadline.Done():
				t.Fatalf("want %d VB029, latest=%+v", want, latest)
			}
		}
	}
	open := func(uri protocol.DocumentUri, text string) {
		t.Helper()
		if err := s.didOpen(ctx, &protocol.DidOpenTextDocumentParams{TextDocument: protocol.TextDocumentItem{URI: uri, LanguageID: "vba", Version: 1, Text: text}}); err != nil {
			t.Fatal(err)
		}
	}
	change := func(uri protocol.DocumentUri, text string, version int32) {
		t.Helper()
		if err := s.didChange(ctx, &protocol.DidChangeTextDocumentParams{TextDocument: protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: uri}, Version: version}, ContentChanges: []any{protocol.TextDocumentContentChangeEventWhole{Text: text}}}); err != nil {
			t.Fatal(err)
		}
	}
	open(helperURI, helperSource)
	open(mainURI, mainSource)
	wait(4)
	change(helperURI, helperSource+"Public Const AlsoUndefined As Long = 1\n", 2)
	wait(3)
	change(helperURI, helperSource+"Private Const AlsoUndefined As Long = 1\n", 3)
	wait(4)
	change(helperURI, helperSource+"Public Const AlsoUndefined As Long = 1\n", 4)
	wait(3)
	if err := s.didClose(ctx, &protocol.DidCloseTextDocumentParams{TextDocument: protocol.TextDocumentIdentifier{URI: helperURI}}); err != nil {
		t.Fatal(err)
	}
	wait(4)
	if body, err := os.ReadFile(helperPath); err != nil || string(body) != helperSource {
		t.Fatalf("sibling was saved unexpectedly: %q %v", body, err)
	}
	if caller, err := s.docs.getOrRead(string(mainURI)); err != nil || caller.Version != 1 || caller.Source != mainSource {
		t.Fatalf("caller must remain unedited: version=%d err=%v", caller.Version, err)
	}
}

func TestIssue1022ReviewActualLSPParity(t *testing.T) {
	for _, tc := range refmetadata.ReviewCases() {
		t.Run(tc.Name, func(t *testing.T) {
			root, metadata := t.TempDir(), t.TempDir()
			cfg := config.Default()
			cfg.Semantic = refmetadata.Write(t, metadata, true)
			for name, source := range map[string]string{"Main.bas": tc.Main, "Helper.bas": tc.Helper} {
				if source == "" {
					continue
				}
				path := filepath.Join(root, cfg.Src.Modules, name)
				if err := os.MkdirAll(filepath.Dir(path), 0700); err != nil {
					t.Fatal(err)
				}
				if err := os.WriteFile(path, []byte(source), 0600); err != nil {
					t.Fatal(err)
				}
			}
			s, cleanup, err := New(Options{RootDir: root, Config: cfg, TypeDBDir: metadata})
			if err != nil {
				t.Fatal(err)
			}
			defer cleanup()
			if err := s.analysis.waitReady(); err != nil {
				t.Fatal(err)
			}
			s.diagnosticsDebounce, s.diagnosticsFullIdleDelay = 0, 0
			f := &referenceEditFixture{s: s, uri: protocol.DocumentUri(pathToFileURI(filepath.Join(root, cfg.Src.Modules, "Main.bas"))), results: make(chan referencePublication, 16), want: len(tc.Missing)}
			original := s.projectDiagnosticsRequest
			s.projectDiagnosticsRequest = func(ctx context.Context, request intel.DiagnosticRequest, project intel.ProjectAnalysisSnapshot) intel.DiagnosticResult {
				result := original(ctx, request, project)
				f.fullVersion.Store(request.Document.Version)
				return result
			}
			f.ctx = &glsp.Context{Notify: func(method string, params any) {
				if method == string(protocol.ServerTextDocumentPublishDiagnostics) {
					select {
					case f.results <- referencePublication{params: params.(protocol.PublishDiagnosticsParams), fullVersion: f.fullVersion.Load()}:
					case <-t.Context().Done():
					}
				}
			}}
			if err := s.didOpen(f.ctx, &protocol.DidOpenTextDocumentParams{TextDocument: protocol.TextDocumentItem{URI: f.uri, LanguageID: "vba", Version: 1, Text: tc.Main}}); err != nil {
				t.Fatal(err)
			}
			params := f.wait(t, 1)
			seen := map[string]bool{}
			for _, diag := range params.Diagnostics {
				if diag.Code == nil || diag.Code.Value != "VB029" {
					continue
				}
				name := strings.TrimPrefix(strings.Split(diag.Message, " is not declared")[0], "Variable ")
				if seen[name] {
					t.Fatalf("duplicate %s", name)
				}
				seen[name] = true
				line := strings.Split(tc.Main, "\n")[diag.Range.Start.Line]
				start := strings.Index(line, name)
				if start < 0 || diag.Range.Start.Character != uint32(len([]rune(line[:start]))) || diag.Range.End.Character != uint32(len([]rune(line[:start+len(name)]))) || diag.Severity == nil || *diag.Severity != protocol.DiagnosticSeverityError {
					t.Fatalf("range/severity=%+v", diag)
				}
			}
			for _, name := range tc.Missing {
				if !seen[name] {
					t.Errorf("omitted %s; got=%v", name, seen)
				}
			}
		})
	}
}
