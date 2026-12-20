package lspserver

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"net"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"sync"
	"testing"
	"time"

	"github.com/harumiWeb/xlflow/internal/analyze/semanticquery"
	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/sourcegraph/jsonrpc2"
	"github.com/tliron/glsp"
	protocol "github.com/tliron/glsp/protocol_3_16"
)

const (
	jsonrpcDiagnosticsWaitTimeout = 10 * time.Second
	jsonrpcIntegrationTimeout     = 15 * time.Second
)

func TestCheckLoadsBuiltinDatabase(t *testing.T) {
	if err := Check(Options{RootDir: t.TempDir(), Config: config.Default()}); err != nil {
		t.Fatal(err)
	}
}

func TestNewLoadsGeneratedTypeDatabaseWhenPresent(t *testing.T) {
	typeDBDir := t.TempDir()
	if err := os.WriteFile(filepath.Join(typeDBDir, "vendor.generated.json"), []byte(`{
  "types": [
    {
      "name": "Vendor.Widget",
      "library": "Vendor",
      "kind": "class",
      "properties": [{ "name": "Name", "return_type": "String" }]
    }
  ]
}`), 0o644); err != nil {
		t.Fatal(err)
	}

	server, cleanup, err := New(Options{RootDir: t.TempDir(), Config: config.Default(), TypeDBDir: typeDBDir})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	if typ, ok := server.db.ResolveType("Vendor.Widget"); !ok || typ.Name != "Vendor.Widget" {
		t.Fatalf("generated type missing: %+v, %v", typ, ok)
	}
	if member, ok := server.db.ResolveMember("Vendor.Widget", "Name"); !ok || member.ReturnType != "String" {
		t.Fatalf("generated member missing: %+v, %v", member, ok)
	}
}

func TestHoverIncludesDocumentationForOpenDocumentProcedure(t *testing.T) {
	root := t.TempDir()
	path := filepath.Join(root, "Main.bas")
	source := `Option Explicit
''' Target documentation.
Public Sub Target()
End Sub

Public Sub Caller()
    Call Target
End Sub
`
	server, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	uri := pathToFileURI(path)
	if _, err := server.docs.open(uri, source, 1); err != nil {
		t.Fatal(err)
	}
	line := "    Call Target"
	hover, err := server.hover(nil, &protocol.HoverParams{TextDocumentPositionParams: protocol.TextDocumentPositionParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
		Position:     protocol.Position{Line: 6, Character: protocol.UInteger(strings.Index(line, "Target") + 2)},
	}})
	if err != nil {
		t.Fatal(err)
	}
	if hover == nil {
		t.Fatal("hover = nil")
		return
	}
	contents, ok := hover.Contents.(protocol.MarkupContent)
	if !ok || !strings.Contains(contents.Value, "Target documentation.") {
		t.Fatalf("hover contents = %#v, want target documentation", hover.Contents)
	}
}

func TestWorkspaceOverlayReusesDeclarationSnapshotForSemanticAnalysis(t *testing.T) {
	root := t.TempDir()
	path := filepath.Join(root, "src", "modules", "Main.bas")
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	source := "Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Main()\nEnd Sub\n"
	if err := os.WriteFile(path, []byte(source), 0o644); err != nil {
		t.Fatal(err)
	}
	server, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	doc := intel.Document{URI: pathToFileURI(path), Path: path, Source: source, Version: 1}
	declarations, normalized, included, err := server.analyzeWorkspaceOverlayDeclarations(context.Background(), doc)
	if err != nil || !included {
		t.Fatalf("declaration overlay = included:%v err:%v", included, err)
	}
	if len(declarations.symbols) == 0 {
		t.Fatal("declaration overlay returned no symbols")
	}
	if normalized.Snapshot == nil || normalized.Snapshot == doc.Snapshot {
		t.Fatalf("declaration snapshot = %p, want a normalized owned snapshot", normalized.Snapshot)
	}
	defer normalized.Snapshot.Retire()
	parses := normalized.Snapshot.ParseCount()
	if _, semanticIncluded, err := server.analyzeWorkspaceOverlay(context.Background(), normalized); err != nil || !semanticIncluded {
		t.Fatalf("semantic overlay = included:%v err:%v", semanticIncluded, err)
	}
	if got := normalized.Snapshot.ParseCount(); got != parses {
		t.Fatalf("overlay snapshot parse count = %d, want unchanged %d", got, parses)
	}
}

func TestFileURIPathRoundTripWithEscapedJapanesePath(t *testing.T) {
	path := filepath.Join(t.TempDir(), "日本 語#%dir", "Main.bas")
	uri := pathToFileURI(path)
	if !strings.HasPrefix(uri, "file:") {
		t.Fatalf("uri = %q, want file URI", uri)
	}

	got, err := fileURIToPath(uri)
	if err != nil {
		t.Fatal(err)
	}
	if normalizePathKey(got) != normalizePathKey(path) {
		t.Fatalf("roundtrip path = %q, want %q via %q", got, path, uri)
	}
}

func TestFileURIPathRoundTripWithWindowsUNCPath(t *testing.T) {
	if runtime.GOOS != "windows" {
		t.Skip("Windows UNC path handling is OS-specific")
	}
	path := `\\server\share\日本 語#%dir\Main.bas`
	uri := pathToFileURI(path)
	if !strings.HasPrefix(uri, "file://server/share/") {
		t.Fatalf("uri = %q, want UNC file URI with host and share", uri)
	}
	if strings.Contains(uri, "#") || strings.Contains(uri, "%dir") {
		t.Fatalf("uri = %q, want escaped special characters", uri)
	}

	got, err := fileURIToPath(uri)
	if err != nil {
		t.Fatal(err)
	}
	if normalizePathKey(got) != normalizePathKey(path) {
		t.Fatalf("roundtrip path = %q, want %q via %q", got, path, uri)
	}
}

func TestDocumentsOverlayNormalizesWindowsDriveLetterCase(t *testing.T) {
	if runtime.GOOS != "windows" {
		t.Skip("Windows drive-letter normalization is OS-specific")
	}
	root := `C:\work`
	docs := newDocuments(root)
	upper := "file:///C:/work/src/modules/Main.bas"
	lower := "file:///c:/work/src/modules/Main.bas"

	if _, err := docs.open(upper, "Option Explicit\nSub UpperName()\nEnd Sub\n"); err != nil {
		t.Fatal(err)
	}
	changed, err := docs.change(lower, "Option Explicit\nSub LowerName()\nEnd Sub\n")
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(changed.Source, "LowerName") {
		t.Fatalf("changed source was not stored through normalized key: %q", changed.Source)
	}
	if len(docs.openDocuments()) != 1 {
		t.Fatalf("open documents = %d, want 1", len(docs.openDocuments()))
	}
}

func TestDocumentsOverlayUsesUnsavedChangesAndClearsOnClose(t *testing.T) {
	root := t.TempDir()
	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	docs := newDocuments(root)

	opened, err := docs.open(uri, "Option Explicit\nSub OldName()\nEnd Sub\n")
	if err != nil {
		t.Fatal(err)
	}
	if opened.ModuleKind != "standard" {
		t.Fatalf("module kind = %q, want standard", opened.ModuleKind)
	}

	changed, err := docs.change(uri, "Option Explicit\nSub NewName()\nEnd Sub\n")
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(changed.Source, "NewName") {
		t.Fatalf("changed source was not stored: %q", changed.Source)
	}
	if len(docs.openDocuments()) != 1 {
		t.Fatalf("open documents = %d, want 1", len(docs.openDocuments()))
	}

	docs.close(uri)
	if len(docs.openDocuments()) != 0 {
		t.Fatalf("open documents = %d, want 0 after close", len(docs.openDocuments()))
	}
}

func TestDocumentsClassifyWorkbookModulesAsDocument(t *testing.T) {
	root := t.TempDir()
	cfg := config.Default()
	path := filepath.Join(root, cfg.Src.Workbook, "Sheet1.bas")
	docs := newDocuments(root, cfg.Src.Forms, cfg.Src.Workbook)

	doc, err := docs.open(pathToFileURI(path), "Option Explicit\nPrivate Sub Worksheet_Activate()\nEnd Sub\n")
	if err != nil {
		t.Fatal(err)
	}
	if doc.ModuleKind != "document" {
		t.Fatalf("module kind = %q, want document", doc.ModuleKind)
	}
}

func TestWorkspaceSymbolCacheUsesOpenDocumentOverlay(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(moduleDir, "Main.bas")
	if err := os.WriteFile(path, []byte("Option Explicit\nSub SavedName()\nEnd Sub\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	uri := pathToFileURI(path)
	ctx := &glsp.Context{Notify: func(string, any) {}}
	if err := s.didOpen(ctx, &protocol.DidOpenTextDocumentParams{TextDocument: protocol.TextDocumentItem{
		URI: protocol.DocumentUri(uri), Version: 1, Text: "Option Explicit\nSub OpenName()\nEnd Sub\n",
	}}); err != nil {
		t.Fatal(err)
	}
	waitForWorkspaceSymbol(t, s.analysis, "OpenName")
	openSymbols, err := s.workspaceSymbol(nil, &protocol.WorkspaceSymbolParams{Query: "OpenName"})
	if err != nil {
		t.Fatal(err)
	}
	if !hasWorkspaceSymbol(openSymbols, "OpenName") {
		t.Fatalf("open document symbol missing: %+v", openSymbols)
	}
	savedSymbols, err := s.workspaceSymbol(nil, &protocol.WorkspaceSymbolParams{Query: "SavedName"})
	if err != nil {
		t.Fatal(err)
	}
	if hasWorkspaceSymbol(savedSymbols, "SavedName") {
		t.Fatalf("saved symbol should be hidden by open document overlay: %+v", savedSymbols)
	}

	if err := s.didChange(ctx, &protocol.DidChangeTextDocumentParams{
		TextDocument:   protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)}, Version: 2},
		ContentChanges: []any{protocol.TextDocumentContentChangeEvent{Text: "Option Explicit\nSub ChangedName()\nEnd Sub\n"}},
	}); err != nil {
		t.Fatal(err)
	}
	waitForWorkspaceSymbol(t, s.analysis, "ChangedName")
	changedSymbols, err := s.workspaceSymbol(nil, &protocol.WorkspaceSymbolParams{Query: "ChangedName"})
	if err != nil {
		t.Fatal(err)
	}
	if !hasWorkspaceSymbol(changedSymbols, "ChangedName") {
		t.Fatalf("changed open document symbol missing: %+v", changedSymbols)
	}
	oldOpenSymbols, err := s.workspaceSymbol(nil, &protocol.WorkspaceSymbolParams{Query: "OpenName"})
	if err != nil {
		t.Fatal(err)
	}
	if hasWorkspaceSymbol(oldOpenSymbols, "OpenName") {
		t.Fatalf("stale open document symbol should be invalidated by source change: %+v", oldOpenSymbols)
	}
}

func TestNewCreatesLogFileWithoutStartingServer(t *testing.T) {
	root := t.TempDir()
	logPath := filepath.Join(".xlflow", "lsp.log")
	_, cleanup, err := New(Options{RootDir: root, Config: config.Default(), LogFile: logPath})
	if err != nil {
		t.Fatal(err)
	}
	cleanup()

	if _, err := os.Stat(filepath.Join(root, logPath)); err != nil {
		t.Fatal(err)
	}
}

func TestNewOwnsSemanticQueryStorePerServer(t *testing.T) {
	first, firstCleanup, err := New(Options{RootDir: t.TempDir(), Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer firstCleanup()
	second, secondCleanup, err := New(Options{RootDir: t.TempDir(), Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer secondCleanup()
	if first.semanticQueries == nil || second.semanticQueries == nil {
		t.Fatal("server semantic query store is nil")
	}
	if first.semanticQueries == second.semanticQueries {
		t.Fatal("servers share a semantic query store")
	}
	if first.semanticQueries == semanticquery.DefaultStore() || second.semanticQueries == semanticquery.DefaultStore() {
		t.Fatal("LSP server uses the process-global semantic query store")
	}
}

func TestCompletionReturnsMemberCandidatesFromOpenDocument(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nSub Test()\n    Worksheets(\"Input\").Ra\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}

	result, err := s.completion(nil, &protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 2, Character: 27},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	list, ok := result.(protocol.CompletionList)
	if !ok {
		t.Fatalf("completion result = %T, want CompletionList", result)
	}
	if !hasCompletionItem(list.Items, "Range") {
		t.Fatalf("Range completion missing: %+v", list.Items)
	}
}

func TestCompletionReturnsModuleProcedureCandidates(t *testing.T) {
	root := t.TempDir()
	moduleDir := filepath.Join(root, "src", "modules")
	if err := os.MkdirAll(moduleDir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(moduleDir, "Utils.bas"), []byte(`Attribute VB_Name = "Utils"
Option Explicit
Public Function BuildName() As String
End Function
`), 0o644); err != nil {
		t.Fatal(err)
	}

	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(moduleDir, "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nSub Test()\n    Utils.Bu\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}
	if err := s.analysis.waitReady(); err != nil {
		t.Fatal(err)
	}

	result, err := s.completion(nil, &protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 2, Character: 12},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	list, ok := result.(protocol.CompletionList)
	if !ok {
		t.Fatalf("completion result = %T, want CompletionList", result)
	}
	if !hasCompletionItem(list.Items, "BuildName") {
		t.Fatalf("Utils.BuildName completion missing: %+v", list.Items)
	}
}

func TestCompletionReturnsModuleDeclarationSnippet(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\n\nPu\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}

	result, err := s.completion(nil, &protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 2, Character: 2},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	list, ok := result.(protocol.CompletionList)
	if !ok {
		t.Fatalf("completion result = %T, want CompletionList", result)
	}
	item, ok := findCompletionItem(list.Items, "Public Sub")
	if !ok {
		t.Fatalf("Public Sub completion missing: %+v", list.Items)
	}
	if item.InsertText == nil || !strings.Contains(*item.InsertText, "End Sub") {
		t.Fatalf("Public Sub insert text = %+v, want snippet with End Sub", item.InsertText)
	}
	if item.InsertTextFormat == nil || *item.InsertTextFormat != protocol.InsertTextFormatSnippet {
		t.Fatalf("Public Sub insert text format = %+v, want snippet", item.InsertTextFormat)
	}

	if _, err := s.docs.change(uri, "Option Explicit\n\nPublic S\n"); err != nil {
		t.Fatal(err)
	}
	result, err = s.completion(nil, &protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 2, Character: 8},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	list, ok = result.(protocol.CompletionList)
	if !ok {
		t.Fatalf("completion result = %T, want CompletionList", result)
	}
	item, ok = findCompletionItem(list.Items, "Public Sub")
	if !ok {
		t.Fatalf("Public Sub completion missing for multi-word prefix: %+v", list.Items)
	}
	edit, ok := item.TextEdit.(protocol.TextEdit)
	if !ok {
		t.Fatalf("Public Sub text edit = %T, want TextEdit", item.TextEdit)
	}
	if edit.Range.Start.Character != 0 || edit.Range.End.Character != 8 || !strings.Contains(edit.NewText, "End Sub") {
		t.Fatalf("Public Sub text edit = %+v, want replacement for typed prefix", edit)
	}
}

func TestCompletionReturnsRubberduckAnnotationSnippet(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\n'@D\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}

	result, err := s.completion(nil, &protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 1, Character: 3},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	list, ok := result.(protocol.CompletionList)
	if !ok {
		t.Fatalf("completion result = %T, want CompletionList", result)
	}
	item, ok := findCompletionItem(list.Items, "@Description")
	if !ok {
		t.Fatalf("@Description completion missing: %+v", list.Items)
	}
	if item.InsertTextFormat == nil || *item.InsertTextFormat != protocol.InsertTextFormatSnippet {
		t.Fatalf("@Description insert text format = %+v, want snippet", item.InsertTextFormat)
	}
	edit, ok := item.TextEdit.(protocol.TextEdit)
	if !ok {
		t.Fatalf("@Description text edit = %T, want TextEdit", item.TextEdit)
	}
	if edit.NewText != `@Description("${1:Description.}")` {
		t.Fatalf("@Description new text = %q", edit.NewText)
	}
	if edit.Range.Start.Character != 1 || edit.Range.End.Character != 3 {
		t.Fatalf("@Description text edit range = %+v", edit.Range)
	}

	source = "Option Explicit\n'@Ex\n"
	if _, err := s.docs.change(uri, source); err != nil {
		t.Fatal(err)
	}
	result, err = s.completion(nil, &protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 1, Character: 4},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	list, ok = result.(protocol.CompletionList)
	if !ok {
		t.Fatalf("completion result = %T, want CompletionList", result)
	}
	item, ok = findCompletionItem(list.Items, "@ExpectedError")
	if !ok {
		t.Fatalf("@ExpectedError completion missing: %+v", list.Items)
	}
	if item.InsertTextFormat == nil || *item.InsertTextFormat != protocol.InsertTextFormatSnippet {
		t.Fatalf("@ExpectedError insert text format = %+v, want snippet", item.InsertTextFormat)
	}
	edit, ok = item.TextEdit.(protocol.TextEdit)
	if !ok {
		t.Fatalf("@ExpectedError text edit = %T, want TextEdit", item.TextEdit)
	}
	if edit.NewText != `@ExpectedError(${1:5})` {
		t.Fatalf("@ExpectedError new text = %q", edit.NewText)
	}
	if edit.Range.Start.Character != 1 || edit.Range.End.Character != 4 {
		t.Fatalf("@ExpectedError text edit range = %+v", edit.Range)
	}

	source = "Option Explicit\n'@S\n"
	if _, err := s.docs.change(uri, source); err != nil {
		t.Fatal(err)
	}
	result, err = s.completion(nil, &protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 1, Character: 3},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	list, ok = result.(protocol.CompletionList)
	if !ok {
		t.Fatalf("completion result = %T, want CompletionList", result)
	}
	item, ok = findCompletionItem(list.Items, "@Skip")
	if !ok {
		t.Fatalf("@Skip completion missing: %+v", list.Items)
	}
	edit, ok = item.TextEdit.(protocol.TextEdit)
	if !ok {
		t.Fatalf("@Skip text edit = %T, want TextEdit", item.TextEdit)
	}
	if edit.NewText != `@Skip("${1:Reason}")` {
		t.Fatalf("@Skip new text = %q", edit.NewText)
	}

	source = "Option Explicit\n'@T\n"
	if _, err := s.docs.change(uri, source); err != nil {
		t.Fatal(err)
	}
	result, err = s.completion(nil, &protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 1, Character: 3},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	list, ok = result.(protocol.CompletionList)
	if !ok {
		t.Fatalf("completion result = %T, want CompletionList", result)
	}
	item, ok = findCompletionItem(list.Items, "@Todo")
	if !ok {
		t.Fatalf("@Todo completion missing: %+v", list.Items)
	}
	edit, ok = item.TextEdit.(protocol.TextEdit)
	if !ok {
		t.Fatalf("@Todo text edit = %T, want TextEdit", item.TextEdit)
	}
	if edit.NewText != `@Todo("${1:Reason}")` {
		t.Fatalf("@Todo new text = %q", edit.NewText)
	}
	item, ok = findCompletionItem(list.Items, "@TestCase")
	if !ok {
		t.Fatalf("@TestCase completion missing: %+v", list.Items)
	}
	edit, ok = item.TextEdit.(protocol.TextEdit)
	if !ok {
		t.Fatalf("@TestCase text edit = %T, want TextEdit", item.TextEdit)
	}
	if edit.NewText != `@TestCase(${1:1, 2, 3})` {
		t.Fatalf("@TestCase new text = %q", edit.NewText)
	}
}

func TestCompletionReturnsTypeCandidates(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nSub Test()\n    Dim ws As Wo\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}

	result, err := s.completion(nil, &protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 2, Character: 16},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	list, ok := result.(protocol.CompletionList)
	if !ok {
		t.Fatalf("completion result = %T, want CompletionList", result)
	}
	item, ok := findCompletionItem(list.Items, "Workbook")
	if !ok {
		t.Fatalf("Workbook type completion missing: %+v", list.Items)
	}
	if item.Kind == nil || *item.Kind != protocol.CompletionItemKindClass {
		t.Fatalf("Workbook kind = %+v, want class/type completion", item.Kind)
	}
	edit, ok := item.TextEdit.(protocol.TextEdit)
	if !ok {
		t.Fatalf("Workbook text edit = %T, want TextEdit", item.TextEdit)
	}
	if edit.Range.Start.Character != 14 || edit.Range.End.Character != 16 || edit.NewText != "Workbook" {
		t.Fatalf("Workbook text edit = %+v, want replacement for typed type prefix", edit)
	}
}

func startStdioTest(t *testing.T, ctx context.Context, s *Server, recorder *rpcRecorder) (*jsonrpc2.Conn, <-chan error) {
	t.Helper()
	serverSide, clientSide := net.Pipe()
	deadline, _ := ctx.Deadline()
	if err := clientSide.SetDeadline(deadline); err != nil {
		t.Fatal(err)
	}
	done := make(chan error, 1)
	go func() { done <- s.serveStdio(serverSide) }()
	client := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(clientSide, jsonrpc2.VSCodeObjectCodec{}), recorder)
	t.Cleanup(func() { _ = client.Close() })
	return client, done
}

func waitStdioExit(t *testing.T, ctx context.Context, done <-chan error, want error) {
	t.Helper()
	select {
	case err := <-done:
		if !errors.Is(err, want) {
			t.Fatalf("stdio exit = %v, want %v", err, want)
		}
	case <-ctx.Done():
		t.Fatal("timed out waiting for stdio exit")
	}
}

func TestStdioLifecycle(t *testing.T) {
	for _, tc := range []struct {
		name                       string
		initialize, shutdown, exit bool
		want                       error
	}{
		{"before initialize", false, false, true, ErrExitWithoutShutdown},
		{"before shutdown", true, false, true, ErrExitWithoutShutdown},
		{"unexpected EOF", true, false, false, jsonrpc2.ErrClosed},
		{"EOF after shutdown", true, true, false, jsonrpc2.ErrClosed},
		{"exit after shutdown", true, true, true, nil},
	} {
		t.Run(tc.name, func(t *testing.T) {
			ctx, cancel := context.WithTimeout(t.Context(), jsonrpcIntegrationTimeout)
			defer cancel()
			s, cleanup, err := New(Options{RootDir: t.TempDir(), Config: config.Default()})
			if err != nil {
				t.Fatal(err)
			}
			t.Cleanup(cleanup)
			client, done := startStdioTest(t, ctx, s, &rpcRecorder{})
			if tc.initialize {
				if err := client.Call(ctx, "initialize", protocol.InitializeParams{}, nil); err != nil {
					t.Fatal(err)
				}
			}
			if tc.shutdown {
				var result any
				if err := client.Call(ctx, "shutdown", nil, &result); err != nil || result != nil {
					t.Fatalf("shutdown = %v, %v", result, err)
				}
				for _, method := range []string{"initialize", "exit", "textDocument/hover"} {
					err := client.Call(ctx, method, struct{}{}, nil)
					var rpcErr *jsonrpc2.Error
					if !errors.As(err, &rpcErr) || rpcErr.Code != jsonrpc2.CodeInvalidRequest {
						t.Fatalf("%s after shutdown = %v, want InvalidRequest", method, err)
					}
				}
			}
			if tc.exit {
				if err := client.Notify(ctx, "exit", nil); err != nil {
					t.Fatal(err)
				}
			} else {
				_ = client.Close()
			}
			waitStdioExit(t, ctx, done, tc.want)
		})
	}
}

func TestJSONRPCIntegrationInitializeOpenCompletionAndExit(t *testing.T) {
	ctx, cancel := context.WithTimeout(context.Background(), jsonrpcIntegrationTimeout)
	defer cancel()
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	recorder := &rpcRecorder{}
	clientConn, done := startStdioTest(t, ctx, s, recorder)

	var initResult protocol.InitializeResult
	if err := clientConn.Call(ctx, string(protocol.MethodInitialize), protocol.InitializeParams{}, &initResult); err != nil {
		t.Fatal(err)
	}
	if initResult.ServerInfo == nil || initResult.ServerInfo.Name != serverName {
		t.Fatalf("unexpected initialize result: %+v", initResult.ServerInfo)
	}
	if initResult.Capabilities.CompletionProvider == nil ||
		!containsString(initResult.Capabilities.CompletionProvider.TriggerCharacters, ".") ||
		!containsString(initResult.Capabilities.CompletionProvider.TriggerCharacters, "\"") ||
		!containsString(initResult.Capabilities.CompletionProvider.TriggerCharacters, "'") ||
		!containsString(initResult.Capabilities.CompletionProvider.TriggerCharacters, "@") ||
		containsString(initResult.Capabilities.CompletionProvider.TriggerCharacters, "P") {
		t.Fatalf("completion trigger characters = %+v, want supported LSP completion triggers", initResult.Capabilities.CompletionProvider)
	}
	if initResult.Capabilities.DocumentFormattingProvider == nil {
		t.Fatalf("documentFormattingProvider was not advertised: %+v", initResult.Capabilities)
	}
	if initResult.Capabilities.SignatureHelpProvider == nil ||
		!containsString(initResult.Capabilities.SignatureHelpProvider.TriggerCharacters, "(") ||
		!containsString(initResult.Capabilities.SignatureHelpProvider.TriggerCharacters, ",") ||
		!containsString(initResult.Capabilities.SignatureHelpProvider.TriggerCharacters, " ") {
		t.Fatalf("signatureHelpProvider = %+v, want trigger characters", initResult.Capabilities.SignatureHelpProvider)
	}
	if initResult.Capabilities.CodeLensProvider == nil ||
		initResult.Capabilities.CodeLensProvider.ResolveProvider == nil ||
		*initResult.Capabilities.CodeLensProvider.ResolveProvider {
		t.Fatalf("codeLensProvider = %+v, want resolveProvider=false", initResult.Capabilities.CodeLensProvider)
	}
	renameOptions, ok := initResult.Capabilities.RenameProvider.(protocol.RenameOptions)
	if !ok || renameOptions.PrepareProvider == nil || !*renameOptions.PrepareProvider {
		t.Fatalf("renameProvider = %+v, want prepareProvider=true", initResult.Capabilities.RenameProvider)
	}

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	if err := clientConn.Notify(ctx, string(protocol.MethodTextDocumentDidOpen), protocol.DidOpenTextDocumentParams{
		TextDocument: protocol.TextDocumentItem{
			URI:        protocol.DocumentUri(uri),
			LanguageID: "vba",
			Version:    1,
			Text:       "Option Explicit\nSub Test()\n    Worksheets(\"Input\").Ra\nEnd Sub\n",
		},
	}); err != nil {
		t.Fatal(err)
	}

	var list protocol.CompletionList
	if err := clientConn.Call(ctx, string(protocol.MethodTextDocumentCompletion), protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 2, Character: 27},
		},
	}, &list); err != nil {
		t.Fatal(err)
	}
	if !hasCompletionItem(list.Items, "Range") {
		t.Fatalf("Range completion missing: %+v", list.Items)
	}

	if err := clientConn.Notify(ctx, string(protocol.MethodTextDocumentDidChange), protocol.DidChangeTextDocumentParams{
		TextDocument: protocol.VersionedTextDocumentIdentifier{
			TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Version:                2,
		},
		ContentChanges: []any{
			map[string]any{"text": "Option Explicit\nSub Test()\n    Range(\"A1\").Font.Co\nEnd Sub\n"},
		},
	}); err != nil {
		t.Fatal(err)
	}
	var fontList protocol.CompletionList
	if err := clientConn.Call(ctx, string(protocol.MethodTextDocumentCompletion), protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 2, Character: 23},
		},
	}, &fontList); err != nil {
		t.Fatal(err)
	}
	if !hasCompletionItem(fontList.Items, "Color") {
		t.Fatalf("Font.Color completion missing: %+v", fontList.Items)
	}

	if err := clientConn.Notify(ctx, string(protocol.MethodTextDocumentDidChange), protocol.DidChangeTextDocumentParams{
		TextDocument: protocol.VersionedTextDocumentIdentifier{
			TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Version:                3,
		},
		ContentChanges: []any{
			map[string]any{"text": "Option Explicit\nSub Test()\n    Set app = CreateObject(\nEnd Sub\n"},
		},
	}); err != nil {
		t.Fatal(err)
	}
	var progIDList protocol.CompletionList
	if err := clientConn.Call(ctx, string(protocol.MethodTextDocumentCompletion), protocol.CompletionParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 2, Character: 27},
		},
	}, &progIDList); err != nil {
		t.Fatal(err)
	}
	progIDItem, ok := findCompletionItem(progIDList.Items, "Excel.Application")
	if !ok {
		t.Fatalf("Excel.Application ProgID completion missing: %+v", progIDList.Items)
	}
	progIDEdit, ok := progIDItem.TextEdit.(protocol.TextEdit)
	if !ok || progIDEdit.NewText != `"Excel.Application"` {
		t.Fatalf("Excel.Application text edit = %+v, want quoted ProgID insertion", progIDItem.TextEdit)
	}
	if progIDItem.SortText == nil || *progIDItem.SortText != "1:excel.application" {
		t.Fatalf("Excel.Application sortText = %+v, want version-independent priority", progIDItem.SortText)
	}
	if progIDItem.Detail == nil || *progIDItem.Detail != "Excel.Application - version-independent ProgID" {
		t.Fatalf("Excel.Application detail = %+v", progIDItem.Detail)
	}

	if err := clientConn.Notify(ctx, string(protocol.MethodTextDocumentDidChange), protocol.DidChangeTextDocumentParams{
		TextDocument: protocol.VersionedTextDocumentIdentifier{
			TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Version:                4,
		},
		ContentChanges: []any{
			map[string]any{"text": "Option Explicit\nPublic Sub UnsavedRun()\nEnd Sub\nPublic Sub Test_UnsavedRun()\nEnd Sub\nPublic Sub WithArg(value As String)\nEnd Sub\n"},
		},
	}); err != nil {
		t.Fatal(err)
	}
	var lenses []protocol.CodeLens
	if err := clientConn.Call(ctx, string(protocol.MethodTextDocumentCodeLens), protocol.CodeLensParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
	}, &lenses); err != nil {
		t.Fatal(err)
	}
	if len(lenses) != 2 {
		t.Fatalf("code lenses = %+v, want Run and Run Test", lenses)
	}
	if lenses[0].Command == nil || lenses[0].Command.Command != "xlflow.runProcedure" || lenses[0].Command.Title != "$(play) Run" {
		t.Fatalf("first code lens = %+v, want run procedure", lenses[0])
	}
	if lenses[1].Command == nil || lenses[1].Command.Command != "xlflow.runTestProcedure" || lenses[1].Command.Title != "$(beaker) Run Test" {
		t.Fatalf("second code lens = %+v, want run test procedure", lenses[1])
	}
	if lenses[0].Range.Start.Line != 1 || lenses[1].Range.Start.Line != 3 {
		t.Fatalf("code lens ranges = %+v, %+v", lenses[0].Range, lenses[1].Range)
	}
	args, ok := lenses[0].Command.Arguments[0].(map[string]any)
	if !ok || args["name"] != "UnsavedRun" || args["moduleName"] != "Main" || args["qualifiedName"] != "Main.UnsavedRun" || args["kind"] != "sub" {
		t.Fatalf("code lens args = %#v", lenses[0].Command.Arguments)
	}
	waitCtx, waitCancel := context.WithTimeout(context.Background(), jsonrpcDiagnosticsWaitTimeout)
	published := recorder.waitForDiagnostics(waitCtx, func(params []protocol.PublishDiagnosticsParams) bool {
		return len(params) > 0
	})
	waitCancel()

	var shutdown any
	if err := clientConn.Call(ctx, string(protocol.MethodShutdown), nil, &shutdown); err != nil {
		t.Fatal(err)
	}
	if err := clientConn.Notify(ctx, string(protocol.MethodExit), nil); err != nil {
		t.Fatal(err)
	}
	waitStdioExit(t, ctx, done, nil)
	if !published {
		t.Fatalf("expected publishDiagnostics notification, got %v", recorder.methods())
	}
}

func TestProtocolDiagnosticUsesRegistryDocumentationURL(t *testing.T) {
	diagnostic := toProtocolDiagnostic(intel.Diagnostic{
		Code:     "VB001",
		Severity: "warning",
		Source:   "xlflow",
		Message:  "Missing Option Explicit.",
	})
	if diagnostic.CodeDescription == nil || string(diagnostic.CodeDescription.HRef) != "https://harumiweb.github.io/xlflow/reference/diagnostics#vb001" {
		t.Fatalf("code description = %#v", diagnostic.CodeDescription)
	}
	if diagnostic.Severity == nil || *diagnostic.Severity != protocol.DiagnosticSeverityWarning {
		t.Fatalf("registry severity was not applied: %#v", diagnostic.Severity)
	}

	synthetic := toProtocolDiagnostic(intel.Diagnostic{Code: "VBA000", Severity: "error", Source: "xlflow", Message: "analysis failed"})
	if synthetic.CodeDescription != nil {
		t.Fatalf("synthetic diagnostics must not link to rule metadata: %#v", synthetic.CodeDescription)
	}
}

func TestProtocolDiagnosticUsesRegistrySeverityAndPreservesNestedVBA225Range(t *testing.T) {
	diagnostic := toProtocolDiagnostic(intel.Diagnostic{
		Code:     "VBA225",
		Severity: "error",
		Source:   "xlflow",
		Range: intel.Range{
			Start: intel.Position{Line: 4, Character: 0},
			End:   intel.Position{Line: 6, Character: 0},
		},
		Message: "Nested loop depth: 2.",
	})
	if diagnostic.Severity == nil || *diagnostic.Severity != protocol.DiagnosticSeverityWarning {
		t.Fatalf("VBA225 severity = %#v, want warning", diagnostic.Severity)
	}
	if diagnostic.Range.Start.Line != 4 || diagnostic.Range.End.Line != 6 {
		t.Fatalf("VBA225 range = %#v, want loop range", diagnostic.Range)
	}
	if diagnostic.CodeDescription == nil || string(diagnostic.CodeDescription.HRef) != "https://harumiweb.github.io/xlflow/reference/diagnostics#vba225" {
		t.Fatalf("VBA225 code description = %#v", diagnostic.CodeDescription)
	}
}

func TestProtocolDiagnosticUsesRegistryMetadataForVBA238(t *testing.T) {
	diagnostic := toProtocolDiagnostic(intel.Diagnostic{
		Code:     "VBA238",
		Severity: "error",
		Source:   "xlflow",
		Range: intel.Range{
			Start: intel.Position{Line: 6, Character: 2},
			End:   intel.Position{Line: 7, Character: 42},
		},
		Message: "Loop repeatedly resolves invariant Excel object.",
	})
	if diagnostic.Severity == nil || *diagnostic.Severity != protocol.DiagnosticSeverityWarning {
		t.Fatalf("VBA238 severity = %#v, want warning", diagnostic.Severity)
	}
	if diagnostic.Range.Start.Line != 6 || diagnostic.Range.End.Line != 7 || diagnostic.Range.End.Character != 42 {
		t.Fatalf("VBA238 range = %#v, want multiline candidate range", diagnostic.Range)
	}
	if diagnostic.CodeDescription == nil || string(diagnostic.CodeDescription.HRef) != "https://harumiweb.github.io/xlflow/reference/diagnostics#vba238" {
		t.Fatalf("VBA238 code description = %#v", diagnostic.CodeDescription)
	}
}

func TestProtocolDiagnosticPreservesSupportedInformationSeverity(t *testing.T) {
	for _, severity := range []string{"information", "info"} {
		diagnostic := toProtocolDiagnostic(intel.Diagnostic{
			Code:     "VBA207",
			Severity: severity,
			Source:   "xlflow",
			Message:  "Dictionary key existence is unknown.",
		})
		if diagnostic.Severity == nil || *diagnostic.Severity != protocol.DiagnosticSeverityInformation {
			t.Fatalf("VBA207 %s severity = %#v, want information", severity, diagnostic.Severity)
		}
		if diagnostic.CodeDescription == nil || string(diagnostic.CodeDescription.HRef) != "https://harumiweb.github.io/xlflow/reference/diagnostics#vba207" {
			t.Fatalf("VBA207 %s code description = %#v", severity, diagnostic.CodeDescription)
		}
	}
}

func TestProtocolDiagnosticPreservesVBA241Severities(t *testing.T) {
	for _, test := range []struct {
		name     string
		severity string
		want     protocol.DiagnosticSeverity
	}{
		{name: "information", severity: "information", want: protocol.DiagnosticSeverityInformation},
		{name: "warning", severity: "warning", want: protocol.DiagnosticSeverityWarning},
	} {
		t.Run(test.name, func(t *testing.T) {
			diagnostic := toProtocolDiagnostic(intel.Diagnostic{
				Code:     "VBA241",
				Severity: test.severity,
				Source:   "xlflow",
				Message:  "Repeated ReDim Preserve inside loop.",
			})
			if diagnostic.Severity == nil || *diagnostic.Severity != test.want {
				t.Fatalf("VBA241 %s severity = %#v, want %v", test.severity, diagnostic.Severity, test.want)
			}
			if diagnostic.CodeDescription == nil || string(diagnostic.CodeDescription.HRef) != "https://harumiweb.github.io/xlflow/reference/diagnostics#vba241" {
				t.Fatalf("VBA241 %s code description = %#v", test.severity, diagnostic.CodeDescription)
			}
		})
	}
}

func TestProtocolDiagnosticPreservesVBA242Severities(t *testing.T) {
	for _, test := range []struct {
		name     string
		severity string
		want     protocol.DiagnosticSeverity
	}{
		{name: "information", severity: "information", want: protocol.DiagnosticSeverityInformation},
		{name: "warning", severity: "warning", want: protocol.DiagnosticSeverityWarning},
	} {
		t.Run(test.name, func(t *testing.T) {
			diagnostic := toProtocolDiagnostic(intel.Diagnostic{
				Code:     "VBA242",
				Severity: test.severity,
				Source:   "xlflow",
				Message:  "An expensive operation targets an unbounded Excel range.",
			})
			if diagnostic.Severity == nil || *diagnostic.Severity != test.want {
				t.Fatalf("VBA242 %s severity = %#v, want %v", test.severity, diagnostic.Severity, test.want)
			}
			if diagnostic.CodeDescription == nil || string(diagnostic.CodeDescription.HRef) != "https://harumiweb.github.io/xlflow/reference/diagnostics#vba242" {
				t.Fatalf("VBA242 %s code description = %#v", test.severity, diagnostic.CodeDescription)
			}
		})
	}
}

func TestProtocolDiagnosticPreservesVBA243Severities(t *testing.T) {
	for _, test := range []struct {
		name     string
		severity string
		want     protocol.DiagnosticSeverity
	}{
		{name: "information", severity: "information", want: protocol.DiagnosticSeverityInformation},
		{name: "warning", severity: "warning", want: protocol.DiagnosticSeverityWarning},
	} {
		t.Run(test.name, func(t *testing.T) {
			diagnostic := toProtocolDiagnostic(intel.Diagnostic{
				Code:     "VBA243",
				Severity: test.severity,
				Source:   "xlflow",
				Message:  "A bulk Range.Value transfer may benefit from Range.Value2.",
			})
			if diagnostic.Severity == nil || *diagnostic.Severity != test.want {
				t.Fatalf("VBA243 %s severity = %#v, want %v", test.severity, diagnostic.Severity, test.want)
			}
			if diagnostic.CodeDescription == nil || string(diagnostic.CodeDescription.HRef) != "https://harumiweb.github.io/xlflow/reference/diagnostics#vba243" {
				t.Fatalf("VBA243 %s code description = %#v", test.severity, diagnostic.CodeDescription)
			}
		})
	}
}

func TestLSPDiagnosticsReportUnsafeProjectLocalByRefArgument(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	path := filepath.Join(root, "src", "modules", "Main.bas")
	source := `Option Explicit
Public Sub TakeLong(ByRef value As Long)
End Sub
Public Sub Run()
    Dim text As String
    TakeLong (text)
End Sub
`
	var diagnostics []intel.Diagnostic
	for _, diagnostic := range s.analyzer.Diagnostics(intel.Document{URI: pathToFileURI(path), Path: path, Source: source}) {
		if diagnostic.Code == "VBA206" {
			diagnostics = append(diagnostics, diagnostic)
		}
	}
	if len(diagnostics) != 1 || !strings.Contains(diagnostics[0].Message, "temporary value") {
		t.Fatalf("LSP VBA206 diagnostics = %+v", diagnostics)
	}
}

func TestCodeActionGeneratesDocumentationComment(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	path := filepath.Join(root, "src", "modules", "Main.bas")
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	source := "Option Explicit\nPublic Function FindCustomer(ByVal customerCode As String) As Customer\nEnd Function\n"
	if err := os.WriteFile(path, []byte(source), 0o644); err != nil {
		t.Fatal(err)
	}
	uri := pathToFileURI(path)

	result, err := s.codeAction(nil, &protocol.CodeActionParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
		Range: protocol.Range{
			Start: protocol.Position{Line: 1, Character: 16},
			End:   protocol.Position{Line: 1, Character: 28},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	actions, ok := result.([]protocol.CodeAction)
	if !ok || len(actions) != 1 {
		t.Fatalf("code actions = %T %+v, want one CodeAction", result, result)
	}
	edit := actions[0].Edit
	if edit == nil || len(edit.Changes) != 1 {
		t.Fatalf("code action edit = %+v", edit)
	}
	edits := edit.Changes[protocol.DocumentUri(uri)]
	if len(edits) != 1 || !strings.Contains(edits[0].NewText, "customerCode: Parameter description.") || !strings.Contains(edits[0].NewText, "Returns:") || strings.Contains(edits[0].NewText, "${") {
		t.Fatalf("unexpected code action edit: %+v", edits)
	}
}

func TestJSONRPCCodeActionDoesNotBlockInteractiveRequestsOrCancellation(t *testing.T) {
	for _, scenario := range []string{"cancel-string", "cancel-number", "change", "close", "reopen", "fix-all-cancel-string", "fix-all-cancel-number", "fix-all-change", "fix-all-close", "fix-all-reopen"} {
		invalidate := strings.TrimPrefix(scenario, "fix-all-")
		fixAll := strings.HasPrefix(scenario, "fix-all-")
		t.Run(scenario, func(t *testing.T) {
			ctx, cancel := context.WithTimeout(context.Background(), jsonrpcIntegrationTimeout)
			defer cancel()
			root := t.TempDir()
			cfg := config.Default()
			cfg.Lint.DetectLetAssignment = fixAll
			s, cleanup, err := New(Options{RootDir: root, Config: cfg, TypeDBDir: t.TempDir()})
			if err != nil {
				t.Fatal(err)
			}
			defer cleanup()
			path := filepath.Join(root, "src", "modules", "Main.bas")
			uri := pathToFileURI(path)
			source := "Option Explicit\nPublic Sub Run()\n    Dim value As Long\nEnd Sub\n"
			if fixAll {
				source = "Option Explicit\nPublic Sub Run()\n    Dim value As Long\n    Let value = 1\n    Let value = 2\nEnd Sub\n"
			}
			if _, err := s.docs.open(uri, source, 1); err != nil {
				t.Fatal(err)
			}
			// Block only the code-action worker at its computation boundary, without a
			// wall-clock sleep or a parse lease that would block document edits.
			started := make(chan struct{})
			release := make(chan struct{})
			var releaseOnce sync.Once
			var startedOnce sync.Once
			defer releaseOnce.Do(func() { close(release) })
			s.performanceHook = func(stage, path string) {
				if stage != "codeAction" {
					return
				}
				startedOnce.Do(func() { close(started) })
				select {
				case <-release:
				case <-ctx.Done():
				}
			}
			serverSide, clientSide := net.Pipe()
			serverConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(serverSide, jsonrpc2.VSCodeObjectCodec{}), rpcHandler{handler: &s.handler, dispatch: s.dispatchCodeAction})
			defer func() { _ = serverConn.Close() }()
			clientConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(clientSide, jsonrpc2.VSCodeObjectCodec{}), &rpcRecorder{})
			defer func() { _ = clientConn.Close() }()
			var initialized protocol.InitializeResult
			if err := clientConn.Call(ctx, "initialize", fixAllInitializeParams(t, fixAll), &initialized); err != nil {
				t.Fatal(err)
			}
			id := jsonrpc2.ID{Str: "code-action", IsString: true}
			if invalidate == "cancel-number" {
				id = jsonrpc2.ID{Num: 1234}
			}
			var only []protocol.CodeActionKind
			if fixAll {
				only = []protocol.CodeActionKind{fixAllLetKind}
			}
			waiter, err := clientConn.DispatchCall(ctx, "textDocument/codeAction", protocol.CodeActionParams{
				TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
				Range:        protocol.Range{Start: protocol.Position{Line: 1}, End: protocol.Position{Line: 1, Character: 16}},
				Context:      protocol.CodeActionContext{Only: only},
			}, jsonrpc2.PickID(id))
			if err != nil {
				t.Fatal(err)
			}
			select {
			case <-started:
			case <-ctx.Done():
				t.Fatal("code action did not start")
			}
			// A real interactive provider must finish while the action is still
			// blocked. Calling the Go handler directly would miss this regression.
			var hover *protocol.Hover
			if err := clientConn.Call(ctx, "textDocument/hover", protocol.HoverParams{
				TextDocumentPositionParams: protocol.TextDocumentPositionParams{
					TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
					Position:     protocol.Position{Line: 1, Character: 12},
				},
			}, &hover); err != nil || hover == nil {
				t.Fatalf("hover blocked by code action: result=%+v err=%v", hover, err)
			}
			switch invalidate {
			case "cancel-string", "cancel-number":
				err = clientConn.Notify(ctx, "$/cancelRequest", map[string]any{"id": id})
			case "change":
				err = clientConn.Notify(ctx, "textDocument/didChange", map[string]any{
					"textDocument":   map[string]any{"uri": uri, "version": 2},
					"contentChanges": []any{map[string]any{"text": source + "' changed\n"}},
				})
			case "close":
				err = clientConn.Notify(ctx, "textDocument/didClose", map[string]any{"textDocument": map[string]any{"uri": uri}})
			case "reopen":
				err = clientConn.Notify(ctx, "textDocument/didOpen", map[string]any{"textDocument": map[string]any{
					"uri": uri, "version": 1, "languageId": "vba", "text": source,
				}})
			}
			if err != nil {
				t.Fatal(err)
			}
			// Ordered request barrier ensures the invalidation was handled, not
			// merely written to the pipe, before allowing the action to return.
			var ignored any
			_ = clientConn.Call(ctx, "test/barrier", nil, &ignored)
			releaseOnce.Do(func() { close(release) })
			err = waiter.Wait(ctx, &ignored)
			var rpcErr *jsonrpc2.Error
			if !errors.As(err, &rpcErr) || rpcErr.Code != -32800 {
				t.Fatalf("obsolete code action = %v, want RequestCancelled", err)
			}
		})
	}
}

func TestJSONRPCInteractiveCancellationReleasesAnalysisWaiter(t *testing.T) {
	ctx, cancel := context.WithTimeout(context.Background(), jsonrpcIntegrationTimeout)
	defer cancel()
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	s.analysisScheduler = newAnalysisScheduler(1)
	holder, _, _, err := s.analysisScheduler.acquire(context.Background(), analysisWorkInteractive)
	if err != nil {
		t.Fatal(err)
	}
	defer holder()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	if _, err := s.docs.open(uri, "Option Explicit\nPublic Sub Target()\nEnd Sub\n", 1); err != nil {
		t.Fatal(err)
	}
	serverSide, clientSide := net.Pipe()
	serverConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(serverSide, jsonrpc2.VSCodeObjectCodec{}), rpcHandler{handler: &s.handler, server: s, dispatch: s.dispatchCodeAction})
	defer func() { _ = serverConn.Close() }()
	clientConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(clientSide, jsonrpc2.VSCodeObjectCodec{}), &rpcRecorder{})
	defer func() { _ = clientConn.Close() }()
	var initialized protocol.InitializeResult
	if err := clientConn.Call(ctx, "initialize", protocol.InitializeParams{}, &initialized); err != nil {
		t.Fatal(err)
	}

	id := jsonrpc2.ID{Str: "hover-cancel", IsString: true}
	waiter, err := clientConn.DispatchCall(ctx, "textDocument/hover", protocol.HoverParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 1, Character: 12},
		},
	}, jsonrpc2.PickID(id))
	if err != nil {
		t.Fatal(err)
	}
	waitForAnalysisWaiter(t, s.analysisScheduler, analysisWorkInteractive)
	if err := clientConn.Notify(ctx, "$/cancelRequest", map[string]any{"id": id}); err != nil {
		t.Fatal(err)
	}
	var ignored any
	err = waiter.Wait(ctx, &ignored)
	var rpcErr *jsonrpc2.Error
	if !errors.As(err, &rpcErr) || rpcErr.Code != -32800 {
		t.Fatalf("canceled interactive request = %v, want RequestCancelled", err)
	}
	if got := s.analysisScheduler.waiterCount(analysisWorkInteractive); got != 0 {
		t.Fatalf("interactive waiters after cancellation = %d, want 0", got)
	}
}

func TestServerShutdownCancelsAndJoinsInteractiveRequests(t *testing.T) {
	s := &Server{}
	req := &jsonrpc2.Request{Method: "textDocument/hover", ID: jsonrpc2.ID{Num: 1}}
	glspCtx := &glsp.Context{}
	requestCtx, cancel := context.WithCancel(context.Background())
	if !s.registerRequest(req, glspCtx, requestCtx, cancel) {
		t.Fatal("interactive request was not registered")
	}
	joined := make(chan struct{})
	go func() {
		<-requestCtx.Done()
		s.unregisterRequest(req, glspCtx)
		close(joined)
	}()
	s.cancelInteractiveRequestsAndWait()
	select {
	case <-joined:
	case <-time.After(jsonrpcIntegrationTimeout):
		t.Fatal("shutdown returned before interactive request joined")
	}
	if got := len(s.requestContexts); got != 0 {
		t.Fatalf("active request contexts after shutdown = %d, want 0", got)
	}
	newCtx, newCancel := context.WithCancel(context.Background())
	if s.registerRequest(&jsonrpc2.Request{Method: "textDocument/hover", ID: jsonrpc2.ID{Num: 2}}, &glsp.Context{}, newCtx, newCancel) {
		newCancel()
		t.Fatal("shutdown accepted a new interactive request")
	}
	newCancel()
}

func TestCodeActionRequestsBoundedQueueAndAutomaticSupersession(t *testing.T) {
	q := newCodeActionRequests()
	defer q.stop()
	started, release := make(chan struct{}), make(chan struct{})
	defer close(release)
	replies := make(chan error, maxPendingCodeActions+4)
	makeRequest := func(id uint64, automatic bool) *codeActionRequest {
		ctx, cancel := context.WithCancel(context.Background())
		return &codeActionRequest{id: jsonrpc2.ID{Num: id}, uri: "same-document", automatic: automatic, ctx: ctx, cancelContext: cancel,
			run:   func(context.Context) (any, error) { t.Error("queued request should never run"); return nil, nil },
			reply: func(_ any, err error) { replies <- err },
		}
	}
	active := makeRequest(1, true)
	active.run = func(ctx context.Context) (any, error) {
		close(started)
		<-release
		return nil, ctx.Err()
	}
	q.enqueue(active)
	<-started
	old := makeRequest(2, true)
	q.enqueue(old)
	latest := makeRequest(3, true)
	q.enqueue(latest)
	if active.ctx.Err() == nil || old.ctx.Err() == nil || latest.ctx.Err() != nil {
		t.Fatal("automatic supersession did not cancel obsolete work only")
	}
	for i := 0; i < maxPendingCodeActions-1; i++ {
		q.enqueue(makeRequest(uint64(i+4), false))
	}
	overflow := makeRequest(100, false)
	q.enqueue(overflow)
	if overflow.ctx.Err() == nil {
		t.Fatal("queue capacity did not reject excess work")
	}
	q.mu.Lock()
	pending := len(q.pending)
	q.mu.Unlock()
	if pending != maxPendingCodeActions {
		t.Fatalf("pending requests = %d, want %d", pending, maxPendingCodeActions)
	}
	q.cancelMatching(func(*codeActionRequest) bool { return true })
	if latest.ctx.Err() == nil {
		t.Fatal("queued cancellation was not propagated")
	}
}

func TestCodeActionRequestsShutdownCancelsAndJoinsWorker(t *testing.T) {
	q := newCodeActionRequests()
	defer q.stop()
	started := make(chan struct{})
	replies := make(chan error, 2)
	ctx, cancel := context.WithCancel(context.Background())
	q.enqueue(&codeActionRequest{ctx: ctx, cancelContext: cancel,
		run: func(ctx context.Context) (any, error) {
			close(started)
			<-ctx.Done()
			return nil, ctx.Err()
		},
		reply: func(_ any, err error) { replies <- err },
	})
	<-started
	queuedCtx, queuedCancel := context.WithCancel(context.Background())
	q.enqueue(&codeActionRequest{ctx: queuedCtx, cancelContext: queuedCancel,
		run:   func(context.Context) (any, error) { t.Error("shutdown ran queued work"); return nil, nil },
		reply: func(_ any, err error) { replies <- err },
	})
	q.stop()
	for i := 0; i < 2; i++ {
		if err := <-replies; !errors.Is(err, context.Canceled) {
			t.Fatalf("shutdown result = %v, want canceled", err)
		}
	}
}

func TestCodeActionRequestSerializesCancellationWithResponse(t *testing.T) {
	for _, cancelFirst := range []bool{false, true} {
		t.Run(fmt.Sprintf("cancelFirst=%v", cancelFirst), func(t *testing.T) {
			ctx, cancel := context.WithCancel(context.Background())
			defer cancel()
			request := &codeActionRequest{ctx: ctx}
			assertPublicationLocked := func() {
				t.Helper()
				if request.publishMu.TryLock() {
					request.publishMu.Unlock()
					t.Error("cancellation and publication must hold the same exclusion boundary")
				}
			}
			request.cancelContext = func() {
				assertPublicationLocked()
				cancel()
			}
			request.reply = func(result any, err error) {
				assertPublicationLocked()
				if cancelFirst {
					if result != nil || !errors.Is(err, context.Canceled) {
						t.Fatalf("response after cancellation = %v, %v", result, err)
					}
				} else if result != "edit" || err != nil {
					t.Fatalf("response before cancellation = %v, %v", result, err)
				}
			}
			if cancelFirst {
				request.cancel()
			}
			request.respond("edit", nil)
			if !cancelFirst {
				request.cancel()
			}
		})
	}
}

func TestCodeActionVersionedEditsRespectClientCapabilityAndDocumentOwnership(t *testing.T) {
	for _, tc := range []struct {
		name      string
		versioned bool
		open      bool
	}{{"legacy", false, true}, {"open", true, true}, {"disk", true, false}} {
		t.Run(tc.name, func(t *testing.T) {
			root := t.TempDir()
			s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
			if err != nil {
				t.Fatal(err)
			}
			defer cleanup()
			var initialization protocol.InitializeParams
			if err := json.Unmarshal([]byte(fmt.Sprintf(`{"capabilities":{"workspace":{"workspaceEdit":{"documentChanges":%v}}}}`, tc.versioned)), &initialization); err != nil {
				t.Fatal(err)
			}
			if _, err := s.initialize(nil, &initialization); err != nil {
				t.Fatal(err)
			}
			path := filepath.Join(root, "Main.bas")
			uri := pathToFileURI(path)
			source := "Option Explicit\nPublic Sub Run()\nEnd Sub\n"
			if tc.open {
				_, err = s.docs.open(uri, source, 7)
			} else {
				err = os.WriteFile(path, []byte(source), 0o644)
			}
			if err != nil {
				t.Fatal(err)
			}
			result, err := s.codeAction(nil, &protocol.CodeActionParams{
				TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
				Range:        protocol.Range{Start: protocol.Position{Line: 1}, End: protocol.Position{Line: 1, Character: 16}},
			})
			if err != nil {
				t.Fatal(err)
			}
			actions := result.([]protocol.CodeAction)
			if len(actions) != 1 || actions[0].Edit == nil {
				t.Fatalf("code actions = %+v", actions)
				return
			}
			edit := actions[0].Edit
			if !tc.versioned {
				if len(edit.Changes[protocol.DocumentUri(uri)]) != 1 || len(edit.DocumentChanges) != 0 {
					t.Fatalf("legacy edit = %+v", edit)
				}
				return
			}
			if len(edit.DocumentChanges) != 1 || len(edit.Changes) != 0 {
				t.Fatalf("versioned edit = %+v", edit)
			}
			change := edit.DocumentChanges[0].(protocol.TextDocumentEdit)
			if change.TextDocument.URI != protocol.DocumentUri(uri) || len(change.Edits) != 1 {
				t.Fatalf("document edit = %+v", change)
			}
			version := change.TextDocument.Version
			if (tc.open && (version == nil || *version != 7)) || (!tc.open && version != nil) {
				t.Fatalf("document version = %v, open=%v", version, tc.open)
			}
		})
	}
}

func TestCodeActionFixesProcedureNameConstantInUnsavedDocument(t *testing.T) {
	root := t.TempDir()
	cfg := config.Default()
	cfg.Lint.ProcedureNameConstant = config.ProcedureNameConstantConfig{Enabled: true, ConstantName: "PROCEDURE_NAME"}
	s, cleanup, err := New(Options{RootDir: root, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nPublic Sub Foo()\n    Const PROCEDURE_NAME As String = \"OldName\"\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}
	line := `    Const PROCEDURE_NAME As String = "OldName"`
	start := strings.Index(line, `"OldName"`)
	result, err := s.codeAction(nil, &protocol.CodeActionParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
		Range: protocol.Range{
			Start: protocol.Position{Line: 2, Character: protocol.UInteger(utf16Len(line[:start]))},
			End:   protocol.Position{Line: 2, Character: protocol.UInteger(utf16Len(line[:start+len(`"OldName"`)]))},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	actions, ok := result.([]protocol.CodeAction)
	if !ok {
		t.Fatalf("code actions = %T, want []protocol.CodeAction", result)
	}
	var fix *protocol.CodeAction
	for i := range actions {
		if actions[i].Kind != nil && *actions[i].Kind == protocol.CodeActionKindQuickFix {
			fix = &actions[i]
			break
		}
	}
	if fix == nil || fix.Edit == nil || !strings.Contains(fix.Title, "PROCEDURE_NAME") {
		t.Fatalf("procedure-name quick fix missing: %+v", actions)
	}
	edits := fix.Edit.Changes[protocol.DocumentUri(uri)]
	if len(edits) != 1 || edits[0].NewText != `"Foo"` || edits[0].Range.Start.Line != 2 || edits[0].Range.Start.Character != protocol.UInteger(utf16Len(line[:start])) || edits[0].Range.End.Character != protocol.UInteger(utf16Len(line[:start+len(`"OldName"`)])) {
		t.Fatalf("unexpected procedure-name edit: %+v", edits)
	}
}

func TestCodeActionOmitsSuppressedProcedureNameConstantFix(t *testing.T) {
	root := t.TempDir()
	cfg := config.Default()
	cfg.Lint.ProcedureNameConstant = config.ProcedureNameConstantConfig{Enabled: true, ConstantName: "PROCEDURE_NAME"}
	s, cleanup, err := New(Options{RootDir: root, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nPublic Sub Foo()\n    Const PROCEDURE_NAME As String = \"OldName\" ' xlflow:disable-line VB044\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}
	result, err := s.codeAction(nil, &protocol.CodeActionParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
		Range: protocol.Range{
			Start: protocol.Position{Line: 2, Character: 0},
			End:   protocol.Position{Line: 2, Character: 60},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	actions, ok := result.([]protocol.CodeAction)
	if !ok {
		t.Fatalf("code actions = %T, want []protocol.CodeAction", result)
	}
	for _, action := range actions {
		if action.Kind != nil && *action.Kind == protocol.CodeActionKindQuickFix {
			t.Fatalf("suppressed VB044 must not offer a quick fix: %+v", actions)
		}
	}
}

func TestSignatureHelpReturnsActiveParameter(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nSub Test()\n    Dim ws As Worksheet\n    ws.Range(\"A1\",\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}
	line := `    ws.Range("A1",`
	help, err := s.signatureHelp(nil, &protocol.SignatureHelpParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 3, Character: protocol.UInteger(utf16Len(line))},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one signature", help)
	}
	if help.ActiveParameter == nil || *help.ActiveParameter != 1 {
		t.Fatalf("active parameter = %+v, want 1", help.ActiveParameter)
	}
	if help.Signatures[0].Label != "Excel.Worksheet.Range(Cell1 As Variant, Optional Cell2 As Variant) As Excel.Range" {
		t.Fatalf("signature label = %q", help.Signatures[0].Label)
	}
	if len(help.Signatures[0].Parameters) != 2 {
		t.Fatalf("parameters = %+v", help.Signatures[0].Parameters)
	}
}

func TestSignatureHelpReturnsParenlessCallAfterSpace(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nSub Test()\n    Dim dict As Scripting.Dictionary\n    dict.Add \nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}
	line := "    dict.Add "
	help, err := s.signatureHelp(nil, &protocol.SignatureHelpParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 3, Character: protocol.UInteger(utf16Len(line))},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	if help == nil || len(help.Signatures) != 1 {
		t.Fatalf("signature help = %+v, want one signature", help)
	}
	if help.ActiveParameter == nil || *help.ActiveParameter != 0 {
		t.Fatalf("active parameter = %+v, want 0", help.ActiveParameter)
	}
	if help.Signatures[0].Label != "Scripting.Dictionary.Add(Key As Variant, Item As Variant) As void" {
		t.Fatalf("signature label = %q", help.Signatures[0].Label)
	}
}

func TestJSONRPCPublishesArgumentDiagnostics(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	ctx, cancel := context.WithCancel(context.Background())
	defer cancel()
	serverSide, clientSide := net.Pipe()
	serverConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(serverSide, jsonrpc2.VSCodeObjectCodec{}), rpcHandler{handler: &s.handler})
	recorder := &rpcRecorder{}
	clientConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(clientSide, jsonrpc2.VSCodeObjectCodec{}), recorder)
	defer func() { _ = clientConn.Close() }()

	var initResult protocol.InitializeResult
	if err := clientConn.Call(ctx, string(protocol.MethodInitialize), protocol.InitializeParams{}, &initResult); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	if err := clientConn.Notify(ctx, string(protocol.MethodTextDocumentDidOpen), protocol.DidOpenTextDocumentParams{
		TextDocument: protocol.TextDocumentItem{
			URI:        protocol.DocumentUri(uri),
			LanguageID: "vba",
			Version:    1,
			Text:       "Option Explicit\nPublic Sub Take(ByVal target As Object)\nEnd Sub\n\nSub Test()\n    Dim values() As Variant\n    Dim dict As Scripting.Dictionary\n    Take values\n    dict.Add \"A\"\nEnd Sub\n",
		},
	}); err != nil {
		t.Fatal(err)
	}

	seenCountMismatch := false
	seenArrayObjectMismatch := false
	waitCtx, waitCancel := context.WithTimeout(context.Background(), jsonrpcDiagnosticsWaitTimeout)
	matched := recorder.waitForDiagnostics(waitCtx, func(params []protocol.PublishDiagnosticsParams) bool {
		for _, params := range params {
			for _, diag := range params.Diagnostics {
				if strings.Contains(diag.Message, "Argument count mismatch") {
					seenCountMismatch = true
				}
				if strings.Contains(diag.Message, "Argument `values` has type Variant(), but parameter `target` expects Object.") {
					seenArrayObjectMismatch = true
				}
			}
		}
		return seenCountMismatch && seenArrayObjectMismatch
	})
	waitCancel()
	if matched {
		_ = serverConn.Close()
		return
	}
	_ = serverConn.Close()
	t.Fatalf("VB030 publishDiagnostics missing count=%t array/Object=%t: %+v", seenCountMismatch, seenArrayObjectMismatch, recorder.publishDiagnostics())
}

func TestDocumentDiagnosticsIncludesParserRecoveryContext(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	uri := pathToFileURI(filepath.Join(root, "src", "modules", "Main.bas"))
	doc, err := s.docs.open(uri, "Option Explicit\nSub Main(\n    Range(\"A1\").Value = 1\nEnd Sub\n")
	if err != nil {
		t.Fatal(err)
	}

	var recovery intel.Diagnostic
	found := false
	for _, diagnostic := range s.documentDiagnostics(context.Background(), doc) {
		if diagnostic.Code == "VB014" {
			recovery = diagnostic
			found = true
			break
		}
	}
	if !found {
		t.Fatal("VB014 diagnostic was not published for parser recovery")
	}
	if recovery.Range.Start.Line < 0 || recovery.Range.Start.Character < 0 {
		t.Fatalf("VB014 range = %+v, want a concrete recovery location", recovery.Range)
	}
	if !strings.Contains(recovery.Message, "Parser recovery:") || !strings.Contains(recovery.Message, "context") {
		t.Fatalf("VB014 message = %q, want recovery node and context", recovery.Message)
	}
}

func TestDocumentDiagnosticsLocateExpectedUnclosedBlockCloser(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	source := "Option Explicit\nSub Main()\n  If ready Then\n    Debug.Print \"x\"\nEnd Sub\n"
	var recovery intel.Diagnostic
	for _, diagnostic := range s.analyzer.Diagnostics(intel.Document{URI: pathToFileURI(path), Path: path, Source: source}) {
		if diagnostic.Code == "VB014" {
			recovery = diagnostic
			break
		}
	}
	if recovery.Code == "" {
		t.Fatal("expected VB014 diagnostic")
	}
	if recovery.Range.Start.Line != 4 || recovery.Range.Start.Character != 0 {
		t.Fatalf("VB014 range = %+v, want End Sub location", recovery.Range)
	}
	if !strings.Contains(recovery.Message, "Possible missing 'End If' for multiline If block opened at line 3.") {
		t.Fatalf("VB014 message = %q", recovery.Message)
	}
}

func TestDocumentDiagnosticsLocateNestedUnclosedBlockAtParentCloser(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	source := "Option Explicit\nSub Main()\n  If outerReady Then\n    If innerReady Then\n      Debug.Print \"x\"\n  End If\nEnd Sub\n"
	var recovery intel.Diagnostic
	for _, diagnostic := range s.analyzer.Diagnostics(intel.Document{URI: pathToFileURI(path), Path: path, Source: source}) {
		if diagnostic.Code == "VB014" {
			recovery = diagnostic
			break
		}
	}
	if recovery.Code == "" {
		t.Fatal("expected VB014 diagnostic")
	}
	if recovery.Range.Start.Line != 5 || recovery.Range.Start.Character != 2 {
		t.Fatalf("VB014 range = %+v, want parent End If location", recovery.Range)
	}
	if !strings.Contains(recovery.Message, "Possible missing 'End If' for multiline If block opened at line 4.") {
		t.Fatalf("VB014 message = %q", recovery.Message)
	}
}

func TestJSONRPCPublishesParserRecoveryContextAndRange(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	ctx, cancel := context.WithCancel(context.Background())
	defer cancel()
	serverSide, clientSide := net.Pipe()
	serverConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(serverSide, jsonrpc2.VSCodeObjectCodec{}), rpcHandler{handler: &s.handler})
	defer func() { _ = serverConn.Close() }()
	recorder := &rpcRecorder{}
	clientConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(clientSide, jsonrpc2.VSCodeObjectCodec{}), recorder)
	defer func() { _ = clientConn.Close() }()

	var initResult protocol.InitializeResult
	if err := clientConn.Call(ctx, string(protocol.MethodInitialize), protocol.InitializeParams{}, &initResult); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nSub Main(\n    Range(\"A1\").Value = 1\nEnd Sub\n"
	var expected intel.Diagnostic
	for _, diagnostic := range s.analyzer.Diagnostics(intel.Document{URI: uri, Path: path, Source: source}) {
		if diagnostic.Code == "VB014" {
			expected = diagnostic
			break
		}
	}
	if expected.Code == "" {
		t.Fatal("expected analyzer VB014 diagnostic")
	}

	if err := clientConn.Notify(ctx, string(protocol.MethodTextDocumentDidOpen), protocol.DidOpenTextDocumentParams{
		TextDocument: protocol.TextDocumentItem{
			URI:        protocol.DocumentUri(uri),
			LanguageID: "vba",
			Version:    1,
			Text:       source,
		},
	}); err != nil {
		t.Fatal(err)
	}

	waitCtx, waitCancel := context.WithTimeout(context.Background(), jsonrpcDiagnosticsWaitTimeout)
	matched := recorder.waitForDiagnostics(waitCtx, func(params []protocol.PublishDiagnosticsParams) bool {
		for _, params := range params {
			for _, diagnostic := range params.Diagnostics {
				if diagnostic.Message != expected.Message {
					continue
				}
				if int(diagnostic.Range.Start.Line) != expected.Range.Start.Line ||
					int(diagnostic.Range.Start.Character) != expected.Range.Start.Character ||
					int(diagnostic.Range.End.Line) != expected.Range.End.Line ||
					int(diagnostic.Range.End.Character) != expected.Range.End.Character {
					t.Fatalf("published VB014 = %+v, want message and range from %+v", diagnostic, expected)
				}
				return true
			}
		}
		return false
	})
	waitCancel()
	if matched {
		return
	}
	t.Fatalf("VB014 publishDiagnostics missing: %+v", recorder.publishDiagnostics())
}

func TestJSONRPCPublishesProcedureNameConstantDiagnostics(t *testing.T) {
	root := t.TempDir()
	cfg := config.Default()
	cfg.Lint.ProcedureNameConstant = config.ProcedureNameConstantConfig{Enabled: true, ConstantName: "PROCEDURE_NAME"}
	s, cleanup, err := New(Options{RootDir: root, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	ctx, cancel := context.WithCancel(context.Background())
	defer cancel()
	serverSide, clientSide := net.Pipe()
	serverConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(serverSide, jsonrpc2.VSCodeObjectCodec{}), rpcHandler{handler: &s.handler})
	recorder := &rpcRecorder{}
	clientConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(clientSide, jsonrpc2.VSCodeObjectCodec{}), recorder)
	defer func() { _ = clientConn.Close() }()

	var initResult protocol.InitializeResult
	if err := clientConn.Call(ctx, string(protocol.MethodInitialize), protocol.InitializeParams{}, &initResult); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	mismatch := "Option Explicit\nPublic Sub Foo()\n    Const PROCEDURE_NAME As String = \"OldName\"\nEnd Sub\n"
	if err := clientConn.Notify(ctx, string(protocol.MethodTextDocumentDidOpen), protocol.DidOpenTextDocumentParams{
		TextDocument: protocol.TextDocumentItem{URI: protocol.DocumentUri(uri), LanguageID: "vba", Version: 1, Text: mismatch},
	}); err != nil {
		t.Fatal(err)
	}

	seenMismatch := false
	waitCtx, waitCancel := context.WithTimeout(context.Background(), jsonrpcDiagnosticsWaitTimeout)
	seenMismatch = recorder.waitForDiagnostics(waitCtx, func(params []protocol.PublishDiagnosticsParams) bool {
		for _, params := range params {
			for _, diag := range params.Diagnostics {
				if strings.Contains(diag.Message, `Local constant "PROCEDURE_NAME" is "OldName" but its enclosing procedure is "Foo".`) {
					return true
				}
			}
		}
		return false
	})
	waitCancel()
	if !seenMismatch {
		_ = serverConn.Close()
		t.Fatalf("VB044 publishDiagnostics missing: %+v", recorder.publishDiagnostics())
	}
	before := len(recorder.publishDiagnostics())
	matching := "Option Explicit\nPublic Sub Foo()\n    Const PROCEDURE_NAME As String = \"Foo\"\nEnd Sub\n"
	if err := clientConn.Notify(ctx, string(protocol.MethodTextDocumentDidChange), protocol.DidChangeTextDocumentParams{
		TextDocument: protocol.VersionedTextDocumentIdentifier{
			TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Version:                2,
		},
		ContentChanges: []any{map[string]any{"text": matching}},
	}); err != nil {
		t.Fatal(err)
	}
	waitCtx, waitCancel = context.WithTimeout(context.Background(), jsonrpcDiagnosticsWaitTimeout)
	cleared := recorder.waitForDiagnostics(waitCtx, func(published []protocol.PublishDiagnosticsParams) bool {
		if len(published) <= before {
			return false
		}
		latest := published[len(published)-1]
		for _, diag := range latest.Diagnostics {
			if strings.Contains(diag.Message, "enclosing procedure") {
				return false
			}
		}
		return true
	})
	waitCancel()
	if cleared {
		_ = serverConn.Close()
		return
	}
	_ = serverConn.Close()
	t.Fatalf("VB044 diagnostic did not clear after didChange: %+v", recorder.publishDiagnostics())
}

func TestJSONRPCPublishesAnalyzerDiagnostics(t *testing.T) {
	root := t.TempDir()
	cfg := config.Default()
	cfg.Analyze.DetectDictionaryIterationValueUsage = true
	s, cleanup, err := New(Options{RootDir: root, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	ctx, cancel := context.WithCancel(context.Background())
	defer cancel()
	serverSide, clientSide := net.Pipe()
	serverConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(serverSide, jsonrpc2.VSCodeObjectCodec{}), rpcHandler{handler: &s.handler})
	recorder := &rpcRecorder{}
	clientConn := jsonrpc2.NewConn(ctx, jsonrpc2.NewBufferedStream(clientSide, jsonrpc2.VSCodeObjectCodec{}), recorder)
	defer func() { _ = clientConn.Close() }()

	var initResult protocol.InitializeResult
	if err := clientConn.Call(ctx, string(protocol.MethodInitialize), protocol.InitializeParams{}, &initResult); err != nil {
		t.Fatal(err)
	}

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	if err := clientConn.Notify(ctx, string(protocol.MethodTextDocumentDidOpen), protocol.DidOpenTextDocumentParams{
		TextDocument: protocol.TextDocumentItem{
			URI:        protocol.DocumentUri(uri),
			LanguageID: "vba",
			Version:    1,
			Text:       "Option Explicit\nSub Test()\n    Dim deck As Collection\n    Dim found As Range\n    Dim dict As Scripting.Dictionary\n    Dim item As Variant\n    Set found = Range(\"A:A\").Find(\"x\")\n    Debug.Print found.Address\n    If deck Is Nothing Or deck.Count = 0 Then Exit Sub\n    For Each item In dict\n        Debug.Print item.Name\n    Next item\nEnd Sub\n",
		},
	}); err != nil {
		t.Fatal(err)
	}

	waitCtx, waitCancel := context.WithTimeout(context.Background(), jsonrpcDiagnosticsWaitTimeout)
	matched := recorder.waitForDiagnostics(waitCtx, func(params []protocol.PublishDiagnosticsParams) bool {
		seenRangeFind := false
		seenObjectGuard := false
		seenDictionaryIteration := false
		for _, params := range params {
			for _, diag := range params.Diagnostics {
				if strings.Contains(diag.Message, "Range.Find result found is dereferenced") {
					seenRangeFind = true
				}
				if strings.Contains(diag.Message, "non-short-circuit boolean expression") {
					seenObjectGuard = true
				}
				if strings.Contains(diag.Message, "is iterated directly from dict") {
					seenDictionaryIteration = true
				}
			}
		}
		return seenRangeFind && seenObjectGuard && seenDictionaryIteration
	})
	waitCancel()
	if matched {
		_ = serverConn.Close()
		return
	}
	_ = serverConn.Close()
	t.Fatalf("analyzer publishDiagnostics missing VBA201, VBA212, or VBA213: %+v", recorder.publishDiagnostics())
}

func TestFormattingReturnsFullDocumentEditFromOpenDocument(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nSub Test()\nIf True Then\nDebug.Print \"ok\"\nEnd If\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}

	edits, err := s.formatting(nil, &protocol.DocumentFormattingParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
		Options:      protocol.FormattingOptions{"tabSize": 4, "insertSpaces": true},
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(edits) != 1 {
		t.Fatalf("formatting edits = %+v, want one full-document edit", edits)
	}
	if edits[0].Range.Start.Line != 0 || edits[0].Range.Start.Character != 0 {
		t.Fatalf("formatting edit start = %+v, want document start", edits[0].Range.Start)
	}
	if edits[0].Range.End.Line != 6 || edits[0].Range.End.Character != 0 {
		t.Fatalf("formatting edit end = %+v, want document end", edits[0].Range.End)
	}
	want := "Option Explicit\n\nSub Test()\n    If True Then\n        Debug.Print \"ok\"\n    End If\nEnd Sub\n"
	if edits[0].NewText != want {
		t.Fatalf("formatted text:\n%q\nwant:\n%q", edits[0].NewText, want)
	}
}

func TestFormattingAppliesCasingOptions(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "option explicit\n\nsub Test()\nmsgbox vbexclamation\nend sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}

	edits, err := s.formatting(nil, &protocol.DocumentFormattingParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
		Options:      protocol.FormattingOptions{"tabSize": 4, "insertSpaces": true},
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(edits) != 1 {
		t.Fatalf("formatting edits = %+v, want one full-document edit", edits)
	}
	if !strings.Contains(edits[0].NewText, "Option Explicit") ||
		!strings.Contains(edits[0].NewText, "MsgBox vbExclamation") {
		t.Fatalf("formatted text did not apply casing:\n%s", edits[0].NewText)
	}
}

func TestFormattingHonorsDisabledCasingOptions(t *testing.T) {
	root := t.TempDir()
	cfg := config.Default()
	cfg.Fmt.KeywordCasing = false
	cfg.Fmt.BuiltinCasing = false
	s, cleanup, err := New(Options{RootDir: root, Config: cfg})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "option explicit\n\nsub Test()\nmsgbox vbexclamation\nend sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}

	edits, err := s.formatting(nil, &protocol.DocumentFormattingParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
		Options:      protocol.FormattingOptions{"tabSize": 4, "insertSpaces": true},
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(edits) != 1 {
		t.Fatalf("formatting edits = %+v, want indentation edit only", edits)
	}
	if strings.Contains(edits[0].NewText, "Option Explicit") ||
		strings.Contains(edits[0].NewText, "MsgBox") ||
		strings.Contains(edits[0].NewText, "vbExclamation") {
		t.Fatalf("disabled casing options should preserve casing:\n%s", edits[0].NewText)
	}
}

func TestFormattingSkipsFrmDocuments(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "forms", "UserForm1.frm")
	uri := pathToFileURI(path)
	if _, err := s.docs.open(uri, "VERSION 5.00\nBegin VB.Form UserForm1\nEnd\n"); err != nil {
		t.Fatal(err)
	}
	edits, err := s.formatting(nil, &protocol.DocumentFormattingParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
		Options:      protocol.FormattingOptions{"tabSize": 4, "insertSpaces": true},
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(edits) != 0 {
		t.Fatalf("frm formatting edits = %+v, want none", edits)
	}
}

func TestFormattingSkipsInvalidSyntaxWithoutError(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nSub Test()\n    If Range(\"A1\").Value = Then\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}

	edits, err := s.formatting(nil, &protocol.DocumentFormattingParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
		Options:      protocol.FormattingOptions{"tabSize": 4, "insertSpaces": true},
	})
	if err != nil {
		t.Fatalf("formatting invalid syntax returned error: %v", err)
	}
	if len(edits) != 0 {
		t.Fatalf("invalid syntax formatting edits = %+v, want none", edits)
	}
}

func TestInitializeAdvertisesSemanticTokensProvider(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	result, err := s.initialize(nil, &protocol.InitializeParams{})
	if err != nil {
		t.Fatal(err)
	}
	init, ok := result.(protocol.InitializeResult)
	if !ok {
		t.Fatalf("initialize result = %T, want InitializeResult", result)
	}
	provider, ok := init.Capabilities.SemanticTokensProvider.(*protocol.SemanticTokensOptions)
	if !ok {
		t.Fatalf("semanticTokensProvider = %T, want *SemanticTokensOptions", init.Capabilities.SemanticTokensProvider)
	}
	full, ok := provider.Full.(protocol.SemanticDelta)
	if !ok || full.Delta == nil || !*full.Delta {
		t.Fatalf("semantic full provider = %+v, want delta support", provider.Full)
	}
	if provider.Range != nil {
		t.Fatalf("semantic range provider = %+v, want nil", provider.Range)
	}
	if !containsString(provider.Legend.TokenTypes, "function") || !containsString(provider.Legend.TokenTypes, "property") {
		t.Fatalf("semantic token legend missing expected types: %+v", provider.Legend.TokenTypes)
	}
	if !containsString(provider.Legend.TokenModifiers, "defaultLibrary") {
		t.Fatalf("semantic token modifiers missing defaultLibrary: %+v", provider.Legend.TokenModifiers)
	}
}

func TestInitializeAdvertisesIncrementalDocumentSync(t *testing.T) {
	s, cleanup, err := New(Options{RootDir: t.TempDir(), Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	result, err := s.initialize(nil, &protocol.InitializeParams{})
	if err != nil {
		t.Fatal(err)
	}
	init := result.(protocol.InitializeResult)
	options, ok := init.Capabilities.TextDocumentSync.(*protocol.TextDocumentSyncOptions)
	if !ok || options.Change == nil || *options.Change != protocol.TextDocumentSyncKindIncremental {
		t.Fatalf("textDocumentSync = %+v, want incremental options", init.Capabilities.TextDocumentSync)
	}
}

func TestDidChangeAppliesRangesTracksVersionsAndIgnoresStaleChanges(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	s.diagnostics = func(context.Context, intel.Document) []intel.Diagnostic { return nil }
	uri := pathToFileURI(filepath.Join(root, "src", "modules", "Main.bas"))
	ctx := &glsp.Context{Notify: func(string, any) {}}
	if err := s.didOpen(ctx, &protocol.DidOpenTextDocumentParams{TextDocument: protocol.TextDocumentItem{
		URI: protocol.DocumentUri(uri), LanguageID: "vba", Version: 1, Text: "' 日本語 😀\r\nDim 名前 As String\r\n",
	}}); err != nil {
		t.Fatal(err)
	}
	if err := s.didChange(ctx, &protocol.DidChangeTextDocumentParams{
		TextDocument: protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)}, Version: 2},
		ContentChanges: []any{
			protocol.TextDocumentContentChangeEvent{Range: protocolRange(0, 6, 0, 8), Text: "🚀"},
			protocol.TextDocumentContentChangeEvent{Range: protocolRange(1, 4, 1, 6), Text: "値"},
		},
	}); err != nil {
		t.Fatal(err)
	}
	doc, err := s.docs.getOrRead(uri)
	if err != nil || doc.Version != 2 || doc.Source != "' 日本語 🚀\r\nDim 値 As String\r\n" {
		t.Fatalf("ranged change document = %+v, err=%v", doc, err)
	}
	active := doc.Snapshot
	if err := s.didChange(ctx, &protocol.DidChangeTextDocumentParams{
		TextDocument:   protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)}, Version: 3},
		ContentChanges: []any{protocol.TextDocumentContentChangeEvent{Range: protocolRange(0, 7, 0, 7), Text: "x"}},
	}); err != nil {
		t.Fatal(err)
	}
	doc, err = s.docs.getOrRead(uri)
	if err != nil || doc.Snapshot != active || doc.Version != 2 {
		t.Fatalf("invalid UTF-16 range changed document = %+v, err=%v", doc, err)
	}
	if err := s.didChange(ctx, &protocol.DidChangeTextDocumentParams{
		TextDocument:   protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)}, Version: 2},
		ContentChanges: []any{protocol.TextDocumentContentChangeEventWhole{Text: "stale"}},
	}); err != nil {
		t.Fatal(err)
	}
	doc, err = s.docs.getOrRead(uri)
	if err != nil || doc.Snapshot != active || doc.Source != "' 日本語 🚀\r\nDim 値 As String\r\n" {
		t.Fatalf("stale replacement changed document = %+v, err=%v", doc, err)
	}
	unknownURI := pathToFileURI(filepath.Join(root, "src", "modules", "Unknown.bas"))
	if err := s.didChange(ctx, &protocol.DidChangeTextDocumentParams{
		TextDocument:   protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(unknownURI)}, Version: 1},
		ContentChanges: []any{protocol.TextDocumentContentChangeEvent{Range: protocolRange(0, 0, 0, 0), Text: "x"}},
	}); err != nil {
		t.Fatal(err)
	}
	if _, err := s.docs.getOrRead(unknownURI); err == nil {
		t.Fatal("unopened ranged change created a document")
	}
	if err := s.didChange(ctx, &protocol.DidChangeTextDocumentParams{
		TextDocument:   protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(unknownURI)}, Version: 1},
		ContentChanges: []any{protocol.TextDocumentContentChangeEventWhole{Text: "full fallback"}},
	}); err != nil {
		t.Fatal(err)
	}
	fallback, err := s.docs.getOrRead(unknownURI)
	if err != nil || fallback.Source != "full fallback" || fallback.Version != 1 {
		t.Fatalf("full replacement fallback = %+v, err=%v", fallback, err)
	}
}

func TestInitializeAdvertisesCodeLensProviderAndParsesConfig(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	activePath := filepath.Join(root, "src", "modules", "Active.bas")
	openPath := filepath.Join(root, "src", "modules", "Open.bas")
	result, err := s.initialize(nil, &protocol.InitializeParams{
		InitializationOptions: map[string]any{
			"codeLens": map[string]any{
				"enabled":        true,
				"runProcedure":   false,
				"runTests":       true,
				"userFormEvents": true,
			},
			"declarationPriority": map[string]any{
				"activeDocumentUri": pathToFileURI(activePath),
				"openDocumentUris":  []any{pathToFileURI(openPath)},
			},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	init, ok := result.(protocol.InitializeResult)
	if !ok {
		t.Fatalf("initialize result = %T, want InitializeResult", result)
	}
	if init.Capabilities.CodeLensProvider == nil || init.Capabilities.CodeLensProvider.ResolveProvider == nil || *init.Capabilities.CodeLensProvider.ResolveProvider {
		t.Fatalf("codeLensProvider = %+v, want resolveProvider=false", init.Capabilities.CodeLensProvider)
	}
	if s.codeLensConfig.RunProcedure || !s.codeLensConfig.RunTests || !s.codeLensConfig.UserFormEvents {
		t.Fatalf("codeLensConfig = %+v", s.codeLensConfig)
	}
	experimental, ok := init.Capabilities.Experimental.(map[string]any)
	if !ok || experimental["declarationPriority"] != true {
		t.Fatalf("experimental capabilities = %+v", init.Capabilities.Experimental)
	}
	for _, path := range []string{activePath, openPath} {
		if got := s.analysis.initialPriorityHints[symbolFileKey(path)]; got != declarationPriorityActive {
			t.Fatalf("declaration priority hint for %q = %d, want %d", path, got, declarationPriorityActive)
		}
	}
}

func TestActiveDocumentNotificationPromotesDeclarationPath(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Active.bas")
	s.handleCustomNotification(context.Background(), "xlflow/didChangeActiveDocument", []byte(fmt.Sprintf(`{"uri":%q}`, pathToFileURI(path))))
	if got := s.analysis.initialPriorityHints[symbolFileKey(path)]; got != declarationPriorityActive {
		t.Fatalf("active declaration priority = %d, want %d", got, declarationPriorityActive)
	}
	s.handleCustomNotification(context.Background(), "xlflow/didChangeActiveDocument", []byte(`{"uri":null}`))
}

func TestPrepareRenameAndRenameReturnWorkspaceEdit(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nPrivate Sub Test()\n    Dim lastRow As Long\n    lastRow = 1\nEnd Sub\n"
	ctx := &glsp.Context{Notify: func(string, any) {}}
	if err := s.didOpen(ctx, &protocol.DidOpenTextDocumentParams{TextDocument: protocol.TextDocumentItem{
		URI: protocol.DocumentUri(uri), Version: 1, Text: source,
	}}); err != nil {
		t.Fatal(err)
	}
	waitForWorkspaceSymbol(t, s.analysis, "Test")

	prepare, err := s.prepareRename(nil, &protocol.PrepareRenameParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 3, Character: 6},
		},
	})
	if err != nil {
		t.Fatal(err)
	}
	prepared, ok := prepare.(protocol.RangeWithPlaceholder)
	if !ok {
		t.Fatalf("prepareRename result = %T, want RangeWithPlaceholder", prepare)
	}
	if prepared.Placeholder != "lastRow" || prepared.Range.Start.Line != 2 {
		t.Fatalf("prepareRename = %+v, want declaration range for lastRow", prepared)
	}

	edit, err := s.rename(nil, &protocol.RenameParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 3, Character: 6},
		},
		NewName: "lastDataRow",
	})
	if err != nil {
		t.Fatal(err)
	}
	changes := edit.Changes[protocol.DocumentUri(uri)]
	if len(changes) != 2 {
		t.Fatalf("rename changes = %+v, want declaration and assignment edits", changes)
	}
	if changes[0].NewText != "lastDataRow" || changes[1].NewText != "lastDataRow" {
		t.Fatalf("rename edit texts = %+v", changes)
	}
}

func TestPrepareRenameReturnsClearRejection(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nPrivate Sub Test()\n    Range(\"A1\").Value = 1\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}

	_, err = s.prepareRename(nil, &protocol.PrepareRenameParams{
		TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
			Position:     protocol.Position{Line: 2, Character: 18},
		},
	})
	if err == nil || !strings.Contains(err.Error(), "cannot rename external host member") {
		t.Fatalf("prepareRename host member error = %v", err)
	}
}

func TestCodeLensHonorsConfiguration(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	if _, err := s.docs.open(uri, "Option Explicit\nPublic Sub RunReport()\nEnd Sub\nPublic Sub Test_RunReport()\nEnd Sub\n"); err != nil {
		t.Fatal(err)
	}
	s.codeLensConfig = intel.DefaultCodeLensConfig()
	s.codeLensConfig.RunProcedure = false
	lenses, err := s.codeLens(nil, &protocol.CodeLensParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(lenses) != 1 || lenses[0].Command == nil || lenses[0].Command.Command != "xlflow.runTestProcedure" {
		t.Fatalf("lenses with runProcedure=false = %+v", lenses)
	}

	s.codeLensConfig = intel.DefaultCodeLensConfig()
	s.codeLensConfig.RunTests = false
	lenses, err = s.codeLens(nil, &protocol.CodeLensParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(lenses) != 1 || lenses[0].Command == nil || lenses[0].Command.Command != "xlflow.runProcedure" {
		t.Fatalf("lenses with runTests=false = %+v", lenses)
	}

	s.codeLensConfig = intel.DefaultCodeLensConfig()
	s.codeLensConfig.Enabled = false
	lenses, err = s.codeLens(nil, &protocol.CodeLensParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(lenses) != 0 {
		t.Fatalf("lenses with enabled=false = %+v", lenses)
	}
}

func TestSemanticTokensFullUsesOpenDocumentAndValidEncoding(t *testing.T) {
	root := t.TempDir()
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default()})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()

	path := filepath.Join(root, "src", "modules", "Main.bas")
	uri := pathToFileURI(path)
	source := "Option Explicit\nSub OpenName()\n    Range(\"A1\").Value = xlLandscape\nEnd Sub\n"
	if _, err := s.docs.open(uri, source); err != nil {
		t.Fatal(err)
	}
	tokens, err := s.semanticTokensFull(nil, &protocol.SemanticTokensParams{
		TextDocument: protocol.TextDocumentIdentifier{URI: protocol.DocumentUri(uri)},
	})
	if err != nil {
		t.Fatal(err)
	}
	if len(tokens.Data) == 0 || len(tokens.Data)%5 != 0 {
		t.Fatalf("semantic token data length = %d, want non-empty multiple of 5: %+v", len(tokens.Data), tokens.Data)
	}
	decoded := decodeSemanticTokenTypes(tokens.Data)
	if !containsString(decoded, "function") {
		t.Fatalf("semantic token data missing function token: decoded=%+v data=%+v", decoded, tokens.Data)
	}
	if !containsString(decoded, "property") {
		t.Fatalf("semantic token data missing property token: decoded=%+v data=%+v", decoded, tokens.Data)
	}
	if !containsString(decoded, "enumMember") {
		t.Fatalf("semantic token data missing enum member token: decoded=%+v data=%+v", decoded, tokens.Data)
	}
	assertSemanticTokenDeltasValid(t, tokens.Data)
}

type rpcRecorder struct {
	mu                sync.Mutex
	methodsSeen       []string
	paramsSeen        map[string][]json.RawMessage
	diagnosticsSignal chan struct{}
}

func (r *rpcRecorder) Handle(ctx context.Context, conn *jsonrpc2.Conn, req *jsonrpc2.Request) {
	r.mu.Lock()
	r.methodsSeen = append(r.methodsSeen, req.Method)
	if r.paramsSeen == nil {
		r.paramsSeen = map[string][]json.RawMessage{}
	}
	if req.Params != nil {
		copied := append(json.RawMessage(nil), (*req.Params)...)
		r.paramsSeen[req.Method] = append(r.paramsSeen[req.Method], copied)
	}
	if req.Method == string(protocol.ServerTextDocumentPublishDiagnostics) {
		if r.diagnosticsSignal == nil {
			r.diagnosticsSignal = make(chan struct{}, 1)
		}
		select {
		case r.diagnosticsSignal <- struct{}{}:
		default:
		}
	}
	r.mu.Unlock()
	if !req.Notif {
		_ = conn.ReplyWithError(ctx, req.ID, &jsonrpc2.Error{Code: jsonrpc2.CodeMethodNotFound, Message: "method not found"})
	}
}

func (r *rpcRecorder) methods() []string {
	r.mu.Lock()
	defer r.mu.Unlock()
	return append([]string(nil), r.methodsSeen...)
}

func (r *rpcRecorder) publishDiagnostics() []protocol.PublishDiagnosticsParams {
	r.mu.Lock()
	defer r.mu.Unlock()
	var out []protocol.PublishDiagnosticsParams
	for _, raw := range r.paramsSeen[string(protocol.ServerTextDocumentPublishDiagnostics)] {
		var params protocol.PublishDiagnosticsParams
		if err := json.Unmarshal(raw, &params); err == nil {
			out = append(out, params)
		}
	}
	return out
}

func (r *rpcRecorder) waitForDiagnostics(ctx context.Context, predicate func([]protocol.PublishDiagnosticsParams) bool) bool {
	if ctx == nil {
		ctx = context.Background()
	}
	for {
		if predicate(r.publishDiagnostics()) {
			return true
		}
		r.mu.Lock()
		if r.diagnosticsSignal == nil {
			r.diagnosticsSignal = make(chan struct{}, 1)
		}
		signal := r.diagnosticsSignal
		r.mu.Unlock()
		select {
		case <-ctx.Done():
			return false
		case <-signal:
		}
	}
}

func hasCompletionItem(items []protocol.CompletionItem, label string) bool {
	_, ok := findCompletionItem(items, label)
	return ok
}

func findCompletionItem(items []protocol.CompletionItem, label string) (protocol.CompletionItem, bool) {
	for _, item := range items {
		if item.Label == label {
			return item, true
		}
	}
	return protocol.CompletionItem{}, false
}

func hasWorkspaceSymbol(items []protocol.SymbolInformation, name string) bool {
	for _, item := range items {
		if item.Name == name {
			return true
		}
	}
	return false
}

func containsString(items []string, needle string) bool {
	for _, item := range items {
		if item == needle {
			return true
		}
	}
	return false
}

func decodeSemanticTokenTypes(data []protocol.UInteger) []string {
	var out []string
	for i := 0; i+4 < len(data); i += 5 {
		typeIndex := int(data[i+3])
		if typeIndex >= 0 && typeIndex < len(intel.SemanticTokenTypes) {
			out = append(out, intel.SemanticTokenTypes[typeIndex])
		}
	}
	return out
}

func assertSemanticTokenDeltasValid(t *testing.T, data []protocol.UInteger) {
	t.Helper()
	line, character := 0, 0
	for i := 0; i+4 < len(data); i += 5 {
		deltaLine := int(data[i])
		deltaStart := int(data[i+1])
		length := int(data[i+2])
		if length <= 0 {
			t.Fatalf("semantic token at %d has non-positive length: %+v", i, data[i:i+5])
		}
		if deltaLine == 0 {
			if deltaStart < 0 {
				t.Fatalf("semantic token at %d has negative delta start: %+v", i, data[i:i+5])
			}
			character += deltaStart
		} else {
			line += deltaLine
			character = deltaStart
		}
		if line < 0 || character < 0 {
			t.Fatalf("semantic token at %d decoded to negative position: line=%d character=%d", i, line, character)
		}
	}
}
