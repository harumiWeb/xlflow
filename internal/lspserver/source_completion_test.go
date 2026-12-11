package lspserver

import (
	"fmt"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	protocol "github.com/tliron/glsp/protocol_3_16"
)

func TestCompletionSourceQualifiersIncrementalOverlay(t *testing.T) {
	root := t.TempDir()
	writeCallHierarchyModule(t, root, "ModTools", "Public Const PUBLIC_VALUE As Long = 7\nPublic Enum PublicMode\nModeOne = 1\nEnd Enum\nPublic Type PublicRecord\nValue As Long\nEnd Type\nPublic Sub RunTask()\nEnd Sub\n")
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default(), PerformanceLog: true})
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
	uri := protocol.DocumentUri(pathToFileURI(filepath.Join(root, "src", "modules", "Consumer.bas")))
	// Many unrelated bodies must stay outside the interactive symbol path.
	var tail strings.Builder
	for i := range 500 {
		fmt.Fprintf(&tail, "\nSub Unrelated%d()\nDim n As Long\nn = %d\nEnd Sub\n", i, i)
	}
	source := "Option Explicit\nSub Probe()\n    Mo\nEnd Sub\n" + tail.String()
	if _, err := s.docs.open(string(uri), source); err != nil {
		t.Fatal(err)
	}
	complete := func(line, character int, want string, kind protocol.CompletionItemKind) protocol.CompletionItem {
		t.Helper()
		result, err := s.completion(nil, &protocol.CompletionParams{TextDocumentPositionParams: protocol.TextDocumentPositionParams{
			TextDocument: protocol.TextDocumentIdentifier{URI: uri}, Position: protocol.Position{Line: protocol.UInteger(line), Character: protocol.UInteger(character)},
		}})
		if err != nil {
			t.Fatal(err)
		}
		list := result.(protocol.CompletionList)
		item, ok := findCompletionItem(list.Items, want)
		if !ok || item.Kind == nil || *item.Kind != kind {
			t.Fatalf("%s (%d): %+v", want, kind, list.Items)
		}
		return item
	}
	beforeFallbacks := s.performance.counterTotal(performanceCounterInteractiveFullSymbolFallbacks)
	complete(2, 6, "ModTools", protocol.CompletionItemKindModule)
	version := protocol.Integer(1)
	for i, ch := range "dTools" {
		version++
		if err := s.didChange(nil, &protocol.DidChangeTextDocumentParams{
			TextDocument:   protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: uri}, Version: version},
			ContentChanges: []any{protocol.TextDocumentContentChangeEvent{Range: protocolRange(2, 6+i, 2, 6+i), Text: string(ch)}},
		}); err != nil {
			t.Fatal(err)
		}
		complete(2, 7+i, "ModTools", protocol.CompletionItemKindModule)
	}
	if got := s.performance.counterTotal(performanceCounterInteractiveFullSymbolFallbacks) - beforeFallbacks; got != 0 {
		t.Fatalf("module typing forced %d full-symbol fallbacks", got)
	}
	for _, tc := range []struct {
		line, want string
		kind       protocol.CompletionItemKind
	}{
		{"x = ModTools.PU", "PUBLIC_VALUE", protocol.CompletionItemKindConstant},
		{"x = PublicMode.Mo", "ModeOne", protocol.CompletionItemKindEnumMember},
		{"Dim rec As ModTools.Pu", "PublicRecord", protocol.CompletionItemKindStruct},
		{"Dim e As PublicM", "PublicMode", protocol.CompletionItemKindEnum},
	} {
		if _, err := s.docs.change(string(uri), "Sub Probe()\n    "+tc.line+"\nEnd Sub\n"); err != nil {
			t.Fatal(err)
		}
		item := complete(1, 4+len(tc.line), tc.want, tc.kind)
		edit, ok := item.TextEdit.(protocol.TextEdit)
		if !ok || edit.NewText != tc.want || edit.Range.End.Character != protocol.UInteger(4+len(tc.line)) {
			t.Fatalf("member/type edit = %+v", item.TextEdit)
		}
	}
	libURI := pathToFileURI(filepath.Join(root, "src", "modules", "ModTools.bas"))
	if _, err := s.docs.open(libURI, "Attribute VB_Name = \"FreshTools\"\nPublic Const FRESH_VALUE As Long = 9\n"); err != nil {
		t.Fatal(err)
	}
	if _, err := s.docs.change(string(uri), "Sub Probe()\n    Call Fr\nEnd Sub\n"); err != nil {
		t.Fatal(err)
	}
	complete(1, 11, "FreshTools", protocol.CompletionItemKindModule)
	if _, err := s.docs.change(string(uri), "Sub Probe()\n    x = FreshTools.FR\nEnd Sub\n"); err != nil {
		t.Fatal(err)
	}
	complete(1, 21, "FRESH_VALUE", protocol.CompletionItemKindConstant)
	uri = protocol.DocumentUri(libURI)
	self := "Attribute VB_Name = \"ModTools\"\nPublic Type PublicRecord\nValue As Long\nEnd Type\nSub Probe(ByVal ModTools As Variant)\n    Dim rec As ModTools.PublicR\nEnd Sub\n"
	if _, err := s.docs.change(libURI, self); err != nil {
		t.Fatal(err)
	}
	complete(5, len("    Dim rec As ModTools.PublicR"), "PublicRecord", protocol.CompletionItemKindStruct)
	if _, err := s.docs.change(libURI, strings.ReplaceAll(self, "ModTools.PublicR", "ModT")); err != nil {
		t.Fatal(err)
	}
	complete(5, len("    Dim rec As ModT"), "ModTools", protocol.CompletionItemKindModule)
}
