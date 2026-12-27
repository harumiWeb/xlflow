package lspserver

import (
	"context"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	protocol "github.com/tliron/glsp/protocol_3_16"
)

func TestCompletionItemKindEventAndFallback(t *testing.T) {
	for _, tc := range []struct {
		kind string
		want protocol.CompletionItemKind
	}{
		{"event", protocol.CompletionItemKindEvent},
		{"EvEnT", protocol.CompletionItemKindEvent},
		{"method", protocol.CompletionItemKindMethod},
		{"property", protocol.CompletionItemKindProperty},
		{"future-kind", protocol.CompletionItemKindText},
		{"", protocol.CompletionItemKindText},
	} {
		t.Run(tc.kind, func(t *testing.T) {
			if got := completionItemKind(tc.kind); got != tc.want {
				t.Fatalf("completionItemKind(%q) = %d, want %d", tc.kind, got, tc.want)
			}
		})
	}
}

func TestJSONRPCCompletionDeclaredMemberKinds(t *testing.T) {
	root, typeDBDir := t.TempDir(), t.TempDir()
	// Synthetic local metadata exercises the supported Events category without
	// changing portable catalogs or requiring Office extraction.
	metadata := `{"types":[{"name":"Test.Widget","library":"Test","aliases":["WidgetAlias"],"default_member":"Synthetic","default_member_type":"String","properties":[{"name":"Shared","return_type":"String"}],"methods":[{"name":"shared","return_type":"Variant"},{"name":"Both","return_type":"Variant"}],"events":[{"name":"Changed","return_type":"Void"},{"name":"SHARED"},{"name":"both"}]}]}`
	manifest := `{"schema_version":1,"generator":"xlflow","catalog_revision":6,"platform":"linux","arch":"amd64","libraries":[{"name":"Test","output":"local.json"}]}`
	for name, contents := range map[string]string{"local.json": metadata, "manifest.json": manifest} {
		if err := os.WriteFile(filepath.Join(typeDBDir, name), []byte(contents), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	s, cleanup, err := New(Options{RootDir: root, Config: config.Default(), TypeDBDir: typeDBDir})
	if err != nil {
		t.Fatal(err)
	}
	defer cleanup()
	ctx, cancel := context.WithTimeout(t.Context(), jsonrpcIntegrationTimeout)
	defer cancel()
	client, done := startStdioTest(t, ctx, s, &rpcRecorder{})
	if err := client.Call(ctx, "initialize", protocol.InitializeParams{}, nil); err != nil {
		t.Fatal(err)
	}
	uri := protocol.DocumentUri(pathToFileURI(filepath.Join(root, "Main.bas")))
	source := "Option Explicit\nSub Example()\n Dim obj As WidgetAlias\n obj.\n Dim unknown As MissingWidget\n unknown.\nEnd Sub\n"
	if err := client.Notify(ctx, "textDocument/didOpen", protocol.DidOpenTextDocumentParams{
		TextDocument: protocol.TextDocumentItem{URI: uri, LanguageID: "vba", Version: 1, Text: source},
	}); err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name      string
		line, col protocol.UInteger
	}{
		{"alias", 3, 5},
		{"unknown receiver", 5, 9},
	} {
		t.Run(tc.name, func(t *testing.T) {
			var list protocol.CompletionList
			if err := client.Call(ctx, "textDocument/completion", protocol.CompletionParams{
				TextDocumentPositionParams: protocol.TextDocumentPositionParams{
					TextDocument: protocol.TextDocumentIdentifier{URI: uri},
					Position:     protocol.Position{Line: tc.line, Character: tc.col},
				},
			}, &list); err != nil {
				t.Fatal(err)
			}
			if tc.name == "unknown receiver" {
				for _, item := range list.Items {
					if strings.EqualFold(item.Label, "Changed") || (item.Kind != nil && *item.Kind == protocol.CompletionItemKindEvent) {
						t.Fatalf("unknown receiver borrowed an event: %+v", item)
					}
				}
				return
			}
			if len(list.Items) != 4 {
				t.Fatalf("completions = %+v, want four deduplicated members", list.Items)
			}
			for _, want := range []struct {
				label, returnType string
				kind              protocol.CompletionItemKind
			}{
				{"Changed", "Void", protocol.CompletionItemKindEvent},
				{"Shared", "String", protocol.CompletionItemKindProperty},
				{"Both", "Variant", protocol.CompletionItemKindMethod},
				{"Synthetic", "String", protocol.CompletionItemKindProperty},
			} {
				item, ok := findCompletionItem(list.Items, want.label)
				if !ok || item.Kind == nil || *item.Kind != want.kind || item.Detail == nil || !strings.Contains(*item.Detail, " As "+want.returnType) {
					t.Errorf("%s = %+v, want kind %d and return %s", want.label, item, want.kind, want.returnType)
				}
			}
		})
	}
	if err := client.Call(ctx, "shutdown", nil, nil); err != nil {
		t.Fatal(err)
	}
	if err := client.Notify(ctx, "exit", nil); err != nil {
		t.Fatal(err)
	}
	waitStdioExit(t, ctx, done, nil)
}
