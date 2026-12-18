package lspserver

import (
	"context"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/tliron/glsp"
	protocol "github.com/tliron/glsp/protocol_3_16"
)

type referencePublication struct {
	params      protocol.PublishDiagnosticsParams
	fullVersion int32
}

type referenceEditFixture struct {
	s           *Server
	ctx         *glsp.Context
	uri         protocol.DocumentUri
	source      string
	results     chan referencePublication
	fullVersion atomic.Int32
	fullRuns    atomic.Uint64
	want        int
}

func newReferenceEditFixture(tb testing.TB, reads int, covered bool) *referenceEditFixture {
	tb.Helper()
	root, metadata := tb.TempDir(), tb.TempDir()
	cfg := config.Default()
	cfg.Semantic = refmetadata.Write(tb, metadata, covered)
	if err := config.Write(filepath.Join(root, config.FileName), cfg); err != nil {
		tb.Fatal(err)
	}
	path := filepath.Join(root, cfg.Src.Modules, "Main.bas")
	var body strings.Builder
	body.WriteString("Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Example()\nDim value As Long\nvalue = 1\n")
	for i := 0; i < reads; i++ {
		fmt.Fprintf(&body, "Debug.Print KnownExternal, Missing%04d\n", i)
	}
	body.WriteString("End Sub\n")
	if err := os.MkdirAll(filepath.Dir(path), 0700); err != nil {
		tb.Fatal(err)
	}
	if err := os.WriteFile(path, []byte(body.String()), 0600); err != nil {
		tb.Fatal(err)
	}
	s, cleanup, err := New(Options{RootDir: root, Config: cfg, TypeDBDir: metadata, Stderr: io.Discard})
	if err != nil {
		tb.Fatal(err)
	}
	tb.Cleanup(cleanup)
	if err := s.analysis.waitReady(); err != nil {
		tb.Fatal(err)
	}
	if project := s.analysis.projectSnapshot(); !project.Complete {
		tb.Fatalf("reference benchmark project must be complete: documents=%d", len(project.Documents))
	}
	s.diagnosticsDebounce = 0
	s.diagnosticsFullIdleDelay = 0
	f := &referenceEditFixture{s: s, uri: protocol.DocumentUri(pathToFileURI(path)), source: body.String(), results: make(chan referencePublication, 128)}
	if covered {
		f.want = reads
	}
	original := s.projectDiagnosticsRequest
	s.projectDiagnosticsRequest = func(ctx context.Context, request intel.DiagnosticRequest, project intel.ProjectAnalysisSnapshot) intel.DiagnosticResult {
		result := original(ctx, request, project)
		f.fullRuns.Add(1)
		f.fullVersion.Store(request.Document.Version)
		return result
	}
	f.ctx = &glsp.Context{Notify: func(method string, params any) {
		if method == string(protocol.ServerTextDocumentPublishDiagnostics) {
			select {
			case f.results <- referencePublication{params: params.(protocol.PublishDiagnosticsParams), fullVersion: f.fullVersion.Load()}:
			case <-tb.Context().Done():
			}
		}
	}}
	if err := s.didOpen(f.ctx, &protocol.DidOpenTextDocumentParams{TextDocument: protocol.TextDocumentItem{URI: f.uri, LanguageID: "vba", Version: 1, Text: f.source}}); err != nil {
		tb.Fatal(err)
	}
	f.wait(tb, 1)
	return f
}

func (f *referenceEditFixture) wait(tb testing.TB, version int32) protocol.PublishDiagnosticsParams {
	tb.Helper()
	deadline, cancel := context.WithTimeout(tb.Context(), time.Minute)
	defer cancel()
	for {
		select {
		case publication := <-f.results:
			params := publication.params
			// Version may be absent. Use the Full revision attested at enqueue,
			// not a later global value that could relabel an older Fast event.
			if params.URI != f.uri || (params.Version != nil && int32(*params.Version) != version) || publication.fullVersion != version {
				continue
			}
			count := 0
			for _, d := range params.Diagnostics {
				if d.Code != nil && d.Code.Value == "VB029" {
					count++
				}
			}
			if count != f.want {
				tb.Fatalf("reference coverage=%d diagnostics=%d version=%d", f.want, count, version)
			}
			return params
		case <-deadline.Done():
			tb.Fatalf("Full reference diagnostics did not publish version %d", version)
		}
	}
}

func TestIssue1022ReferenceWaitBindsQueuedPublication(t *testing.T) {
	f := &referenceEditFixture{uri: "file:///Main.bas", results: make(chan referencePublication, 2)}
	// Both production notifications omit Version. The first was queued by Fast
	// before revision 2 Full completed; receiving it after computation cannot
	// turn that old notification into the revision 2 Full publication.
	params := protocol.PublishDiagnosticsParams{URI: f.uri}
	f.results <- referencePublication{params: params, fullVersion: 1}
	f.fullVersion.Store(2)
	f.results <- referencePublication{params: params, fullVersion: 2}
	f.wait(t, 2)
	if len(f.results) != 0 {
		t.Fatal("accepted buffered Fast instead of consuming the Full publication")
	}
}

func (f *referenceEditFixture) edit(tb testing.TB, version int32) uint64 {
	tb.Helper()
	text := "2"
	if version%2 == 1 {
		text = "1"
	}
	if err := f.s.didChange(f.ctx, &protocol.DidChangeTextDocumentParams{TextDocument: protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: f.uri}, Version: version}, ContentChanges: []any{protocol.TextDocumentContentChangeEvent{Range: &protocol.Range{Start: protocol.Position{Line: 4, Character: 8}, End: protocol.Position{Line: 4, Character: 9}}, Text: text}}}); err != nil {
		tb.Fatal(err)
	}
	f.wait(tb, version)
	doc, err := f.s.docs.getOrRead(string(f.uri))
	if err != nil {
		tb.Fatal(err)
	}
	return doc.Snapshot.ParseCount()
}

func TestIssue1022ReferenceBenchmarkFixture(t *testing.T) {
	for _, covered := range []bool{false, true} {
		t.Run(fmt.Sprint(covered), func(t *testing.T) {
			f := newReferenceEditFixture(t, 16, covered)
			if parses := f.edit(t, 2); parses != 1 {
				t.Fatalf("parses=%d want 1", parses)
			}
		})
	}
}

// References are fixed before each server starts. This does not simulate or
// claim disk config/catalog hot reload. The exhaustive library is synthetic.
func BenchmarkIssue1022ReferenceEdits(b *testing.B) {
	for _, reads := range []int{16, 128} {
		for _, covered := range []bool{false, true} {
			b.Run(fmt.Sprintf("reads-%d/exhaustive-%t", reads, covered), func(b *testing.B) {
				f := newReferenceEditFixture(b, reads, covered)
				before := f.fullRuns.Load()
				var parses uint64
				version := int32(1)
				b.ReportAllocs()
				for b.Loop() {
					version++
					parses += f.edit(b, version)
				}
				b.ReportMetric(float64(f.fullRuns.Load()-before)/float64(b.N), "full-runs/op")
				b.ReportMetric(float64(parses)/float64(b.N), "parses/op")
				b.ReportMetric(float64(f.want), "VB029/op")
			})
		}
	}
}

// BenchmarkIssue1022ReferenceLoad includes manifest/catalog I/O, decoding and
// symbol-index construction. Unlike the edit benchmark, setup is not cached.
func BenchmarkIssue1022ReferenceLoad(b *testing.B) {
	for _, portable := range []bool{false, true} {
		b.Run(fmt.Sprintf("portable-%t", portable), func(b *testing.B) {
			dir := b.TempDir()
			cfg := config.SemanticConfig{ReferencesComplete: true}
			positive, missing := "KnownExternal", typedb.Absent
			if portable {
				positive, missing = "fmShowDropButtonWhenAlways", typedb.Incomplete
				for _, ref := range typedb.PortableReferences() {
					cfg.References = append(cfg.References, config.SemanticReference{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, LCID: ref.LCID})
				}
			} else {
				cfg = refmetadata.Write(b, dir, true)
			}
			b.ReportAllocs()
			for b.Loop() {
				result, err := semanticrefs.Load(dir, cfg)
				if err != nil {
					b.Fatal(err)
				}
				if result.Symbols.Resolve(positive, typedb.SymbolValue).State != typedb.Resolved || result.Symbols.Resolve("UndefinedConstXYZ", typedb.SymbolValue).State != missing {
					b.Fatal("reference load benchmark did not establish its positive/absence control")
				}
			}
		})
	}
}
