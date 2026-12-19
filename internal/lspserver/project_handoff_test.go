package lspserver

import (
	"context"
	"fmt"
	"log"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/harumiWeb/xlflow/internal/vba/symbols"
	protocol "github.com/tliron/glsp/protocol_3_16"
)

func TestProjectHandoffWatcherCannotStealScopedDependentRefresh(t *testing.T) {
	for _, observer := range []string{"none", "watcher", "open", "edit", "close", "retry-close", "retry-reopen"} {
		for _, remove := range []bool{false, true} {
			t.Run(fmt.Sprintf("%s/remove=%t", observer, remove), func(t *testing.T) {
				root, metadata := t.TempDir(), t.TempDir()
				cfg := config.Default()
				cfg.Semantic = refmetadata.WriteGuarded(t, metadata)
				cfg.Analyze.DetectErrorSuppressionPropagation = false
				mainSource := "Option Explicit\nPublic Sub Example()\nDim result As Variant\nresult = SiblingValue\nresult = KnownExternal\nresult = GuardOnly\nEnd Sub\n"
				helperSource := "Option Explicit\n"
				declaration := "Public Const SiblingValue As Long = 1\n"
				before, after := helperSource, helperSource+declaration
				if remove {
					before, after = after, before
				}
				mainPath := filepath.Join(root, cfg.Src.Modules, "Main.bas")
				helperPath := filepath.Join(root, cfg.Src.Modules, "Helper.bas")
				otherPath := filepath.Join(root, cfg.Src.Modules, "Other.bas")
				otherSource := "Option Explicit\nPublic Sub Other()\nEnd Sub\n"
				if err := os.MkdirAll(filepath.Dir(mainPath), 0700); err != nil {
					t.Fatal(err)
				}
				for path, text := range map[string]string{mainPath: mainSource, helperPath: before, otherPath: otherSource} {
					if err := os.WriteFile(path, []byte(text), 0600); err != nil {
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
				timers := &fakeDiagnosticTimers{}
				s.diagnosticsAfterFunc = timers.AfterFunc
				fired := 0
				flush := func() {
					t.Helper()
					for range 20 {
						batch := timers.snapshot()
						for fired < len(batch) {
							batch[fired].Fire()
							fired++
						}
						s.diagWorkers.Wait()
						if fired == len(timers.snapshot()) {
							return
						}
					}
					t.Fatal("diagnostic scheduler did not settle")
				}
				notifications := &diagnosticNotificationRecorder{}
				ctx := diagnosticTestContext(notifications)
				main, err := s.docs.open(pathToFileURI(mainPath), mainSource, 1)
				if err != nil {
					t.Fatal(err)
				}
				project, _ := s.analysis.projectChange()
				if !project.Complete {
					t.Fatal("test requires an already complete project")
				}
				s.scheduleDiagnosticsOnly(ctx, main)
				flush()
				if observer == "edit" || observer == "close" {
					other, err := s.docs.open(pathToFileURI(otherPath), otherSource, 1)
					if err != nil {
						t.Fatal(err)
					}
					s.scheduleDiagnosticsOnly(ctx, other)
					flush()
				}
				assertHandoffDiagnostics(t, notifications, main.URI, !remove)
				state := s.diagStates[main.URI]
				state.mu.Lock()
				pendingReady := state.projectReadyPending
				state.mu.Unlock()
				if pendingReady {
					t.Fatal("already complete dependent must not rely on ready retry")
				}
				notifications.clear()
				// Publish the same declarations/semantic pair as the worker, then
				// stop exactly before its project-change/scheduler handoff.
				doc := intel.Document{URI: pathToFileURI(helperPath), Path: helperPath, Source: after, Version: 2, ModuleKind: "standard"}
				analysis, err := s.parseIndexedFileContext(context.Background(), symbols.SourceFile{Path: helperPath, ModuleKind: "standard"}, []byte(after))
				if err != nil {
					t.Fatal(err)
				}
				if strings.HasPrefix(observer, "retry-") {
					trigger, err := s.docs.open(pathToFileURI(otherPath), otherSource, 1)
					if err != nil {
						t.Fatal(err)
					}
					foreign := &diagnosticNotificationRecorder{}
					triggerCtx := diagnosticTestContext(foreign)
					s.scheduleDiagnosticsOnly(triggerCtx, trigger)
					s.scheduleDiagnosticsOnly(ctx, main)
					// Cover both an already queued pass and a receiver that
					// additionally needs its own complete-project retry.
					state.projectReadyPending = remove
					beforeRetry := state.dependencyGeneration
					s.analysis.beginOverlay(doc, 2)
					// Stop at the incomplete snapshot, before the retry reads the
					// trigger's context. Only the retry collects this revision.
					writer := &projectReadyLogWriter{afterSnapshot: func() {
						s.closeDiagnostics(triggerCtx, trigger.URI)
						s.docs.close(trigger.URI)
						if observer == "retry-reopen" {
							reopened, err := s.docs.open(trigger.URI, otherSource, 1)
							if err != nil {
								t.Fatal(err)
							}
							s.scheduleDiagnosticsOnly(diagnosticTestContext(foreign), reopened)
						}
						if !s.analysis.publishOverlay(doc, 2, analysis) {
							t.Fatal("overlay publication rejected")
						}
					}}
					s.analysis.performance = newPerformanceRecorder(true, log.New(writer, "", 0))
					s.scheduleProjectReadyDiagnostics(s.diagStates[trigger.URI])
					s.diagWorkers.Wait()
					if state.dependencyGeneration == beforeRetry || state.projectReadyPending || state.notify != ctx {
						t.Fatalf("retry did not refresh the live receiver: generation=%d/%d pending=%t ownContext=%t",
							beforeRetry, state.dependencyGeneration, state.projectReadyPending, state.notify == ctx)
					}
					if _, paths := s.analysis.projectChange(); len(paths) != 0 {
						t.Fatalf("retry left paths unacknowledged: %v", paths)
					}
					flush()
					assertHandoffDiagnostics(t, notifications, main.URI, remove)
					for _, publication := range foreign.snapshot() {
						if string(publication.URI) == main.URI {
							t.Fatal("dependent diagnostics sent through reopened trigger")
						}
					}
					return
				}
				published, collect, done := make(chan struct{}), make(chan struct{}), make(chan struct{})
				go func() {
					defer close(done)
					s.analysis.beginOverlay(doc, 2)
					if !s.analysis.publishOverlay(doc, 2, analysis) {
						return
					}
					close(published)
					<-collect
					project, paths := s.analysis.projectChange()
					s.handoffProjectDiagnostics(ctx, doc.URI, project, paths)
				}()
				select {
				case <-published:
				case <-done:
					t.Fatal("overlay publication rejected")
				case <-t.Context().Done():
					t.Fatal(t.Context().Err())
				}
				// Even an empty real watcher notification can observe and discard
				// the published revision, without changing the project afterward.
				otherURI := protocol.DocumentUri(pathToFileURI(otherPath))
				switch observer {
				case "watcher":
					err = s.didChangeWatchedFiles(ctx, &protocol.DidChangeWatchedFilesParams{})
				case "open":
					err = s.didOpen(ctx, &protocol.DidOpenTextDocumentParams{TextDocument: protocol.TextDocumentItem{URI: otherURI, LanguageID: "vba", Version: 1, Text: otherSource}})
				case "edit":
					err = s.didChange(ctx, &protocol.DidChangeTextDocumentParams{TextDocument: protocol.VersionedTextDocumentIdentifier{TextDocumentIdentifier: protocol.TextDocumentIdentifier{URI: otherURI}, Version: 2}, ContentChanges: []any{protocol.TextDocumentContentChangeEventWhole{Text: otherSource + "' edit\n"}}})
				case "close":
					err = s.didClose(ctx, &protocol.DidCloseTextDocumentParams{TextDocument: protocol.TextDocumentIdentifier{URI: otherURI}})
				}
				if err != nil {
					t.Fatal(err)
				}
				close(collect)
				<-done
				flush()
				assertHandoffDiagnostics(t, notifications, main.URI, remove)
				_, outstanding := s.analysis.projectChange()
				if len(outstanding) != 0 {
					t.Fatalf("delivered batch was replayed: %v", outstanding)
				}
				current, err := s.docs.getOrRead(main.URI)
				if err != nil || current.Snapshot != main.Snapshot || current.Version != 1 {
					t.Fatalf("dependent source changed: %+v %v", current, err)
				}
				if observer == "none" && !remove {
					assertProjectHandoffRevisionAcknowledgment(t, s, doc)
				}
			})
		}
	}
}

func assertProjectHandoffRevisionAcknowledgment(t *testing.T, s *Server, doc intel.Document) {
	t.Helper()
	publish := func(version int32, name string, finish bool) indexedFileAnalysis {
		t.Helper()
		doc.Version = version
		doc.Source += "Public Const " + name + " As Long = 1\n"
		analysis, err := s.parseIndexedFileContext(t.Context(), symbols.SourceFile{Path: doc.Path, ModuleKind: "standard"}, []byte(doc.Source))
		if err != nil {
			t.Fatal(err)
		}
		s.analysis.beginOverlay(doc, uint64(version))
		if finish && !s.analysis.publishOverlay(doc, uint64(version), analysis) {
			t.Fatal("revision publication rejected")
		}
		return analysis
	}
	publish(3, "AckOne", true)
	older, delivered := s.analysis.projectChange()
	analysis := publish(4, "AckTwo", false)
	if incomplete, paths := s.analysis.projectChange(); incomplete.Complete || len(paths) != 0 {
		t.Fatal("pending overlay must not drain complete-revision paths")
	}
	canceled, cancel := context.WithCancel(t.Context())
	cancel()
	if _, paths := s.analysis.projectChangeClassContext(canceled, "background"); len(paths) != 0 {
		t.Fatal("canceled observation must not hand off a batch")
	}
	if !s.analysis.publishOverlay(doc, 4, analysis) {
		t.Fatal("newer revision publication rejected")
	}
	newer, latest := s.analysis.projectChange()
	s.analysis.acknowledgeProjectDiagnostics(older.Revision, delivered)
	_, remaining := s.analysis.projectChange()
	retained := false
	for _, path := range remaining {
		if !filepath.IsAbs(path) {
			path = filepath.Join(s.opts.RootDir, filepath.FromSlash(path))
		}
		retained = retained || symbolFileKey(path) == symbolFileKey(doc.Path)
	}
	if newer.Revision <= older.Revision || !retained {
		t.Fatalf("old acknowledgment consumed newer batch: older=%d newer=%d paths=%v", older.Revision, newer.Revision, remaining)
	}
	s.analysis.acknowledgeProjectDiagnostics(newer.Revision, latest)
	if _, paths := s.analysis.projectChange(); len(paths) != 0 {
		t.Fatalf("acknowledged batch replayed: %v", paths)
	}
}

func assertHandoffDiagnostics(t *testing.T, recorder *diagnosticNotificationRecorder, uri string, missing bool) {
	t.Helper()
	var latest *protocol.PublishDiagnosticsParams
	for _, p := range recorder.snapshot() {
		if string(p.URI) == uri {
			copy := p
			latest = &copy
		}
	}
	if latest == nil {
		t.Fatal("unchanged dependent received no diagnostic refresh")
	}
	count := 0
	for _, d := range latest.Diagnostics {
		if d.Code != nil && d.Code.Value == "VB029" {
			if !strings.Contains(d.Message, "Variable SiblingValue ") {
				t.Fatalf("known-positive/guard emitted VB029: %+v", d)
			}
			count++
		}
	}
	if count != map[bool]int{false: 0, true: 1}[missing] {
		t.Fatalf("missing=%t diagnostics=%+v", missing, latest.Diagnostics)
	}
}
