package lspserver

import (
	"context"
	"fmt"
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
)

func TestDependentDiagnosticsKeepReceiverWhileOverlayQueued(t *testing.T) {
	s, timers, cleanup := newDiagnosticsTestServer(t)
	defer cleanup()
	receiver := &diagnosticNotificationRecorder{}
	ctx := diagnosticTestContext(receiver)
	doc, err := s.docs.open(pathToFileURI(filepath.Join(s.opts.RootDir, "Target.bas")), diagnosticSource(1), 1)
	if err != nil {
		t.Fatal(err)
	}
	s.scheduleDiagnostics(ctx, doc, intel.ProcedureChangeSet{})
	state := s.diagStates[doc.URI]
	generation := state.generation
	s.scheduleDiagnosticsOnly(nil, doc)
	if !state.dependentPending || state.generation != generation || state.notify != ctx {
		t.Fatal("dependent refresh displaced the source overlay or its notification context")
	}
	for _, timer := range timers.snapshot() {
		timer.Fire()
	}
	s.diagWorkers.Wait()
	if state.dependentPending || state.generation != generation+1 || len(receiver.snapshot()) == 0 {
		t.Fatal("queued dependent refresh did not complete through its receiver")
	}
}

func TestDependentDiagnosticsRejectsClosedOrReopenedSnapshot(t *testing.T) {
	for _, reopen := range []bool{false, true} {
		t.Run(fmt.Sprintf("reopen=%t", reopen), func(t *testing.T) {
			t.Setenv(typedb.EnvDir, t.TempDir())
			s, timers, cleanup := newDiagnosticsTestServer(t)
			defer cleanup()
			s.opts.Config.Analyze.DetectErrorSuppressionPropagation = false
			s.analyzer.ValueSymbols = &typedb.SymbolResolver{}
			s.diagnostics = func(_ context.Context, doc intel.Document) []intel.Diagnostic {
				return []intel.Diagnostic{{Code: "TEST", Severity: "warning", Message: fmt.Sprintf("snapshot %p", doc.Snapshot)}}
			}
			notifications := &diagnosticNotificationRecorder{}
			ctx := diagnosticTestContext(notifications)
			uri := pathToFileURI(filepath.Join(s.opts.RootDir, "Target.bas"))
			text := "Option Explicit\nPublic Sub Example()\nEnd Sub\n"
			doc, err := s.docs.open(uri, text, 1)
			if err != nil {
				t.Fatal(err)
			}
			s.openDiagnostics(ctx, doc)
			s.diagWorkers.Wait()
			// Current scoped siblings still refresh even with VBA237 disabled.
			before := len(timers.snapshot())
			s.scheduleProjectDependentDiagnostics(ctx, "file:///Sibling.bas", []string{doc.Path})
			created := timers.snapshot()
			if len(created) != before+1 {
				t.Fatalf("scoped dependency did not refresh with VBA237 off: timers=%d", len(created)-before)
			}
			created[before].Fire()
			s.diagWorkers.Wait()
			captured := s.docs.openDocuments()[0]
			unlock := s.lockDocumentLifecycle(uri)
			s.closeDiagnostics(ctx, uri)
			s.docs.close(uri)
			unlock()
			var current intel.Document
			if reopen {
				// Identical URI, version and text must still be a new open instance.
				current, err = s.docs.open(uri, text, 1)
				if err != nil {
					t.Fatal(err)
				}
				s.openDiagnostics(ctx, current)
				s.diagWorkers.Wait()
				if current.Snapshot == captured.Snapshot {
					t.Fatal("reopen did not create a distinct snapshot")
				}
			}
			notifications.clear()
			state := s.diagStates[uri]
			state.mu.Lock()
			generation := state.generation
			state.mu.Unlock()
			before = len(timers.snapshot())
			// This is the exact admission seam called after the sibling list
			// snapshot: close/reopen has already invalidated the captured target.
			s.scheduleDiagnosticsOnly(ctx, captured)
			created = timers.snapshot()
			for _, timer := range created[before:] {
				timer.Fire()
			}
			s.diagWorkers.Wait()
			state.mu.Lock()
			if state.open != reopen || state.generation != generation || reopen && state.latest.Snapshot != current.Snapshot {
				t.Errorf("stale refresh changed lifecycle: open=%t generation=%d/%d latest=%p new=%p", state.open, state.generation, generation, state.latest.Snapshot, current.Snapshot)
			}
			state.mu.Unlock()
			if len(created) != before || len(notifications.snapshot()) != 0 {
				t.Errorf("stale target scheduled/published after lifecycle change: timers=%d publications=%+v", len(created)-before, notifications.snapshot())
			}
		})
	}
}
