package lspserver

import (
	"slices"
	"strings"

	"github.com/harumiWeb/xlflow/internal/vba/intel"
	protocol "github.com/tliron/glsp/protocol_3_16"
)

const byValQuickFixDiagnosticCode = "VBA275"

func requiresProjectEvidence(code string) bool {
	return code == byValQuickFixDiagnosticCode || code == "VB093"
}

type quickFixDiagnosticEvidence struct {
	document             intel.Document
	generation           uint64
	dependencyGeneration uint64
	projectRevision      uint64
	projectAwareFull     bool
	diagnostics          []intel.Diagnostic
}

func newQuickFixDiagnosticEvidence(
	doc intel.Document,
	generation uint64,
	dependencyGeneration uint64,
	projectAwareFull bool,
	diagnostics []intel.Diagnostic,
) *quickFixDiagnosticEvidence {
	if !projectAwareFull {
		return nil
	}
	var accepted []intel.Diagnostic
	for _, diagnostic := range diagnostics {
		if !requiresProjectEvidence(diagnostic.Code) {
			continue
		}
		// Neither action requires default member metadata.
		diagnostic.DefaultMember = nil
		accepted = append(accepted, diagnostic)
	}
	if len(accepted) == 0 {
		return nil
	}
	return &quickFixDiagnosticEvidence{
		document:             doc,
		generation:           generation,
		dependencyGeneration: dependencyGeneration,
		projectAwareFull:     projectAwareFull,
		diagnostics:          accepted,
	}
}

func hasProjectQuickFixDiagnostic(actions []intel.CodeAction) bool {
	for _, action := range actions {
		for _, diagnostic := range action.Diagnostics {
			if requiresProjectEvidence(diagnostic.Code) {
				return true
			}
		}
	}
	return false
}

// actions and projected contain matching entries after projection eligibility
// checks. Filter by their original diagnostic values after protocol conversion.
func retainCurrentProjectQuickFixActions(actions []intel.CodeAction, projected []protocol.CodeAction, current []intel.Diagnostic) []protocol.CodeAction {
	if len(actions) == 0 {
		return projected
	}
	currentEvidence := make(map[intel.Diagnostic]struct{}, len(current))
	for _, diagnostic := range current {
		currentEvidence[diagnostic] = struct{}{}
	}
	retained := projected[:0]
	for i, action := range actions {
		isCurrent := true
		for _, diagnostic := range action.Diagnostics {
			if !requiresProjectEvidence(diagnostic.Code) {
				continue
			}
			if _, ok := currentEvidence[diagnostic]; !ok {
				isCurrent = false
				break
			}
		}
		if isCurrent {
			retained = append(retained, projected[i])
		}
	}
	return retained
}

// currentQuickFixDiagnostics returns VBA275 and VB093 evidence from the accepted
// Full publication for the requested current open document. It never starts
// analysis. Form actions also require the latest sibling edits to have reached
// the diagnostic scheduler, including edits that introduce a new shadow.
func (s *Server) currentQuickFixDiagnostics(doc intel.Document) []intel.Diagnostic {
	s.diagMu.Lock()
	state := s.diagStates[doc.URI]
	if state == nil {
		s.diagMu.Unlock()
		return nil
	}
	state.mu.Lock()
	s.diagMu.Unlock()
	defer state.mu.Unlock()

	evidence := state.quickFixEvidence
	if !state.open || state.dependentPending || !state.hasPublished ||
		state.publishedMode != intel.DiagnosticModeFull || evidence == nil ||
		!evidence.projectAwareFull ||
		evidence.generation != state.generation ||
		evidence.dependencyGeneration != state.dependencyGeneration ||
		!sameScheduledDocument(state.latest, doc) ||
		!sameScheduledDocument(evidence.document, doc) {
		return nil
	}
	if strings.EqualFold(doc.ModuleKind, "form") && !s.analysis.formDiagnosticsCurrent(evidence.projectRevision) {
		return nil
	}
	return slices.Clone(evidence.diagnostics)
}

func (x *workspaceAnalysisIndex) formDiagnosticsCurrent(published uint64) bool {
	if x == nil {
		return false
	}
	x.mu.RLock()
	defer x.mu.RUnlock()
	if !x.completeLocked() {
		return false
	}
	if published == x.revision {
		return true
	}
	// A newer unrelated edit can reuse this document's evidence only after
	// the scheduler has accounted for its impact. Never wait for that work.
	if !x.projectMu.TryLock() {
		return false
	}
	defer x.projectMu.Unlock()
	return x.projectDependencies.revision == x.revision && len(x.projectDiagnosticPaths) == 0
}
