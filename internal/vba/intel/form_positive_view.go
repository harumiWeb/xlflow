package intel

import (
	"crypto/sha256"
	"encoding/hex"
	"fmt"
	"path"
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/semanticforms"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
)

// FormPairAssertion identifies how a caller selected an owned form pair.
type FormPairAssertion string

// ExplicitOwnedFormPair asserts that the caller already owns both revisions
// and explicitly selected their component relationship. A digest checks byte
// integrity, not this ownership assertion or VBE language semantics.
const ExplicitOwnedFormPair FormPairAssertion = "explicit-owned-pair"

// FormPairRevision identifies one caller-owned cohort. Lifecycle must change
// on close/reopen, even when source versions and bytes are unchanged. Generation
// must change when the caller replaces either member of the cohort.
type FormPairRevision struct {
	Owner      string
	Lifecycle  uint64
	Generation uint64
}

// OwnedFormPairInput explicitly supplies form code and its raw exported frm.
// Neither path needs to exist. No discovery, basename association, FormSpec or
// host lookup is performed. Both documents require ModuleKind "form"; Code is
// a .bas code-behind revision and Designer is a separate .frm revision.
// CodeSHA256 and DesignerSHA256 pin the exact authored Source bytes. An existing
// AnalysisSnapshot.SourceHash can supply a pin without acquiring a tree lease.
// A snapshot, when supplied, must still match its document and be owned.
//
// This assertion is a trusted caller input, like source-project module kinds;
// it is not a security credential. Event-only/inferred associations must not be
// relabelled ExplicitOwnedFormPair by an adapter that does not own this relation.
type OwnedFormPairInput struct {
	Code           Document
	Designer       Document
	Component      string
	Revision       FormPairRevision
	Assertion      FormPairAssertion
	CodeSHA256     string
	DesignerSHA256 string
}

type formPositiveStamp struct {
	revision                     FormPairRevision
	component                    string
	codePath, designerPath       string
	codeURI, designerURI         string
	codeVersion, designerVersion int32
	codeHash, designerHash       string
}

// FormPositiveView is an immutable, positive-only control view. It exports no
// mutable map, parsed document, qualification flag or absence proof. It owns no
// parser resources after preparation and may be shared by independent queries.
type FormPositiveView struct {
	stamp    formPositiveStamp
	controls map[string]userforms.Control
}

// PrepareOwnedFormPositiveView validates and freezes an explicit pair. Syntax
// validation parses detached copies rather than borrowing a caller's tree lease.
// Prepare views before entering analysis callbacks. PredeclaredId, including an
// omitted or False value, supplies no default-instance eligibility through this
// API; only the existing Me instance contract is enriched.
func PrepareOwnedFormPositiveView(input OwnedFormPairInput) (*FormPositiveView, error) {
	stamp, err := ownedFormPairStamp(input)
	if err != nil {
		return nil, err
	}
	for _, doc := range []Document{input.Code, input.Designer} {
		if hasConditionalDirectives(doc.Source) {
			return nil, fmt.Errorf("positive form view: conditional sources are unsupported")
		}
		parsed, err := ast.ParseDocument(doc.Path, []byte(doc.Source))
		if err != nil {
			return nil, fmt.Errorf("positive form view: parse %s: %w", doc.Path, err)
		}
		complete := false
		err = parsed.Read(func(view ast.ParsedView) error {
			complete = !view.HasError && !view.HasMissing
			return nil
		})
		parsed.Close()
		if err != nil || !complete {
			return nil, fmt.Errorf("positive form view: incomplete syntax in %s", doc.Path)
		}
	}
	form := userforms.Parse(input.Designer.Source)
	if !form.Complete || !strings.EqualFold(form.Name, input.Component) || !positiveFormRootKnown(input.Designer.Source, form.Name) {
		return nil, fmt.Errorf("positive form view: incomplete or conflicting Designer identity")
	}
	if !positiveFormNameAttributes(input.Designer.Source, form.Name, true) || !positiveFormNameAttributes(input.Code.Source, form.Name, false) {
		return nil, fmt.Errorf("positive form view: conflicting module identity")
	}
	controls := make(map[string]userforms.Control, len(form.Controls))
	for _, control := range form.Controls {
		key := strings.ToLower(control.Name)
		if key == "" || strings.EqualFold(control.Name, form.Name) {
			return nil, fmt.Errorf("positive form view: ambiguous control identity")
		}
		if _, duplicate := controls[key]; duplicate {
			return nil, fmt.Errorf("positive form view: duplicate control %s", control.Name)
		}
		controls[key] = control
	}
	return &FormPositiveView{stamp: stamp, controls: controls}, nil
}

func ownedFormPairStamp(input OwnedFormPairInput) (formPositiveStamp, error) {
	var stamp formPositiveStamp
	if input.Assertion != ExplicitOwnedFormPair || strings.TrimSpace(input.Revision.Owner) == "" || input.Revision.Lifecycle == 0 || input.Revision.Generation == 0 {
		return stamp, fmt.Errorf("positive form view: explicit ownership and revision are required")
	}
	if strings.TrimSpace(input.Component) == "" || input.Component != strings.TrimSpace(input.Component) {
		return stamp, fmt.Errorf("positive form view: component identity is required")
	}
	paths := [2]string{}
	for index, doc := range []Document{input.Code, input.Designer} {
		if !strings.EqualFold(doc.ModuleKind, "form") || doc.Version < 0 {
			return stamp, fmt.Errorf("positive form view: invalid form source revision")
		}
		identity := strings.ReplaceAll(doc.Path, `\`, "/")
		if identity == "" || strings.TrimSpace(identity) != identity || strings.ContainsRune(identity, 0) || path.Clean(identity) != identity {
			return stamp, fmt.Errorf("positive form view: noncanonical source path")
		}
		for _, part := range strings.Split(identity, "/") {
			if part == "." || part == ".." {
				return stamp, fmt.Errorf("positive form view: aliased source path")
			}
		}
		paths[index] = pathKey(doc.Path)
		if doc.Snapshot != nil && (doc.Snapshot.Retired() || !doc.Snapshot.Matches(doc)) {
			return stamp, fmt.Errorf("positive form view: source snapshot does not match its revision")
		}
	}
	if !strings.EqualFold(path.Ext(strings.ReplaceAll(input.Code.Path, `\`, "/")), ".bas") || !strings.EqualFold(path.Ext(strings.ReplaceAll(input.Designer.Path, `\`, "/")), ".frm") {
		return stamp, fmt.Errorf("positive form view: expected separate bas code and raw frm Designer")
	}
	if paths[0] == paths[1] || input.Code.URI != "" && strings.EqualFold(input.Code.URI, input.Designer.URI) {
		return stamp, fmt.Errorf("positive form view: source identities collide")
	}
	codeHash, designerHash := positiveFormSourceHash(input.Code.Source), positiveFormSourceHash(input.Designer.Source)
	if !strings.EqualFold(input.CodeSHA256, codeHash) || !strings.EqualFold(input.DesignerSHA256, designerHash) {
		return stamp, fmt.Errorf("positive form view: source digest does not match its pin")
	}
	stamp = formPositiveStamp{
		revision: input.Revision, component: strings.ToLower(input.Component),
		codePath: paths[0], designerPath: paths[1], codeURI: input.Code.URI, designerURI: input.Designer.URI,
		codeVersion: input.Code.Version, designerVersion: input.Designer.Version,
		codeHash: codeHash, designerHash: designerHash,
	}
	return stamp, nil
}

func positiveFormSourceHash(source string) string {
	digest := sha256.Sum256([]byte(source))
	return hex.EncodeToString(digest[:])
}

func positiveFormRootKnown(source, name string) bool {
	for _, line := range normalizedLines(source) {
		fields := strings.Fields(line)
		if len(fields) == 3 && strings.EqualFold(fields[0], "Begin") && strings.EqualFold(fields[2], name) {
			return strings.EqualFold(fields[1], "VB.UserForm") || strings.EqualFold(fields[1], "{C62A69F0-16DC-11CE-9E98-00AA00574A4F}")
		}
	}
	return false
}

func positiveFormNameAttributes(source, name string, required bool) bool {
	count := 0
	for _, line := range normalizedLines(source) {
		left, right, assigned := strings.Cut(line, "=")
		if assigned && strings.EqualFold(strings.TrimSpace(left), "Attribute VB_Name") {
			count++
			if !strings.EqualFold(strings.TrimSpace(right), `"`+name+`"`) {
				return false
			}
		}
	}
	return count <= 1 && (!required || count == 1)
}

type formPositiveBinding struct {
	view  *FormPositiveView
	bound bool
}

// A separate state lookup leaves the old control map and every diagnostic,
// symbol and shared semantic consumer unchanged.
func (a Analyzer) controlForPositiveFormState(doc Document, name string, state *typeInferenceState, providedMe bool) (userforms.Control, bool) {
	if state.formPositiveBinding == nil && state.explicitFormPositive && providedMe && a.positiveFormLookup != nil {
		control, ok := a.positiveFormLookup[strings.ToLower(name)]
		if !ok || a.DB == nil {
			return userforms.Control{}, false
		}
		typ, known := a.DB.ResolveType(control.Type)
		if !known {
			return userforms.Control{}, false
		}
		control.Type = typ.Name
		return control, true
	}
	if !providedMe || state.formPositiveBinding == nil {
		if state.explicitFormPositive || state.positiveWith {
			return a.resolvePositiveFormControl(doc, name)
		}
		return a.resolveFormControl(doc, name)
	}
	binding := state.formPositiveBinding
	if !binding.bound || binding.view == nil || a.DB == nil {
		return userforms.Control{}, false
	}
	control, ok := binding.view.controls[strings.ToLower(name)]
	if !ok {
		return userforms.Control{}, false
	}
	typ, ok := a.DB.ResolveType(control.Type)
	if !ok {
		return userforms.Control{}, false
	}
	control.Type = typ.Name
	return control, true
}

func (a Analyzer) withNormalFormPositives(doc Document) Analyzer {
	if a.SourceOnly || a.RootDir == "" {
		return a
	}
	if !strings.EqualFold(doc.ModuleKind, "form") {
		// A legacy lookup can also be reached by an ordinary outside-root bas.
		// Honor its reader without reclassifying that document as a form.
		return a.withLegacyPositiveForm(doc)
	}
	formsRoot := a.Config.Src.Forms
	if !filepath.IsAbs(formsRoot) {
		formsRoot = filepath.Join(a.RootDir, formsRoot)
	}
	formsRoot, err := filepath.Abs(formsRoot)
	if err != nil {
		a.positiveFormLookup = map[string]userforms.Control{}
		return a
	}
	documentPath, err := filepath.Abs(doc.Path)
	if err != nil {
		a.positiveFormLookup = map[string]userforms.Control{}
		return a
	}
	if !pathInsideRoot(documentPath, formsRoot) {
		return a.withLegacyPositiveForm(doc)
	}
	if !strings.EqualFold(filepath.Ext(doc.Path), ".frm") &&
		(!strings.EqualFold(filepath.Ext(doc.Path), ".bas") || pathKey(filepath.Dir(documentPath)) != pathKey(filepath.Join(formsRoot, "code"))) {
		return a.withLegacyPositiveForm(doc)
	}
	form := semanticforms.Controls(a.RootDir, a.Config, doc.Path, doc.Source, doc.ModuleKind, a.ReadFormSource)
	a.positiveFormLookup = make(map[string]userforms.Control, len(form.Controls))
	for _, control := range form.Controls {
		a.positiveFormLookup[strings.ToLower(control.Name)] = control
	}
	return a
}

// Keep the legacy candidate relationship and reader order, without granting
// configured-form ownership or feeding the overlay into diagnostic consumers.
func (a Analyzer) withLegacyPositiveForm(doc Document) Analyzer {
	if a.ReadFormSource == nil || !strings.EqualFold(filepath.Ext(doc.Path), ".bas") {
		return a
	}
	form := userforms.Form{}
	for _, candidate := range a.candidateFormPaths(doc) {
		body, err := a.ReadFormSource(candidate)
		if err != nil {
			continue
		}
		form = userforms.Parse(string(body))
		if !form.Complete {
			form = userforms.Form{}
		}
		break // A successful empty/invalid overlay must not borrow a later file.
	}
	a.positiveLegacyForm = &form
	return a
}

func (a Analyzer) positiveFormControls(doc Document) []userforms.Control {
	if a.positiveLegacyForm != nil {
		return a.positiveLegacyForm.Controls
	}
	return a.formControls(doc)
}

func (a Analyzer) resolvePositiveFormControl(doc Document, name string) (userforms.Control, bool) {
	if a.positiveLegacyForm == nil {
		return a.resolveFormControl(doc, name)
	}
	for _, control := range a.positiveLegacyForm.Controls {
		if strings.EqualFold(control.Name, name) {
			return control, true
		}
	}
	return userforms.Control{}, false
}

// Workspace symbol providers may still contain saved Designer fields. Retain
// actual source declarations, rather than reintroducing those synthetic fields
// after the positive callback has withdrawn them. This filters query results
// only; the shared symbol/diagnostic inventory is unchanged.
func (a Analyzer) positiveLegacySourceSymbols(doc Document, syms []Symbol) []Symbol {
	if a.positiveLegacyForm == nil {
		return syms
	}
	declared := map[string]bool{}
	if parsed, closeParsed, err := parsedDocumentForDocument(doc); err == nil {
		defer closeParsed()
		if source, err := a.inspectDocumentSourceSymbols(doc, parsed); err == nil {
			for _, sym := range source {
				if strings.EqualFold(sym.Kind, "field") {
					declared[strings.ToLower(sym.Name)] = true
				}
			}
		}
	}
	out := make([]Symbol, 0, len(syms))
	for _, sym := range syms {
		if strings.EqualFold(sym.Kind, "field") && a.sameDocumentSymbol(doc, sym) && !declared[strings.ToLower(sym.Name)] {
			continue
		}
		out = append(out, sym)
	}
	return out
}
