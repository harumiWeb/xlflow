package main

import (
	"bytes"
	"encoding/json"
	"flag"
	"fmt"
	"os"
	"path/filepath"
	"reflect"
	"strings"

	"github.com/harumiWeb/xlflow/internal/staticanalysis/corpus"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

type ownedQueryPlan struct {
	SchemaVersion   int       `json:"schema_version"`
	Owner           string    `json:"owner"`
	Lifecycle       uint64    `json:"lifecycle"`
	Generation      uint64    `json:"generation"`
	Component       string    `json:"component"`
	Assertion       string    `json:"assertion"`
	Project         string    `json:"project"`
	CodeFile        string    `json:"code_file"`
	Code            savedFile `json:"code"`
	Designer        savedFile `json:"designer"`
	Provenance      savedFile `json:"provenance"`
	Notice          savedFile `json:"notice"`
	CodeVersion     int32     `json:"code_version"`
	DesignerVersion int32     `json:"designer_version"`
	CodeURI         string    `json:"code_uri"`
	DesignerURI     string    `json:"designer_uri"`
}

type ownedQueryProvenance struct {
	SchemaVersion      int    `json:"schema_version"`
	SourceRole         string `json:"source_role"`
	OwnershipAssertion string `json:"ownership_assertion"`
	CodeSHA256         string `json:"code_sha256"`
	DesignerSHA256     string `json:"designer_sha256"`
	NoticeSHA256       string `json:"notice_sha256"`
}

type ownedQueryResult struct {
	RowID        string            `json:"row_id"`
	RowIndex     int               `json:"row_index"`
	Status       string            `json:"status"`
	Reason       string            `json:"reason"`
	ReceiverType string            `json:"receiver_type"`
	Member       string            `json:"member"`
	MemberInfo   *vbadb.MemberInfo `json:"member_info"`
	Attempted    bool              `json:"attempted"`
}

// queryOwnedRows adds observations only. It cannot alter a semantic row or emit
// diagnostics. A fresh current pair is prepared outside any caller tree lease.
func queryOwnedRows(rows []row, project string, pair *intel.OwnedFormPairInput, db *vbadb.DB) ([]ownedQueryResult, error) {
	results := make([]ownedQueryResult, len(rows))
	var q *intel.PositiveFormQueries
	var doc procedureir.DocumentIR
	if pair != nil {
		view, err := intel.PrepareOwnedFormPositiveView(*pair)
		if err != nil {
			return nil, err
		}
		q, err = (intel.Analyzer{DB: db, SourceOnly: true}).NewPositiveFormQueries(*pair, view)
		if err != nil {
			return nil, err
		}
		defer q.Close()
		doc, err = procedureir.BuildSource(procedureir.BuildOptions{Path: pair.Code.Path, ModuleKind: "form"}, []byte(pair.Code.Source))
		if err != nil {
			return nil, err
		}
		if doc.Parse.HasError || doc.Parse.HasMissing {
			return nil, fmt.Errorf("incomplete query source")
		}
	}
	for index, r := range rows {
		result := ownedQueryResult{RowID: r.ID, RowIndex: index, Status: "not_run", Reason: "owned-pair-not-provided"}
		if r.Fact != "member-expression" {
			result.Reason = "not-a-member-fact"
			results[index] = result
			continue
		}
		if pair == nil {
			results[index] = result
			continue
		}
		if r.Project != project || r.File != pair.Code.Path {
			result.Reason = "different-owned-source"
			results[index] = result
			continue
		}
		if r.SourceKind != "form" {
			result.Reason = "semantic-source-is-not-form"
			results[index] = result
			continue
		}
		found := false
		for _, p := range doc.Procedures {
			for _, e := range p.Expressions {
				if e.Kind != procedureir.ExpressionMember || e.Range != r.Range {
					continue
				}
				found = true
				if e.Recovered || e.MemberOperator != procedureir.MemberOperatorDot || len(e.Children) != 2 {
					result.Reason = "unsupported-member-structure"
					continue
				}
				receiver := p.Expressions[e.Children[0]-1]
				member := p.Expressions[e.Children[1]-1]
				// Only an initial explicit Me receiver. The A1 facade owns complete-literal
				// Controls validation; no alias/With/default expansion or key decoding here.
				if !ownedControlReceiver(p, receiver, userforms.Parse(pair.Designer.Source).Controls) || member.Kind != procedureir.ExpressionIdentifier {
					result.Reason = "not-explicit-Me-control"
					continue
				}
				typ, known := q.ResolveAt(receiver.Text, e.Range.StartLine-1)
				if !known {
					result.Reason = "receiver-unknown"
					continue
				}
				// A returned scalar/other object must not borrow initial form controls.
				rt, ok := db.ResolveType(typ)
				if !ok || !strings.EqualFold(rt.Library, "MSForms") {
					result.Reason = "not-a-scoped-form-control"
					continue
				}
				result.ReceiverType = rt.Name
				result.Member = member.Text
				result.Attempted = true
				info, ok := db.ResolveMember(rt.Name, member.Text)
				if !ok {
					result.Status = "unknown_member"
					result.Reason = "partial-catalog-no-positive"
				} else {
					result.Status = "catalog_member_positive"
					result.Reason = "owned-Me-catalog-query-only"
					result.MemberInfo = &info
				}
			}
		}
		if !found {
			return nil, fmt.Errorf("query fact has no exact AST range: %s", r.ID)
		}
		results[index] = result
	}
	return results, nil
}

func ownedControlReceiver(p procedureir.ProcedureIR, e procedureir.Expression, controls []userforms.Control) bool {
	if e.Kind == procedureir.ExpressionCall {
		if len(e.Children) == 0 {
			return false
		}
		callee := p.Expressions[e.Children[0]-1]
		if callee.Kind != procedureir.ExpressionMember || len(callee.Children) != 2 {
			return false
		}
		root := p.Expressions[callee.Children[0]-1]
		name := p.Expressions[callee.Children[1]-1]
		return strings.EqualFold(root.Text, "Me") && strings.EqualFold(name.Text, "Controls")
	}
	if e.Kind != procedureir.ExpressionMember || len(e.Children) != 2 {
		return false
	}
	root := p.Expressions[e.Children[0]-1]
	name := p.Expressions[e.Children[1]-1]
	if !strings.EqualFold(root.Text, "Me") {
		return false
	}
	for _, control := range controls {
		if strings.EqualFold(control.Name, name.Text) {
			return true
		}
	}
	return false
}

func runOwnedFormQuery(args []string) error {
	flags := flag.NewFlagSet("query-owned-form", flag.ContinueOnError)
	root := flags.String("root", ".", "exact source repository")
	input := flags.String("run", "", "existing contract3 bounded run")
	sites := flags.String("sites", "", "original selection bytes")
	saved := flags.String("saved-profile-manifest", "", "original explicit saved profile")
	planPath := flags.String("plan", "", "explicit owned pair plan; omit to retain not-run observations")
	fixtureProject := flags.String("fixture-project", "", "explicit registered developer-only fixture project; must match semantic run opt-in")
	out := flags.String("out", "", "new detached query directory")
	python := pythonFlag(flags)
	if err := flags.Parse(args); err != nil {
		return err
	}
	if flags.NArg() != 0 || *input == "" || *sites == "" || *saved == "" || *out == "" {
		return fmt.Errorf("require --run --sites --saved-profile-manifest --out")
	}
	if err := python.prepare(); err != nil {
		return err
	}
	// The established reader remains the authority for all contract3 seals.
	prepareArgs := []string{filepath.Join(*root, "scripts/dev/catalogmetrics/query_evidence.py"), "prepare", *input}
	if *fixtureProject != "" {
		prepareArgs = append(prepareArgs, "--fixture-project", *fixtureProject)
	}
	command := python.command(prepareArgs...)
	prepared, err := command.Output()
	if err != nil {
		return fmt.Errorf("query input reader rejected run: %w", err)
	}
	var basis struct {
		Seal       map[string]any       `json:"seal"`
		Rows       []row                `json:"rows"`
		SealHash   string               `json:"seal_sha256"`
		Descriptor savedProfileEvidence `json:"descriptor"`
	}
	if err := json.Unmarshal(prepared, &basis); err != nil {
		return err
	}
	ledger, err := readSavedInput(*sites, 1<<20)
	if err != nil {
		return err
	}
	if basis.Seal["selection_sha256"] != digest(ledger) {
		return fmt.Errorf("selection mismatch")
	}
	// Reuse the reviewed saved loader, with only selected source blobs.
	hashes := basis.Descriptor.SelectedSourceSHA256
	inputs, err := ownedQuerySelectedInputs(*root, ledger, *fixtureProject)
	if err != nil {
		return err
	}
	mode, descriptor, err := loadSavedProfile(*root, *saved, ledger, inputs)
	if err != nil {
		return err
	}
	if !reflect.DeepEqual(descriptor, basis.Descriptor) {
		return fmt.Errorf("saved profile identity changed")
	}
	sealedFixture, _ := basis.Seal["fixture_project_opt_in"].(string)
	if sealedFixture != *fixtureProject {
		return fmt.Errorf("fixture project opt-in does not match semantic seal")
	}
	loaded, err := typedb.LoadEmbeddedForProject(mode.Inventory)
	if err != nil {
		return err
	}
	catalogHash, err := treeDigest(filepath.Join(*root, "internal/vbadb/builtin"))
	if err != nil {
		return err
	}
	if basis.Seal["metadata_tree_sha256"] != catalogHash {
		return fmt.Errorf("query catalog differs from semantic basis")
	}
	var pair *intel.OwnedFormPairInput
	project := ""
	planHash := ""
	if *planPath != "" {
		pair, project, planHash, err = loadOwnedQueryPlan(*root, *planPath, hashes, *fixtureProject)
		if err != nil {
			return err
		}
	}

	revision, err := git(*root, "rev-parse", "HEAD")
	if err != nil {
		return err
	}
	compiled, err := compiledRevision(*root, revision)
	if err != nil {
		return err
	}
	results, err := queryOwnedRows(basis.Rows, project, pair, loaded.DB)
	if err != nil {
		return err
	}
	// Revalidate after the queries under the documented stable-input precondition.
	againArgs := []string{filepath.Join(*root, "scripts/dev/catalogmetrics/query_evidence.py"), "prepare", *input}
	if *fixtureProject != "" {
		againArgs = append(againArgs, "--fixture-project", *fixtureProject)
	}
	again, err := python.command(againArgs...).Output()
	if err != nil || !bytes.Equal(prepared, again) {
		return fmt.Errorf("semantic input changed")
	}
	if err := os.Mkdir(*out, 0700); err != nil {
		return err
	}
	if err := writeJSON(filepath.Join(*out, "queries.json"), results); err != nil {
		return err
	}
	raw, err := os.ReadFile(filepath.Join(*out, "queries.json"))
	if err != nil {
		return err
	}
	querySeal := map[string]any{"schema_version": 1, "purpose": "explicit-owned-Me-catalog-query-only", "producer_seal_sha256": basis.SealHash, "semantic_raw_sha256": basis.Seal["raw_sha256"], "semantic_runtime_sha": basis.Seal["source_sha"], "query_runtime_sha": compiled, "query_plan_sha256": planHash, "query_raw_sha256": digest(raw), "semantic_rows": len(basis.Rows), "semantic_rows_modified": false, "FPFN": "unavailable", "oracle": 0}
	if *fixtureProject != "" {
		querySeal["fixture_project_opt_in"] = *fixtureProject
		querySeal["fixture_project_origin"] = corpus.OriginOwnedFixture
	}
	return writeJSON(filepath.Join(*out, "query-seal.json"), querySeal)
}

func ownedQuerySelectedInputs(root string, selection []byte, fixtureProject string) ([]selectedDocument, error) {
	sites, err := loadGold(root, selection)
	if err != nil {
		return nil, err
	}
	manifest, corpusRoot, err := corpus.LoadManifest(filepath.Join(root, "testdata/static-analysis-corpus/manifest.json"))
	if err != nil {
		return nil, err
	}
	return preselectWithFixture(corpusRoot, manifest, sites, fixtureProject)
}

func loadOwnedQueryPlan(root, planPath string, hashes map[string]string, fixtureProject string) (*intel.OwnedFormPairInput, string, string, error) {
	data, err := readSavedInput(planPath, 1<<20)
	if err != nil {
		return nil, "", "", err
	}
	planHash := digest(data)
	var p ownedQueryPlan
	if err := strictSavedJSON(data, &p); err != nil {
		return nil, "", "", err
	}
	if p.SchemaVersion != 1 {
		return nil, "", "", fmt.Errorf("unsupported query plan")
	}
	var fields map[string]json.RawMessage
	if err := json.Unmarshal(data, &fields); err != nil {
		return nil, "", "", err
	}
	for _, key := range []string{"code_version", "designer_version"} {
		value, present := fields[key]
		if !present || bytes.Equal(bytes.TrimSpace(value), []byte("null")) {
			return nil, "", "", fmt.Errorf("explicit document versions are required")
		}
	}
	parent := filepath.Dir(planPath)
	code, err := readPinnedSavedInput(parent, p.Code, 256<<10)
	if err != nil {
		return nil, "", "", err
	}
	designer, err := readPinnedSavedInput(parent, p.Designer, 256<<10)
	if err != nil {
		return nil, "", "", err
	}
	notice, err := readPinnedSavedInput(parent, p.Notice, 1<<20)
	if err != nil {
		return nil, "", "", err
	}
	if len(bytes.TrimSpace(notice)) == 0 {
		return nil, "", "", fmt.Errorf("owned query notice is empty")
	}
	provenanceBytes, err := readPinnedSavedInput(parent, p.Provenance, 1<<20)
	if err != nil {
		return nil, "", "", err
	}
	var provenance ownedQueryProvenance
	if strictSavedJSON(provenanceBytes, &provenance) != nil || provenance.SchemaVersion != 1 || provenance.SourceRole != "source-owned-explicit-form-pair" || provenance.OwnershipAssertion != "caller-provided; not authenticated" || provenance.CodeSHA256 != p.Code.SHA256 || provenance.DesignerSHA256 != p.Designer.SHA256 || provenance.NoticeSHA256 != p.Notice.SHA256 {
		return nil, "", "", fmt.Errorf("invalid owned query provenance")
	}
	if hashes[p.Project+"/"+p.CodeFile] != digest(code) {
		return nil, "", "", fmt.Errorf("pair is not selected semantic source")
	}
	if fixtureProject != "" {
		if fixtureProject != corpus.OwnedQueryP01ProjectID || p.Project != fixtureProject || p.CodeFile != "Main.bas" || p.Code.SHA256 != corpus.OwnedQueryP01CodeSHA256 || p.Designer.Path != "Designer.frm" || p.Designer.SHA256 != corpus.OwnedQueryP01DesignerSHA256 {
			return nil, "", "", fmt.Errorf("owned pair does not match registered fixture origin")
		}
		manifest, corpusRoot, err := corpus.LoadManifest(filepath.Join(root, "testdata/static-analysis-corpus/manifest.json"))
		if err != nil {
			return nil, "", "", err
		}
		registered := false
		for _, project := range manifest.Projects {
			if project.ID == fixtureProject && project.Source.Origin == corpus.OriginOwnedFixture && !project.Enabled {
				registered = true
				registeredCode, readErr := os.ReadFile(filepath.Join(corpusRoot, filepath.FromSlash(project.Path), "Main.bas"))
				if readErr != nil || digest(registeredCode) != p.Code.SHA256 {
					return nil, "", "", fmt.Errorf("owned pair code differs from registered fixture")
				}
				registeredDesigner, readErr := os.ReadFile(filepath.Join(corpusRoot, filepath.FromSlash(project.Path), "Designer.frm"))
				if readErr != nil || digest(registeredDesigner) != p.Designer.SHA256 {
					return nil, "", "", fmt.Errorf("owned pair designer differs from registered fixture")
				}
			}
		}
		if !registered {
			return nil, "", "", fmt.Errorf("owned fixture is not registered")
		}
	}
	project := p.Project
	pair := &intel.OwnedFormPairInput{Code: intel.Document{Path: p.CodeFile, Source: string(code), ModuleKind: "form", Version: p.CodeVersion}, Designer: intel.Document{Path: p.Designer.Path, Source: string(designer), ModuleKind: "form", Version: p.DesignerVersion}, Component: p.Component, Assertion: intel.FormPairAssertion(p.Assertion), Revision: intel.FormPairRevision{Owner: p.Owner, Lifecycle: p.Lifecycle, Generation: p.Generation}, CodeSHA256: p.Code.SHA256, DesignerSHA256: p.Designer.SHA256}
	pair.Code.URI = p.CodeURI
	pair.Designer.URI = p.DesignerURI
	return pair, project, planHash, nil
}
