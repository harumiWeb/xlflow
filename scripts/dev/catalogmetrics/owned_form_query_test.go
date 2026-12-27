package main

import (
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func ownedQueryFixture(t *testing.T, expr string) (intel.OwnedFormPairInput, []row, *vbadb.DB) {
	t.Helper()
	pair := intel.OwnedFormPairInput{Code: intel.Document{Path: "Main.bas", ModuleKind: "form", Version: 1, Source: "Option Explicit\nPrivate Sub X(txtName As Object)\n Debug.Print " + expr + "\nEnd Sub\n"}, Designer: intel.Document{Path: "Designer.frm", ModuleKind: "form", Version: 2, Source: "VERSION 5.00\nBegin VB.UserForm CustomerForm\n Begin MSForms.TextBox txtName\n End\nEnd\nAttribute VB_Name = \"CustomerForm\"\n"}, Component: "CustomerForm", Assertion: intel.ExplicitOwnedFormPair, Revision: intel.FormPairRevision{Owner: "fixture-owner", Lifecycle: 1, Generation: 1}}
	pair.CodeSHA256 = digest([]byte(pair.Code.Source))
	pair.DesignerSHA256 = digest([]byte(pair.Designer.Source))
	doc, err := procedureir.BuildSource(procedureir.BuildOptions{Path: pair.Code.Path, ModuleKind: "form"}, []byte(pair.Code.Source))
	if err != nil {
		t.Fatal(err)
	}
	rows := []row{}
	for _, p := range doc.Procedures {
		for _, e := range p.Expressions {
			if e.Kind == procedureir.ExpressionMember && e.Text == expr {
				rows = append(rows, row{ID: "fixture-member", Project: "fixture", File: pair.Code.Path, Fact: "member-expression", SourceKind: "form", Range: e.Range, State: typedb.Incomplete})
			}
		}
	}
	if len(rows) != 1 {
		t.Fatalf("fixture exact member missing: %s %+v", expr, rows)
	}
	loaded, err := typedb.LoadEmbeddedForProject(typedb.ReferenceInventory{References: typedb.PortableReferences(), Complete: false})
	if err != nil {
		t.Fatal(err)
	}
	return pair, rows, loaded.DB
}

func TestOwnedQueryControls(t *testing.T) {
	for _, tc := range []struct {
		name, expr string
		positive   bool
	}{
		{"P01 payload", "Me.txtName.Text", true},
		{"P02 complete literal", `Me.Controls( "txtName" ).Text`, true},
		{"P04 lexical parameter shadow", "me.TXTNAME.Text", true},
		{"P06 bare", "txtName.Text", false},
		{"P06 foreign owner", "Other.Me.txtName.Text", false},
		{"P06 default owner", "CustomerForm.txtName.Text", false},
		{"P07 computed", `Me.Controls("txtName" & "suffix").Text`, false},
		{"P07 wrapped", `Me.Controls(("txtName")).Text`, false},
		{"P07 missing", `Me.Controls("missing").Text`, false},
		{"P08 scalar nested owner", "Me.Caption.txtName.Text", false},
		{"P14 unknown member", "Me.txtName.UnknownMember", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			pair, rows, db := ownedQueryFixture(t, tc.expr)
			before, _ := json.Marshal(rows)
			got, err := queryOwnedRows(rows, "fixture", &pair, db)
			if err != nil {
				t.Fatal(err)
			}
			if (got[0].Status == "catalog_member_positive") != tc.positive {
				t.Fatalf("%+v", got)
			}
			if tc.positive && (got[0].MemberInfo == nil || got[0].MemberInfo.ReturnType != "String" || got[0].ReceiverType != "MSForms.TextBox") {
				t.Fatalf("actual payload %+v", got)
			}
			after, _ := json.Marshal(rows)
			if string(before) != string(after) {
				t.Fatal("semantic row modified")
			}
		})
	}
}

func TestOwnedQueryQualification(t *testing.T) {
	for _, tc := range []struct {
		name   string
		change func(*intel.OwnedFormPairInput)
	}{
		{"P09 conditional", func(p *intel.OwnedFormPairInput) { p.Code.Source = "#If Mac Then\n" + p.Code.Source + "#End If\n" }},
		{"P05 duplicate control", func(p *intel.OwnedFormPairInput) {
			p.Designer.Source = strings.Replace(p.Designer.Source, " End\nEnd", " End\n Begin MSForms.TextBox TXTNAME\n End\nEnd", 1)
		}},
		{"P10 event-only", func(p *intel.OwnedFormPairInput) { p.Assertion = "event-only-association" }},
		{"P11 owner", func(p *intel.OwnedFormPairInput) { p.Revision.Owner = "" }},
		{"P11 lifecycle", func(p *intel.OwnedFormPairInput) { p.Revision.Lifecycle = 0 }},
		{"P11 generation", func(p *intel.OwnedFormPairInput) { p.Revision.Generation = 0 }},
		{"P11 colliding identity", func(p *intel.OwnedFormPairInput) { p.Designer.Path = p.Code.Path }},
		{"P11 digest", func(p *intel.OwnedFormPairInput) { p.CodeSHA256 = strings.Repeat("0", 64) }},
	} {
		t.Run(tc.name, func(t *testing.T) {
			pair, rows, db := ownedQueryFixture(t, "Me.txtName.Text")
			tc.change(&pair)
			if tc.name != "P11 digest" {
				pair.CodeSHA256 = digest([]byte(pair.Code.Source))
				pair.DesignerSHA256 = digest([]byte(pair.Designer.Source))
			}
			if _, err := queryOwnedRows(rows, "fixture", &pair, db); err == nil {
				t.Fatal("invalid pair accepted")
			}
		})
	}
}

func TestOwnedQueryFalseAndUnknown(t *testing.T) {
	for _, qualification := range []string{"False", "True", "missing"} {
		t.Run("P03 "+qualification, func(t *testing.T) {
			p, rows, db := ownedQueryFixture(t, "Me.txtName.Text")
			if qualification != "missing" {
				p.Designer.Source += "Attribute VB_PredeclaredId = " + qualification + "\n"
			}
			p.DesignerSHA256 = digest([]byte(p.Designer.Source))
			got, err := queryOwnedRows(rows, "fixture", &p, db)
			if err != nil || got[0].Status != "catalog_member_positive" {
				t.Fatalf("%+v %v", got, err)
			}
		})
	}
	p, rows, _ := ownedQueryFixture(t, "Me.txtName.Text")
	for _, inventory := range []typedb.ReferenceInventory{{}, {References: []typedb.Reference{{Name: "MSForms", Major: 2, Minor: 0}}}, {References: []typedb.Reference{{Name: "MSForms", LibID: "{0D452EE1-E08F-101A-852E-02608C4D0BB4}", Major: 99}}}} {
		db, err := typedb.LoadEmbeddedForProject(inventory)
		if err != nil {
			t.Fatal(err)
		}
		got, err := queryOwnedRows(rows, "fixture", &p, db.DB)
		if err != nil || got[0].Attempted {
			t.Fatalf("P13 reference scope %+v %v", got, err)
		}
	}
	got, err := queryOwnedRows(rows, "fixture", &p, nil)
	if err != nil || got[0].Attempted {
		t.Fatalf("P14 nilDB %+v %v", got, err)
	}
}

func TestOwnedQueryASTAndIsolation(t *testing.T) {
	p, rows, db := ownedQueryFixture(t, "Me.txtName.Text")
	rows[0].Range.EndColumn--
	if _, err := queryOwnedRows(rows, "fixture", &p, db); err == nil {
		t.Fatal("P15 forged AST range")
	}
	_, rows, db = ownedQueryFixture(t, "Me.txtName.Text")
	got, err := queryOwnedRows(rows, "foreign", &p, db)
	if err != nil || got[0].Attempted {
		t.Fatalf("P05 owner isolation %+v %v", got, err)
	}
	got, err = queryOwnedRows(rows, "fixture", nil, db)
	if err != nil || len(got) != 1 || got[0].Attempted {
		t.Fatalf("P17 unprovided %+v %v", got, err)
	}
	before := append([]row(nil), rows...)
	if !reflect.DeepEqual(before, rows) {
		t.Fatal("P19 source modified")
	}
}

func TestOwnedQueryRequiresControlReceiver(t *testing.T) {
	pair, rows, db := ownedQueryFixture(t, "Me.Controls.Item")
	got, err := queryOwnedRows(rows, "fixture", &pair, db)
	if err != nil || got[0].Attempted {
		t.Fatalf("P08 root collection borrowed control authority: %+v %v", got, err)
	}
}

func TestOwnedQueryLifetimeAndPositions(t *testing.T) {
	p, _, db := ownedQueryFixture(t, "Me.txtName.Text")
	p.Code.Source = strings.ReplaceAll(strings.Replace(p.Code.Source, " Debug.Print", " ' é😀\n Debug.Print", 1), "\n", "\r\n")
	p.CodeSHA256 = digest([]byte(p.Code.Source))
	doc, err := procedureir.BuildSource(procedureir.BuildOptions{Path: p.Code.Path, ModuleKind: "form"}, []byte(p.Code.Source))
	if err != nil {
		t.Fatal(err)
	}
	var rows []row
	for _, proc := range doc.Procedures {
		for _, e := range proc.Expressions {
			if e.Text == "Me.txtName.Text" {
				rows = append(rows, row{ID: "unicode", Project: "fixture", File: p.Code.Path, Fact: "member-expression", SourceKind: "form", Range: e.Range})
			}
		}
	}
	got, err := queryOwnedRows(rows, "fixture", &p, db)
	if err != nil || len(got) != 1 || got[0].Status != "catalog_member_positive" {
		t.Fatalf("P16 exact unicode CRLF %+v %v", got, err)
	}
	view, err := intel.PrepareOwnedFormPositiveView(p)
	if err != nil {
		t.Fatal(err)
	}
	q, err := (intel.Analyzer{DB: db}).NewPositiveFormQueries(p, view)
	if err != nil {
		t.Fatal(err)
	}
	q.Close()
	q.Close()
	if _, known := q.ResolveAt("Me.txtName.Text", 3); known {
		t.Fatal("P12 closed query acquired authority")
	}
	p.Revision.Generation++
	q, err = (intel.Analyzer{DB: db}).NewPositiveFormQueries(p, view)
	if err != nil {
		t.Fatal(err)
	}
	defer q.Close()
	if _, known := q.ResolveAt("Me.txtName.Text", 3); known {
		t.Fatal("P11 stale view acquired authority")
	}
}

func TestOwnedQueryStrictPlan(t *testing.T) {
	for _, body := range []string{`{"schema_version":1,"schema_version":1}`, `{"Schema_version":1}`, `{"schema_version":1,"extra":true}`, `{"schema_version":1} {}`} {
		var p ownedQueryPlan
		if strictSavedJSON([]byte(body), &p) == nil {
			t.Fatalf("P18 invalid plan accepted: %s", body)
		}
	}
}

func TestOwnedQueryPreservesCorpusProjectIdentity(t *testing.T) {
	root, err := filepath.Abs("../../..")
	if err != nil {
		t.Fatal(err)
	}
	ledger, err := os.ReadFile("gold.jsonl")
	if err != nil {
		t.Fatal(err)
	}
	for _, line := range strings.Split(string(ledger), "\n") {
		var site goldSite
		if json.Unmarshal([]byte(line), &site) != nil || site.ID != "candidate-msforms-type" {
			continue
		}
		inputs, err := ownedQuerySelectedInputs(root, []byte(line+"\n"), "")
		if err != nil {
			t.Fatal(err)
		}
		if len(inputs) != 1 || inputs[0].project.Path != "projects/third_party/iguana-tex" || digest(inputs[0].body) != site.SourceSHA256 {
			t.Fatalf("P18 source cohort identity lost: %+v", inputs)
		}
		return
	}
	t.Fatal("existing pinned fixture missing")
}

func TestOwnedQueryFixtureSelectionIsExplicitAndPinned(t *testing.T) {
	root, err := filepath.Abs("../../..")
	if err != nil {
		t.Fatal(err)
	}
	site := goldSite{
		ID: "owned-query-p01", Project: "owned-query-p01", File: "Main.bas",
		SourceSHA256: "ba5547c380754cd6375e5ae6e29da03daa8fec3abd2bd89ee6286bcaa5a982d1",
		SourceRange:  span{StartLine: 3, StartColumn: 14, EndLine: 3, EndColumn: 29},
		Token:        "Me.txtName.Text", Kind: "member-expression", Library: "MSForms",
		ReferenceProfile: "saved-incomplete-fixture", ExpectedBinding: "positive-query-only",
		Evidence: []string{"registered repository-owned P01 source fixture"}, Stratum: "synthetic-fixture",
		Oracle: "not-executed; not VBE evidence", Diagnostics: map[string]expectation{},
	}
	for _, surface := range []string{"lint", "analyze", "lsp"} {
		site.Diagnostics[surface] = expectation{Verdict: "inconclusive", Code: "not-diagnostic-authority", Severity: "none"}
	}
	line, err := json.Marshal(site)
	if err != nil {
		t.Fatal(err)
	}
	if _, err := ownedQuerySelectedInputs(root, append(line, '\n'), ""); err == nil {
		t.Fatal("disabled fixture was selected without explicit opt-in")
	}
	inputs, err := ownedQuerySelectedInputs(root, append(line, '\n'), "owned-query-p01")
	if err != nil {
		t.Fatal(err)
	}
	if len(inputs) != 1 || inputs[0].project.Source.Origin != "xlflow-owned-fixture" || inputs[0].kind != "form" || digest(inputs[0].body) != site.SourceSHA256 {
		t.Fatalf("fixture selection identity = %+v", inputs)
	}
}

func TestOwnedQueryPinnedPlanTransport(t *testing.T) {
	original, rows, db := ownedQueryFixture(t, "Me.txtName.Text")
	dir := t.TempDir()
	files := map[string][]byte{"Code.bas": []byte(original.Code.Source), "Designer.frm": []byte(original.Designer.Source), "NOTICE.txt": []byte("Source-owned synthetic test data; MIT, harumiWeb.")}
	for name, body := range files {
		if err := os.WriteFile(filepath.Join(dir, name), body, 0600); err != nil {
			t.Fatal(err)
		}
	}
	prov := ownedQueryProvenance{SchemaVersion: 1, SourceRole: "source-owned-explicit-form-pair", OwnershipAssertion: "caller-provided; not authenticated", CodeSHA256: original.CodeSHA256, DesignerSHA256: original.DesignerSHA256, NoticeSHA256: digest(files["NOTICE.txt"])}
	if err := writeJSON(filepath.Join(dir, "provenance.json"), prov); err != nil {
		t.Fatal(err)
	}
	body, err := os.ReadFile(filepath.Join(dir, "provenance.json"))
	if err != nil {
		t.Fatal(err)
	}
	plan := ownedQueryPlan{SchemaVersion: 1, Owner: original.Revision.Owner, Lifecycle: 1, Generation: 1, Component: original.Component, Assertion: string(original.Assertion), Project: "fixture", CodeFile: "Main.bas", Code: savedFile{Path: "Code.bas", SHA256: original.CodeSHA256}, Designer: savedFile{Path: "Designer.frm", SHA256: original.DesignerSHA256}, Provenance: savedFile{Path: "provenance.json", SHA256: digest(body)}, Notice: savedFile{Path: "NOTICE.txt", SHA256: prov.NoticeSHA256}, CodeVersion: 1, DesignerVersion: 2}
	path := filepath.Join(dir, "plan.json")
	if err := writeJSON(path, plan); err != nil {
		t.Fatal(err)
	}
	hashes := map[string]string{"fixture/Main.bas": original.CodeSHA256}
	root, err := filepath.Abs("../../..")
	if err != nil {
		t.Fatal(err)
	}
	pair, project, hash, err := loadOwnedQueryPlan(root, path, hashes, "")
	if err != nil {
		t.Fatal(err)
	}
	result, err := queryOwnedRows(rows, project, pair, db)
	if err != nil || result[0].Status != "catalog_member_positive" || !savedDigest.MatchString(hash) {
		t.Fatalf("pinned transport %+v %v", result, err)
	}
	if _, _, _, err := loadOwnedQueryPlan(root, path, map[string]string{}, ""); err == nil {
		t.Fatal("foreign semantic cohort accepted")
	}
	planBytes, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	var fields map[string]json.RawMessage
	if err := json.Unmarshal(planBytes, &fields); err != nil {
		t.Fatal(err)
	}
	delete(fields, "code_version")
	if err := writeJSON(path, fields); err != nil {
		t.Fatal(err)
	}
	if _, _, _, err := loadOwnedQueryPlan(root, path, hashes, ""); err == nil {
		t.Fatal("missing version promoted to known zero")
	}
	if err := writeJSON(path, plan); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "Code.bas"), []byte("changed"), 0600); err != nil {
		t.Fatal(err)
	}
	if _, _, _, err := loadOwnedQueryPlan(root, path, hashes, ""); err == nil {
		t.Fatal("changed pinned bytes accepted")
	}
}

func TestOwnedQueryRegisteredFixturePlanRequiresBothPinnedPairBlobs(t *testing.T) {
	original, _, _ := ownedQueryFixture(t, "Me.txtName.Text")
	if original.CodeSHA256 != "ba5547c380754cd6375e5ae6e29da03daa8fec3abd2bd89ee6286bcaa5a982d1" || original.DesignerSHA256 != "bffb5bfce9d0b9dd070b232511ce87cb5ef8432c1c8cc530438c4ea5dc2b4e87" {
		t.Fatalf("P01 test bytes changed: %s %s", original.CodeSHA256, original.DesignerSHA256)
	}
	dir := t.TempDir()
	files := map[string][]byte{"Code.bas": []byte(original.Code.Source), "Designer.frm": []byte(original.Designer.Source), "NOTICE.txt": []byte("Repository-owned P01 fixture under the repository MIT license.")}
	for name, body := range files {
		if err := os.WriteFile(filepath.Join(dir, name), body, 0o600); err != nil {
			t.Fatal(err)
		}
	}
	prov := ownedQueryProvenance{SchemaVersion: 1, SourceRole: "source-owned-explicit-form-pair", OwnershipAssertion: "caller-provided; not authenticated", CodeSHA256: original.CodeSHA256, DesignerSHA256: original.DesignerSHA256, NoticeSHA256: digest(files["NOTICE.txt"])}
	if err := writeJSON(filepath.Join(dir, "provenance.json"), prov); err != nil {
		t.Fatal(err)
	}
	provenanceBytes, err := os.ReadFile(filepath.Join(dir, "provenance.json"))
	if err != nil {
		t.Fatal(err)
	}
	plan := ownedQueryPlan{SchemaVersion: 1, Owner: original.Revision.Owner, Lifecycle: 1, Generation: 1, Component: original.Component, Assertion: string(original.Assertion), Project: "owned-query-p01", CodeFile: "Main.bas", Code: savedFile{Path: "Code.bas", SHA256: original.CodeSHA256}, Designer: savedFile{Path: "Designer.frm", SHA256: original.DesignerSHA256}, Provenance: savedFile{Path: "provenance.json", SHA256: digest(provenanceBytes)}, Notice: savedFile{Path: "NOTICE.txt", SHA256: prov.NoticeSHA256}, CodeVersion: 1, DesignerVersion: 2}
	planPath := filepath.Join(dir, "plan.json")
	if err := writeJSON(planPath, plan); err != nil {
		t.Fatal(err)
	}
	root, err := filepath.Abs("../../..")
	if err != nil {
		t.Fatal(err)
	}
	hashes := map[string]string{"owned-query-p01/Main.bas": original.CodeSHA256}
	if _, project, _, err := loadOwnedQueryPlan(root, planPath, hashes, "owned-query-p01"); err != nil || project != "owned-query-p01" {
		t.Fatalf("registered P01 plan rejected: %q %v", project, err)
	}
	plan.Designer.SHA256 = strings.Repeat("0", 64)
	if err := writeJSON(planPath, plan); err != nil {
		t.Fatal(err)
	}
	if _, _, _, err := loadOwnedQueryPlan(root, planPath, hashes, "owned-query-p01"); err == nil {
		t.Fatal("unregistered designer hash accepted for P01")
	}
}
