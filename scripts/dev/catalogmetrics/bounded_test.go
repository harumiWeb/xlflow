package main

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/staticanalysis/corpus"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

func TestBoundedPreselectionAndCanonicalReasons(t *testing.T) {
	root := t.TempDir()
	body := []byte("Option Explicit\nPublic Sub Helper()\nEnd Sub\nPublic Sub Example()\nDim control As MSForms.TextBox\nConst xlUp As Long = 7\nDebug.Print xlUp, vbCrLf, MissingName\nApplication.UnknownMethod\nHelper\nEnd Sub\n")
	if err := os.WriteFile(filepath.Join(root, "Main.bas"), body, 0o644); err != nil {
		t.Fatal(err)
	}
	// Unselected source must not enter the parser or even the input byte budget.
	if err := os.WriteFile(filepath.Join(root, "Poison.bas"), []byte(strings.Repeat("unparseable!", 30000)), 0o644); err != nil {
		t.Fatal(err)
	}
	doc, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Main.bas", ModuleKind: "standard"}, body)
	if err != nil {
		t.Fatal(err)
	}
	loaded, err := typedb.LoadForProject(t.TempDir(), profiles()[1].Inventory)
	if err != nil {
		t.Fatal(err)
	}
	wanted := map[string]bool{"xlUp": true, "MSForms.TextBox": true, "vbCrLf": true, "MissingName": true, "Application.UnknownMethod": true, "Helper": true}
	sites := []goldSite{}
	err = collect(doc, row{Project: "fixture", File: "Main.bas", Library: "unknown", ProjectBindingComplete: true}, semanticrefs.Resolver(procedureir.BuildProjectResolver([]procedureir.DocumentIR{doc}, nil, true), loaded.Symbols), loaded, func(r row) error {
		if wanted[r.Name] {
			sites = append(sites, goldSite{ID: r.Name, Project: "fixture", File: "Main.bas", SourceSHA256: digest(body), SourceRange: span{r.Range.StartLine, r.Range.StartColumn, r.Range.EndLine, r.Range.EndColumn}, Library: "unknown"})
			delete(wanted, r.Name)
		}
		return nil
	})
	if err != nil || len(wanted) != 0 {
		t.Fatalf("fixture anchors: %v %v", wanted, err)
	}
	manifest := corpus.Manifest{Projects: []corpus.Project{{ID: "fixture", Path: ".", Enabled: true}}}
	inputs, err := preselect(root, manifest, sites)
	if err != nil {
		t.Fatal(err)
	}
	builds := 0
	rows, err := boundedRows(inputs, sites, t.TempDir(), "cold", func(opts procedureir.BuildOptions, b []byte) (procedureir.DocumentIR, error) {
		builds++
		if opts.Path != "Main.bas" {
			t.Fatalf("unselected parse: %s", opts.Path)
		}
		return procedureir.BuildSource(opts, b)
	})
	if err != nil {
		t.Fatal(err)
	}
	if builds != 1 {
		t.Fatalf("builds=%d, want one selected document", builds)
	}
	seen := map[string]row{}
	for _, r := range rows {
		if r.ProjectBindingComplete || r.State == typedb.Absent {
			t.Fatalf("bounded context promoted: %+v", r)
		}
		if r.Fact != "member-expression" {
			seen[r.Profile+"|"+r.Name] = r
		}
	}
	for _, name := range []string{"xlUp", "Helper"} {
		if r := seen["portable-only|"+name]; r.State != typedb.Resolved || r.Library != "project" {
			t.Fatalf("known project match lost: %+v", r)
		}
	}
	if r := seen["portable-only|MSForms.TextBox"]; r.State != typedb.Resolved || r.Library != "MSForms" {
		t.Fatalf("explicit catalog positive lost: %+v", r)
	}
	if r := seen["portable-only|vbCrLf"]; r.State != typedb.Incomplete {
		t.Fatalf("unqualified external promoted despite omitted project context: %+v", r)
	}
	if r := seen["no-reference|vbCrLf"]; r.State != typedb.Incomplete || r.Reason != "missing-reference-inventory" {
		t.Fatalf("missing inventory lost: %+v", r)
	}
	if r := seen["portable-only|Application.UnknownMethod"]; r.Binding != procedureir.ResolutionExternal || r.State != typedb.Incomplete || r.Reason != "unverified-external-or-host-binding" {
		t.Fatalf("external placeholder promoted: %+v", r)
	}
	if r := seen["portable-only|MissingName"]; r.State != typedb.Incomplete || r.Library != "unknown" {
		t.Fatalf("unknown name promoted: %+v", r)
	}
	sites[0].SourceSHA256 = "changed"
	if _, err := preselect(root, manifest, sites); err == nil {
		t.Fatal("changed source accepted")
	}
	if _, err := preselect(root, manifest, make([]goldSite, 33)); err == nil {
		t.Fatal("site budget not enforced before parsing")
	}
}

func TestBoundedOwnedFixtureRequiresExplicitSeparateOptIn(t *testing.T) {
	root := t.TempDir()
	projectRoot := filepath.Join(root, "projects", "third_party", corpus.OwnedQueryP01ProjectID)
	if err := os.MkdirAll(projectRoot, 0o755); err != nil {
		t.Fatal(err)
	}
	body := []byte("Option Explicit\nPrivate Sub X(txtName As Object)\n Debug.Print Me.txtName.Text\nEnd Sub\n")
	if err := os.WriteFile(filepath.Join(projectRoot, "Main.bas"), body, 0o644); err != nil {
		t.Fatal(err)
	}
	manifest := corpus.Manifest{Projects: []corpus.Project{{
		ID: corpus.OwnedQueryP01ProjectID, Path: "projects/third_party/" + corpus.OwnedQueryP01ProjectID,
		Enabled: false, Source: corpus.Source{Origin: corpus.OriginOwnedFixture},
		Classifications: []corpus.Classification{{Path: "Main.bas", Kind: corpus.ModuleKindForm}},
	}}}
	site := goldSite{ID: "p01", Project: corpus.OwnedQueryP01ProjectID, File: "Main.bas", SourceSHA256: digest(body)}
	if _, err := preselect(root, manifest, []goldSite{site}); err == nil {
		t.Fatal("default bounded selection admitted a disabled fixture")
	}
	inputs, err := preselectWithFixture(root, manifest, []goldSite{site}, corpus.OwnedQueryP01ProjectID)
	if err != nil {
		t.Fatal(err)
	}
	if len(inputs) != 1 || inputs[0].kind != "form" || inputs[0].project.Source.Origin != corpus.OriginOwnedFixture {
		t.Fatalf("registered fixture selection = %+v", inputs)
	}
	if _, err := preselectWithFixture(root, manifest, []goldSite{site}, "other-fixture"); err == nil {
		t.Fatal("unknown fixture opt-in accepted")
	}
	otherRoot := filepath.Join(root, "projects", "third_party", "real-project")
	if err := os.MkdirAll(otherRoot, 0o755); err != nil {
		t.Fatal(err)
	}
	otherBody := []byte("Public Sub Main()\nEnd Sub\n")
	if err := os.WriteFile(filepath.Join(otherRoot, "Main.bas"), otherBody, 0o644); err != nil {
		t.Fatal(err)
	}
	manifest.Projects = append(manifest.Projects, corpus.Project{ID: "real-project", Path: "projects/third_party/real-project", Enabled: true})
	other := goldSite{ID: "ordinary", Project: "real-project", File: "Main.bas", SourceSHA256: digest(otherBody)}
	if _, err := preselectWithFixture(root, manifest, []goldSite{site, other}, corpus.OwnedQueryP01ProjectID); err == nil {
		t.Fatal("fixture and real-project selection was mixed")
	}
}

func TestBoundedFixtureRequiresSavedIncompleteProfile(t *testing.T) {
	if err := validateFixtureProfile("", ""); err != nil {
		t.Fatalf("legacy/default profile changed: %v", err)
	}
	if err := validateFixtureProfile(corpus.OwnedQueryP01ProjectID, ""); err == nil {
		t.Fatal("fixture without strict contract-3 profile accepted")
	}
	if err := validateFixtureProfile(corpus.OwnedQueryP01ProjectID, "profile.json"); err != nil {
		t.Fatalf("fixture with explicit saved profile rejected: %v", err)
	}
}

func TestBoundedMissingAnchorFailsInsteadOfDroppingDenominator(t *testing.T) {
	input := selectedDocument{project: corpus.Project{ID: "fixture"}, path: "Main.bas", kind: "standard", body: []byte("Public Sub Main()\nEnd Sub\n")}
	_, err := boundedRows([]selectedDocument{input}, []goldSite{{ID: "missing", Project: "fixture", File: "Main.bas", SourceRange: span{99, 1, 99, 2}}}, t.TempDir(), "cold", procedureir.BuildSource)
	if err == nil || !strings.Contains(err.Error(), "no exact canonical fact") {
		t.Fatalf("missing site silently dropped: %v", err)
	}
}

func TestBoundedCanonicalFileIdentity(t *testing.T) {
	root := t.TempDir()
	body := []byte("Public Sub Main()\nEnd Sub\n")
	if err := os.WriteFile(filepath.Join(root, "Main.bas"), body, 0o644); err != nil {
		t.Fatal(err)
	}
	manifest := corpus.Manifest{Projects: []corpus.Project{{ID: "fixture", Path: ".", Enabled: true}}}
	first := goldSite{ID: "first", Project: "fixture", File: "Main.bas", SourceSHA256: digest(body), SourceRange: span{1, 12, 1, 16}}
	alias := first
	alias.ID = "alias"
	alias.File = "./Main.bas"
	if _, err := preselect(root, manifest, []goldSite{first, alias}); err == nil || !strings.Contains(err.Error(), "canonical") {
		t.Fatalf("equivalent file alias was not rejected before parsing: %v", err)
	}
	duplicate := first
	duplicate.ID = "duplicate"
	if _, err := preselect(root, manifest, []goldSite{first, duplicate}); err == nil {
		t.Fatal("same canonical anchor accepted twice")
	}
	other := first
	other.ID = "other-range"
	other.SourceRange = span{2, 1, 2, 4}
	inputs, err := preselect(root, manifest, []goldSite{first, other})
	if err != nil || len(inputs) != 1 {
		t.Fatalf("distinct ranges did not retain a single canonical document: %d %v", len(inputs), err)
	}
}
