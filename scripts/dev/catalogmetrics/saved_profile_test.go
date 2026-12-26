package main

import (
	"bytes"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/pack/ovba"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/staticanalysis/corpus"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

type savedFixture struct {
	root, manifestPath string
	selection          []byte
	inputs             []selectedDocument
	manifest           savedProfileManifest
	provenance         savedProvenance
}

func savedFixtureForTest(t *testing.T) savedFixture {
	t.Helper()
	f := savedFixture{root: t.TempDir(), selection: []byte("selected-sites-exact-bytes")}
	body := []byte("Option Explicit\nPublic Sub Helper()\nEnd Sub\nPublic Sub Main()\nDim control As MSForms.TextBox\nConst xlUp As Long = 7\nDebug.Print xlUp, MissingName\nApplication.UnknownMethod\nHelper\nEnd Sub\n")
	path := filepath.Join(f.root, "testdata/static-analysis-corpus/Main.bas")
	if err := os.MkdirAll(filepath.Dir(path), 0700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, body, 0600); err != nil {
		t.Fatal(err)
	}
	for _, args := range [][]string{{"init", "--quiet"}, {"config", "user.name", "Metrics fixture"}, {"config", "user.email", "fixture@example.invalid"}, {"add", "."}, {"commit", "--quiet", "-m", "source-owned synthetic fixture"}} {
		if _, err := git(f.root, args...); err != nil {
			t.Fatal(err)
		}
	}
	revision, err := git(f.root, "rev-parse", "HEAD")
	if err != nil {
		t.Fatal(err)
	}
	f.inputs = []selectedDocument{{project: corpus.Project{ID: "fixture", Path: ".", Enabled: true}, path: "Main.bas", kind: "standard", body: body}}
	f.manifest.SchemaVersion = 1
	f.manifest.ProfileID = "example"
	f.manifest.CohortRevision = revision
	f.manifest.SelectionSHA256 = digest(f.selection)
	f.manifest.Cohort.ProjectID = "fixture"
	f.manifest.Cohort.Assertion = "explicit-owner-asserted-saved-pair"
	f.manifest.Cohort.SelectedDocuments = []savedFile{{"Main.bas", digest(body)}}
	f.manifest.Inventory.Path = "inventory.json"
	f.manifest.Inventory.Origin = "source-owned-synthetic"
	f.provenance.SchemaVersion = 1
	f.provenance.Producer.Name = "PRIVATE_PRODUCER_SENTINEL"
	f.provenance.Producer.Revision = revision
	f.provenance.Fixture.Revision = revision
	f.provenance.Fixture.SHA256 = digest(body)
	f.provenance.OwnershipAssertion = "caller-provided; not authenticated"
	f.provenance.SourceRole = "synthetic-stored-reference-snapshot"
	f.provenance.Modifications = "Source-owned synthetic fixture, not Office extraction."
	license := []byte("Source-owned test fixture notice; PRIVATE_LICENSE_SENTINEL")
	if err := os.WriteFile(filepath.Join(f.root, "NOTICE.txt"), license, 0600); err != nil {
		t.Fatal(err)
	}
	f.provenance.LicenseEvidence = []savedFile{{"NOTICE.txt", digest(license)}}
	f.manifestPath = filepath.Join(f.root, "manifest.json")
	f.writeInventory(t, savedReferences(t, profiles()[1].Inventory))
	f.writeProvenance(t)
	f.writeManifest(t)
	return f
}

func savedReferences(t *testing.T, inventory typedb.ReferenceInventory) vbaproject.SavedReferenceInventory {
	t.Helper()
	refs := []ovba.RegisteredReferenceSpec{}
	for _, r := range inventory.References {
		refs = append(refs, ovba.RegisteredReferenceSpec{Name: r.Name, LibID: fmt.Sprintf(`*\G%s#%X.%X#%X#Z:\PRIVATE_REFERENCE_SENTINEL.tlb#Synthetic`, r.LibID, r.Major, r.Minor, r.LCID)})
	}
	raw, err := ovba.BuildProjectReferences(refs, 1252)
	if err != nil {
		t.Fatal(err)
	}
	return (&vbaproject.Project{Props: vbaproject.ProjectProps{CodePage: 1252}, ReferencesRaw: raw}).ReferenceInventory()
}

func (f *savedFixture) writeInventory(t *testing.T, value vbaproject.SavedReferenceInventory) {
	t.Helper()
	path := filepath.Join(f.root, "inventory.json")
	if err := writeJSON(path, value); err != nil {
		t.Fatal(err)
	}
	b, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	f.manifest.Inventory.SHA256 = digest(b)
}
func (f *savedFixture) writeProvenance(t *testing.T) {
	t.Helper()
	path := filepath.Join(f.root, "provenance.json")
	if err := writeJSON(path, f.provenance); err != nil {
		t.Fatal(err)
	}
	b, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	f.manifest.Inventory.ProvenanceRecord = savedFile{"provenance.json", digest(b)}
}
func (f *savedFixture) writeManifest(t *testing.T) {
	t.Helper()
	if err := writeJSON(f.manifestPath, f.manifest); err != nil {
		t.Fatal(err)
	}
}

func TestSavedProfilePreflightAndSafeEvidence(t *testing.T) {
	f := savedFixtureForTest(t)
	mode, e, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs)
	if err != nil {
		t.Fatal(err)
	}
	if mode.Inventory.Complete || e.ReferenceListComplete || mode.Name != "saved-incomplete:example" || len(mode.Inventory.References) != len(profiles()[1].Inventory.References) {
		t.Fatalf("mode/evidence: %+v %+v", mode, e)
	}
	b, err := json.Marshal(e)
	if err != nil {
		t.Fatal(err)
	}
	for _, private := range []string{"PRIVATE_", f.root, "NOTICE.txt", "provenance.json", "inventory.json"} {
		if bytes.Contains(b, []byte(private)) {
			t.Fatalf("private input leaked into evidence: %s", private)
		}
	}
	if e.DecodedReferenceCount != e.SelectedReferenceCount || e.ExcludedReferenceCount != 0 || e.ManifestSHA256 == "" || len(e.LicenseSHA256) != 1 {
		t.Fatalf("selection evidence: %+v", e)
	}
}

func TestSavedProfileCohortRevisionRequiresCommit(t *testing.T) {
	f := savedFixtureForTest(t)
	commit := f.manifest.CohortRevision
	if _, err := git(f.root, "tag", "-a", "fixture-tag", "-m", "annotated fixture tag"); err != nil {
		t.Fatal(err)
	}
	for _, spec := range []string{"HEAD^{tree}", "HEAD:testdata/static-analysis-corpus/Main.bas", "refs/tags/fixture-tag"} {
		t.Run(spec, func(t *testing.T) {
			object, err := git(f.root, "rev-parse", spec)
			if err != nil {
				t.Fatal(err)
			}
			f.manifest.CohortRevision = object
			f.writeManifest(t)
			if _, _, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs); err == nil {
				t.Fatal("non-commit cohort object accepted")
			}
		})
	}
	f.manifest.CohortRevision = commit
	f.writeManifest(t)
	if _, evidence, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs); err != nil || evidence.CohortRevision != commit {
		t.Fatalf("exact valid commit identity changed: %+v %v", evidence, err)
	}
}

func TestSavedProfileCohortBlobSizeBeforeContent(t *testing.T) {
	for _, sameSize := range []bool{false, true} {
		t.Run(fmt.Sprint(sameSize), func(t *testing.T) {
			f := savedFixtureForTest(t)
			body := append([]byte{}, f.inputs[0].body...)
			if sameSize {
				body[0] = 'o'
			} else {
				body = append(body, []byte("extra bytes\n")...)
			}
			path := filepath.Join(f.root, "testdata/static-analysis-corpus/Main.bas")
			if err := os.WriteFile(path, body, 0600); err != nil {
				t.Fatal(err)
			}
			for _, args := range [][]string{{"add", path}, {"commit", "--quiet", "-m", "different historical fixture content"}} {
				if _, err := git(f.root, args...); err != nil {
					t.Fatal(err)
				}
			}
			revision, err := git(f.root, "rev-parse", "HEAD")
			if err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(path, f.inputs[0].body, 0600); err != nil {
				t.Fatal(err)
			}
			f.manifest.CohortRevision = revision
			f.writeManifest(t)
			trace := filepath.Join(t.TempDir(), "git-trace.log")
			t.Setenv("GIT_TRACE", filepath.ToSlash(trace))
			if _, _, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs); err == nil {
				t.Fatal("different historical content accepted")
			}
			log, err := os.ReadFile(trace)
			if err != nil {
				t.Fatal(err)
			}
			t.Logf("same-size=%v; observed Git commands:\n%s", sameSize, log)
			if !strings.Contains(string(log), "cat-file -s ") {
				t.Fatal("historical blob size was not checked before content")
			}
			readContent := strings.Contains(string(log), " show ")
			if readContent != sameSize {
				t.Fatalf("content read=%v, expected only for equal-size digest control %v", readContent, sameSize)
			}
		})
	}
}

func TestSavedProfileRejectsInvalidManifest(t *testing.T) {
	f := savedFixtureForTest(t)
	original, _ := json.Marshal(f.manifest)
	cases := []struct {
		name   string
		mutate func(*savedProfileManifest)
	}{
		{"version", func(m *savedProfileManifest) { m.SchemaVersion = 2 }},
		{"profile-id", func(m *savedProfileManifest) { m.ProfileID = "private/path" }},
		{"selection", func(m *savedProfileManifest) { m.SelectionSHA256 = strings.Repeat("0", 64) }},
		{"project", func(m *savedProfileManifest) { m.Cohort.ProjectID = "other" }},
		{"assertion", func(m *savedProfileManifest) { m.Cohort.Assertion = "inferred" }},
		{"duplicate-document", func(m *savedProfileManifest) {
			m.Cohort.SelectedDocuments = append(m.Cohort.SelectedDocuments, m.Cohort.SelectedDocuments[0])
		}},
		{"source-hash", func(m *savedProfileManifest) { m.Cohort.SelectedDocuments[0].SHA256 = strings.Repeat("0", 64) }},
		{"cohort-revision", func(m *savedProfileManifest) { m.CohortRevision = strings.Repeat("1", 40) }},
		{"private-origin", func(m *savedProfileManifest) { m.Inventory.Origin = "private-office" }},
		{"inventory-missing", func(m *savedProfileManifest) { m.Inventory.Path = "missing.json" }},
		{"inventory-alias", func(m *savedProfileManifest) { m.Inventory.Path = "./inventory.json" }},
		{"inventory-escape", func(m *savedProfileManifest) { m.Inventory.Path = "../inventory.json" }},
		{"inventory-digest", func(m *savedProfileManifest) { m.Inventory.SHA256 = strings.Repeat("0", 64) }},
		{"provenance-missing", func(m *savedProfileManifest) { m.Inventory.ProvenanceRecord.Path = "missing.json" }},
		{"provenance-digest", func(m *savedProfileManifest) { m.Inventory.ProvenanceRecord.SHA256 = strings.Repeat("0", 64) }},
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			if err := json.Unmarshal(original, &f.manifest); err != nil {
				t.Fatal(err)
			}
			tc.mutate(&f.manifest)
			f.writeManifest(t)
			if _, _, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs); err == nil {
				t.Fatal("invalid manifest accepted")
			}
		})
	}
	_ = json.Unmarshal(original, &f.manifest)
	f.writeManifest(t)
	if _, _, err := loadSavedProfile(f.root, "", f.selection, f.inputs); err == nil {
		t.Fatal("missing explicit manifest accepted")
	}
	other := append([]selectedDocument{}, f.inputs...)
	other[0].project.ID = "other"
	if _, _, err := loadSavedProfile(f.root, f.manifestPath, f.selection, other); err == nil {
		t.Fatal("foreign source cohort accepted")
	}
}

func TestSavedProfileStrictJSONAndProvenance(t *testing.T) {
	for _, body := range []string{`{"schema_version":1,"schema_version":1}`, `{"cohort":{"project_id":"a","project_id":"b"}}`, `{"Schema_version":1}`, `{"unknown":0}`, `{} {}`} {
		t.Run(body, func(t *testing.T) {
			var m savedProfileManifest
			if strictSavedJSON([]byte(body), &m) == nil {
				t.Fatal("noncanonical schema accepted")
			}
		})
	}
	var m savedProfileManifest
	if strictSavedJSON([]byte{0xff}, &m) == nil {
		t.Fatal("invalid UTF8 accepted")
	}
	f := savedFixtureForTest(t)
	original, _ := json.Marshal(f.provenance)
	for _, name := range []string{"missing-license", "license-digest", "license-alias", "duplicate-license", "producer-revision", "role", "assertion"} {
		t.Run(name, func(t *testing.T) {
			if err := json.Unmarshal(original, &f.provenance); err != nil {
				t.Fatal(err)
			}
			switch name {
			case "missing-license":
				f.provenance.LicenseEvidence = nil
			case "license-digest":
				f.provenance.LicenseEvidence[0].SHA256 = strings.Repeat("0", 64)
			case "license-alias":
				f.provenance.LicenseEvidence[0].Path = "./NOTICE.txt"
			case "duplicate-license":
				f.provenance.LicenseEvidence = append(f.provenance.LicenseEvidence, f.provenance.LicenseEvidence[0])
			case "producer-revision":
				f.provenance.Producer.Revision = "unknown"
			case "role":
				f.provenance.SourceRole = "live-inventory"
			case "assertion":
				f.provenance.OwnershipAssertion = "authenticated"
			}
			f.writeProvenance(t)
			f.writeManifest(t)
			if _, _, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs); err == nil {
				t.Fatal("unsupported provenance accepted")
			}
		})
	}
}

func TestSavedProfileIncompleteSelectionsAndProjection(t *testing.T) {
	f := savedFixtureForTest(t)
	for _, raw := range [][]byte{nil, {0xff}} {
		inv := (&vbaproject.Project{Props: vbaproject.ProjectProps{CodePage: 1252}, ReferencesRaw: raw}).ReferenceInventory()
		f.writeInventory(t, inv)
		f.writeManifest(t)
		mode, e, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs)
		if err != nil || mode.Inventory.Complete || len(mode.Inventory.References) != 0 || !e.HasSelectionWarnings {
			t.Fatalf("empty/unknown: %+v %+v %v", mode, e, err)
		}
	}
	refs := profiles()[1].Inventory
	refs.References = append([]typedb.Reference{}, refs.References...)
	refs.References[0].Major = 0
	inv := savedReferences(t, refs)
	f.writeInventory(t, inv)
	f.writeManifest(t)
	mode, e, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs)
	if err != nil || e.ExcludedReferenceCount != 1 || len(mode.Inventory.References) != len(refs.References)-1 {
		t.Fatalf("zero selection: %+v %v", e, err)
	}
	refs.References = append(refs.References, refs.References[1])
	f.writeInventory(t, savedReferences(t, refs))
	f.writeManifest(t)
	if _, _, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs); err == nil {
		t.Fatal("duplicate selected GUID accepted")
	}
	inv.Complete = true
	f.writeInventory(t, inv)
	f.writeManifest(t)
	if _, _, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs); err == nil {
		t.Fatal("edited projection promoted completeness")
	}
}

func TestSavedProfileCanonicalFactsAndDenominators(t *testing.T) {
	f := savedFixtureForTest(t)
	mode, _, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs)
	if err != nil {
		t.Fatal(err)
	}
	doc, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Main.bas", ModuleKind: "standard"}, f.inputs[0].body)
	if err != nil {
		t.Fatal(err)
	}
	loaded, err := typedb.LoadForProject(t.TempDir(), mode.Inventory)
	if err != nil {
		t.Fatal(err)
	}
	sites := []goldSite{}
	anchors := map[span]bool{}
	resolver := semanticrefs.Resolver(procedureir.BuildProjectResolver([]procedureir.DocumentIR{doc}, nil, false), loaded.Symbols)
	err = collect(doc, row{Project: "fixture", File: "Main.bas", Library: "unknown"}, resolver, loaded, func(r row) error {
		s := span{r.Range.StartLine, r.Range.StartColumn, r.Range.EndLine, r.Range.EndColumn}
		if !anchors[s] {
			sites = append(sites, goldSite{ID: fmt.Sprint(len(sites)), Project: "fixture", File: "Main.bas", SourceRange: s, Library: "unknown"})
			anchors[s] = true
		}
		return nil
	})
	if err != nil {
		t.Fatal(err)
	}
	var baseline []row
	for _, cache := range []string{"cold", "warm"} {
		rows, err := boundedRowsWithProfiles(f.inputs, sites, t.TempDir(), cache, procedureir.BuildSource, []profile{mode})
		if err != nil {
			t.Fatal(err)
		}
		seen := map[string]bool{}
		for _, r := range rows {
			if r.ReferenceListComplete || r.ProjectBindingComplete || r.State == typedb.Absent {
				t.Fatalf("promoted row: %+v", r)
			}
			if r.Name == "MSForms.TextBox" && r.State == typedb.Resolved && r.Library == "MSForms" {
				seen["type"] = true
			}
			if r.Name == "xlUp" && r.State == typedb.Resolved && r.Library == "project" {
				seen["shadow"] = true
			}
			if r.Name == "MissingName" && r.State == typedb.Incomplete {
				seen["unknown"] = true
			}
			if r.Name == "Application.UnknownMethod" && r.Fact == "call" && r.State == typedb.Incomplete && r.Library == "unknown" {
				seen["placeholder"] = true
			}
		}
		for _, key := range []string{"type", "shadow", "unknown", "placeholder"} {
			if !seen[key] {
				t.Fatalf("missing %s in rows", key)
			}
		}
		if len(rows) < len(sites) {
			t.Fatal("selected denominator lost")
		}
		if baseline != nil {
			a, _ := json.Marshal(baseline)
			b, _ := json.Marshal(rows)
			if !bytes.Equal(a, b) {
				t.Fatal("cold/warm functional rows differ")
			}
		}
		baseline = rows
	}
}

func TestSavedProfileInputReadLimits(t *testing.T) {
	dir := t.TempDir()
	path := filepath.Join(dir, "input.json")
	if err := os.WriteFile(path, []byte("12345"), 0600); err != nil {
		t.Fatal(err)
	}
	if _, err := readSavedInput(path, 4); err == nil {
		t.Fatal("oversized input accepted")
	}
	if _, err := readSavedInput(dir, 64); err == nil {
		t.Fatal("directory accepted")
	}
}

func TestSavedProfileSourceBudgetsBeforeParsing(t *testing.T) {
	for _, name := range []string{"nine-files", "large-source"} {
		t.Run(name, func(t *testing.T) {
			root := t.TempDir()
			sites := []goldSite{}
			count := 1
			if name == "nine-files" {
				count = 9
			}
			for i := 0; i < count; i++ {
				file := fmt.Sprintf("Main%d.bas", i)
				body := []byte("Public Sub Main()\nEnd Sub\n")
				if name == "large-source" {
					body = bytes.Repeat([]byte("x"), 256*1024+1)
				}
				if err := os.WriteFile(filepath.Join(root, file), body, 0600); err != nil {
					t.Fatal(err)
				}
				sites = append(sites, goldSite{ID: file, Project: "fixture", File: file, SourceSHA256: digest(body), SourceRange: span{1, 1, 1, 2}})
			}
			manifest := corpus.Manifest{Projects: []corpus.Project{{ID: "fixture", Path: ".", Enabled: true}}}
			if _, err := preselect(root, manifest, sites); err == nil || !strings.Contains(err.Error(), "budget") {
				t.Fatalf("source budget accepted: %v", err)
			}
		})
	}
	if err := runBounded([]string{"unexpected"}); err == nil || !strings.Contains(err.Error(), "arguments") {
		t.Fatalf("extra positional argument accepted: %v", err)
	}
}

func TestSavedProfileReferenceOrderAndVersionMismatch(t *testing.T) {
	f := savedFixtureForTest(t)
	refs := profiles()[1].Inventory
	refs.References = append([]typedb.Reference{}, refs.References...)
	f.writeInventory(t, savedReferences(t, refs))
	f.writeManifest(t)
	mode, first, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs)
	if err != nil {
		t.Fatal(err)
	}
	for i, j := 0, len(refs.References)-1; i < j; i, j = i+1, j-1 {
		refs.References[i], refs.References[j] = refs.References[j], refs.References[i]
	}
	f.writeInventory(t, savedReferences(t, refs))
	f.writeManifest(t)
	reordered, second, err := loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs)
	if err != nil || mode.Inventory.References[0].LibID != reordered.Inventory.References[len(refs.References)-1].LibID || first.SelectedInventorySHA256 == second.SelectedInventorySHA256 {
		t.Fatalf("reference order lost: %v", err)
	}
	for i := range refs.References {
		if refs.References[i].Name == "MSForms" {
			refs.References[i].Major++
		}
	}
	f.writeInventory(t, savedReferences(t, refs))
	f.writeManifest(t)
	mode, _, err = loadSavedProfile(f.root, f.manifestPath, f.selection, f.inputs)
	if err != nil {
		t.Fatal(err)
	}
	loaded, err := typedb.LoadForProject(t.TempDir(), mode.Inventory)
	if err != nil {
		t.Fatal(err)
	}
	if got := loaded.Symbols.Resolve("MSForms.TextBox", typedb.SymbolType); got.State != typedb.Incomplete {
		t.Fatalf("incompatible stored version qualified: %+v", got)
	}
}
