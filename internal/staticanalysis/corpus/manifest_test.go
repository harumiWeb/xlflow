package corpus

import (
	"context"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestRepositoryManifestAndMetadata(t *testing.T) {
	manifest, root, err := LoadManifest(filepath.Join("..", "..", "..", "testdata", "static-analysis-corpus", "manifest.json"))
	if err != nil {
		t.Fatal(err)
	}
	if manifest.Upstream.Commit != "2b944e30c7f76dd3e771d02584b80dd6a4733e4d" {
		t.Fatalf("unexpected pinned commit %q", manifest.Upstream.Commit)
	}
	if got := CanonicalProjectIDs(manifest); strings.Join(got, ",") != "access-examples,better-access-charts,iguana-tex,json,owned-query-p01,ronecone,selenium-vba,std-vba,vba-cryptography,vba-dictionary,vba-fast-dictionary,vba-fast-json,vba-json,vba-memory-tools,vba-web,wasabi,webxcel" {
		t.Fatalf("unexpected project order %v", got)
	}
	for _, project := range manifest.Projects {
		destination := filepath.Join(root, filepath.FromSlash(project.Path))
		if project.SourceCounts.Total() == 0 {
			t.Fatalf("project %s has no declared source files", project.ID)
		}
		for _, relative := range []string{project.Provenance.LicenseFile, project.Provenance.SourceFile} {
			if _, err := os.Stat(filepath.Join(destination, filepath.FromSlash(relative))); err != nil {
				t.Fatalf("project %s metadata %s: %v", project.ID, relative, err)
			}
		}
	}
	var enabled, disabled int
	var total SourceCounts
	for _, project := range manifest.Projects {
		total.Bas += project.SourceCounts.Bas
		total.Cls += project.SourceCounts.Cls
		total.Frm += project.SourceCounts.Frm
		if project.Enabled {
			enabled++
		} else {
			disabled++
			if strings.TrimSpace(project.Notes) == "" {
				t.Fatalf("disabled project %s has no reason", project.ID)
			}
		}
	}
	if enabled != 16 || disabled != 1 || total != (SourceCounts{Bas: 152, Cls: 218, Frm: 10}) {
		t.Fatalf("manifest inventory = enabled:%d disabled:%d counts:%+v", enabled, disabled, total)
	}
	fixture := manifest.Projects[4]
	if fixture.ID != OwnedQueryP01ProjectID || fixture.Enabled || fixture.Source.Origin != OriginOwnedFixture || fixture.SourceCounts != (SourceCounts{Bas: 1, Frm: 1}) {
		t.Fatalf("owned fixture registration = %+v", fixture)
	}
}

func TestOwnedFixtureRegistrationIsNarrowAndPinned(t *testing.T) {
	manifest, _, err := LoadManifest(filepath.Join("..", "..", "..", "testdata", "static-analysis-corpus", "manifest.json"))
	if err != nil {
		t.Fatal(err)
	}
	mutations := []struct {
		name string
		edit func(*Project)
	}{
		{"enabled", func(p *Project) { p.Enabled = true }},
		{"destination", func(p *Project) { p.Path = "projects/third_party/another" }},
		{"source path", func(p *Project) { p.Source.Path = "fixtures/another" }},
		{"counts", func(p *Project) { p.SourceCounts = SourceCounts{Bas: 1} }},
		{"classification", func(p *Project) { p.Classifications = nil }},
		{"provenance", func(p *Project) { p.Provenance.Repository = "https://example.test/owned" }},
	}
	for _, mutation := range mutations {
		t.Run(mutation.name, func(t *testing.T) {
			copy := manifest
			copy.Projects = append([]Project(nil), manifest.Projects...)
			mutation.edit(&copy.Projects[4])
			if err := ValidateManifest(copy); err == nil {
				t.Fatal("invalid owned fixture registration was accepted")
			}
		})
	}
}

func TestReservedOwnedFixtureIDCannotUseUpstreamOrigin(t *testing.T) {
	manifest, _, err := LoadManifest(filepath.Join("..", "..", "..", "testdata", "static-analysis-corpus", "manifest.json"))
	if err != nil {
		t.Fatal(err)
	}
	fixture := manifest.Projects[4]
	fixture.Source.Origin = OriginTreeSitterVBA
	fixture.Source.Path = "examples/third_party/owned-query-p01"
	manifest.Projects[4] = fixture
	if err := ValidateManifest(manifest); err == nil || !strings.Contains(err.Error(), "reserved for the registered owned-fixture origin") {
		t.Fatalf("ValidateManifest accepted reserved fixture identity under an upstream origin: %v", err)
	}
}

func TestOwnedFixtureInventoryIsSeparateAndContentPinned(t *testing.T) {
	manifest, root, err := LoadManifest(filepath.Join("..", "..", "..", "testdata", "static-analysis-corpus", "manifest.json"))
	if err != nil {
		t.Fatal(err)
	}
	report, err := ValidateInventory(root, manifest)
	if err != nil {
		t.Fatal(err)
	}
	if report.SourcesByOrigin[OriginTreeSitterVBA] != (SourceInventory{Bas: 151, Cls: 218, Frm: 9}) || report.SourcesByOrigin[OriginOwnedFixture] != (SourceInventory{Bas: 1, Frm: 1}) {
		t.Fatalf("origin-separated inventory = %#v", report.SourcesByOrigin)
	}
	fixtureRoot := filepath.Join(root, filepath.FromSlash(ownedQueryP01ProjectPath))
	body, err := os.ReadFile(filepath.Join(fixtureRoot, "Main.bas"))
	if err != nil {
		t.Fatal(err)
	}
	tempRepo := t.TempDir()
	tempCorpus := filepath.Join(tempRepo, "testdata", "static-analysis-corpus")
	source := filepath.Join(tempCorpus, filepath.FromSlash(ownedQueryP01SourcePath))
	destination := filepath.Join(tempCorpus, filepath.FromSlash(ownedQueryP01ProjectPath))
	for _, path := range []string{source, destination} {
		if err := os.MkdirAll(path, 0o755); err != nil {
			t.Fatal(err)
		}
	}
	repositoryLicense, err := os.ReadFile(filepath.Join(filepath.Dir(filepath.Dir(root)), "LICENSE"))
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(tempRepo, "LICENSE"), repositoryLicense, 0o644); err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"Main.bas", "Designer.frm", "LICENSE", "SOURCE.md"} {
		original, err := os.ReadFile(filepath.Join(fixtureRoot, name))
		if err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(filepath.Join(source, name), original, 0o644); err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(filepath.Join(destination, name), original, 0o644); err != nil {
			t.Fatal(err)
		}
	}
	fixtureManifest := Manifest{Projects: []Project{{
		ID: OwnedQueryP01ProjectID, Path: ownedQueryP01ProjectPath, Enabled: false,
		Notes:   "developer-only P01 fixture; excluded from default corpus evaluation and real-project accuracy denominator",
		Profile: ProfileGenericVBA, Source: Source{Origin: OriginOwnedFixture, Path: ownedQueryP01SourcePath},
		SourceCounts:    SourceCounts{Bas: 1, Frm: 1},
		Provenance:      Provenance{Repository: "https://github.com/harumiWeb/xlflow", License: "MIT", LicenseFile: "LICENSE", SourceFile: "SOURCE.md"},
		Classifications: []Classification{{Path: "Main.bas", Kind: ModuleKindForm}},
	}}}
	if _, err := ValidateInventory(tempCorpus, fixtureManifest); err != nil {
		t.Fatalf("isolated registered fixture failed validation: %v", err)
	}
	path := filepath.Join(destination, "Main.bas")
	if err := os.WriteFile(path, append(body, ' '), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, err := ValidateInventory(tempCorpus, fixtureManifest); err == nil || !strings.Contains(err.Error(), "digest changed") {
		t.Fatalf("inventory accepted changed owned source bytes: %v", err)
	}
}

func TestLoadManifestRejectsMalformedDocuments(t *testing.T) {
	valid := `{"schema_version":2,"upstream":{"repository":"harumiWeb/tree-sitter-vba","commit":"2b944e30c7f76dd3e771d02584b80dd6a4733e4d"},"projects":[{"id":"one","path":"projects/third_party/one","profile":"generic-vba","enabled":true,"source":{"origin":"tree-sitter-vba","path":"examples/third_party/one"},"source_counts":{"bas":1,"cls":0,"frm":0},"provenance":{"repository":"https://example.test/one","license":"MIT","license_file":"LICENSE","source_file":"SOURCE.md"}}]}`
	tests := []struct {
		name string
		body string
		want string
	}{
		{"unknown field", strings.Replace(valid, `"enabled":true`, `"enabled":true,"unexpected":true`, 1), "unknown field"},
		{"unsupported schema", strings.Replace(valid, `"schema_version":2`, `"schema_version":1`, 1), "unsupported corpus manifest"},
		{"short commit", strings.Replace(valid, "2b944e30c7f76dd3e771d02584b80dd6a4733e4d", "2b944e3", 1), "40-character SHA"},
		{"missing enabled", strings.Replace(valid, `,"enabled":true`, "", 1), "explicitly declare enabled"},
		{"null enabled", strings.Replace(valid, `"enabled":true`, `"enabled":null`, 1), "enabled must be a boolean"},
		{"path traversal", strings.Replace(valid, "projects/third_party/one", "projects/third_party/../one", 1), "non-canonical"},
		{"unsupported profile", strings.Replace(valid, `"generic-vba"`, `"other"`, 1), "unsupported profile"},
		{"empty notes", strings.Replace(valid, `"enabled":true`, `"enabled":true,"notes":"  "`, 1), "notes"},
		{"disabled without reason", strings.Replace(valid, `"enabled":true`, `"enabled":false`, 1), "requires a non-empty notes reason"},
		{"unsupported classification kind", strings.Replace(valid, `"source":{"origin"`, `"classifications":[{"path":"Main.cls","kind":"other"}],"source":{"origin"`, 1), "unsupported kind"},
		{"classification traversal", strings.Replace(valid, `"source":{"origin"`, `"classifications":[{"path":"../Main.bas","kind":"standard"}],"source":{"origin"`, 1), "classification"},
	}
	for _, test := range tests {
		t.Run(test.name, func(t *testing.T) {
			path := filepath.Join(t.TempDir(), "manifest.json")
			if err := os.WriteFile(path, []byte(test.body), 0o644); err != nil {
				t.Fatal(err)
			}
			_, _, err := LoadManifest(path)
			if err == nil || !strings.Contains(strings.ToLower(err.Error()), strings.ToLower(test.want)) {
				t.Fatalf("LoadManifest() error = %v, want substring %q", err, test.want)
			}
		})
	}
}

func TestValidateManifestRejectsInvalidClassificationOrderingAndDuplicates(t *testing.T) {
	manifest := fixtureManifest("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa")
	manifest.Projects[0].Classifications = []Classification{
		{Path: "z.cls", Kind: ModuleKindClass},
		{Path: "a.cls", Kind: ModuleKindClass},
	}
	if err := ValidateManifest(manifest); err == nil || !strings.Contains(err.Error(), "sorted by path") {
		t.Fatalf("unsorted classifications accepted: %v", err)
	}
	manifest.Projects[0].Classifications = []Classification{
		{Path: "Main.cls", Kind: ModuleKindClass},
		{Path: "main.cls", Kind: ModuleKindClass},
	}
	if err := ValidateManifest(manifest); err == nil || !strings.Contains(err.Error(), "duplicate classification") {
		t.Fatalf("case-insensitive duplicate classifications accepted: %v", err)
	}
}

func TestValidateManifestSourceCounts(t *testing.T) {
	manifest := fixtureManifest("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa")
	manifest.Projects[0].SourceCounts = SourceCounts{Bas: -1}
	if err := ValidateManifest(manifest); err == nil || !strings.Contains(err.Error(), "source_counts must be non-negative") {
		t.Fatalf("negative source count accepted: %v", err)
	}

	valid := `{"schema_version":2,"upstream":{"repository":"harumiWeb/tree-sitter-vba","commit":"aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa"},"projects":[{"id":"one","path":"projects/third_party/one","profile":"generic-vba","enabled":true,"source":{"origin":"tree-sitter-vba","path":"examples/third_party/one"},"provenance":{"repository":"https://example.test/one","license":"MIT","license_file":"LICENSE","source_file":"SOURCE.md"}}]}`
	path := filepath.Join(t.TempDir(), "manifest.json")
	if err := os.WriteFile(path, []byte(valid), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, _, err := LoadManifest(path); err == nil || !strings.Contains(err.Error(), "source_counts") {
		t.Fatalf("missing source_counts accepted: %v", err)
	}
	validWithCounts := strings.Replace(valid, `"source":{"origin"`, `"source_counts":{"bas":1,"cls":0,"frm":0},"source":{"origin"`, 1)
	unknownField := strings.Replace(validWithCounts, `"source_counts":{"bas":1,"cls":0,"frm":0}`, `"source_counts":{"bas":1,"cls":0,"frm":0,"wat":1}`, 1)
	if err := os.WriteFile(path, []byte(unknownField), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, _, err := LoadManifest(path); err == nil || !strings.Contains(strings.ToLower(err.Error()), "unknown field") {
		t.Fatalf("unknown source_counts field accepted: %v", err)
	}
	missingField := strings.Replace(valid, `"source":{"origin"`, `"source_counts":{"bas":1,"cls":0},"source":{"origin"`, 1)
	if err := os.WriteFile(path, []byte(missingField), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, _, err := LoadManifest(path); err == nil || !strings.Contains(err.Error(), "must declare frm") {
		t.Fatalf("incomplete source_counts accepted: %v", err)
	}
}

func TestSyncRejectsSourceCountMismatch(t *testing.T) {
	upstream, commit := createGitFixture(t)
	corpusRoot := t.TempDir()
	manifest := fixtureManifest(commit)
	manifest.Projects[0].SourceCounts = SourceCounts{Bas: 2}
	manifestPath := filepath.Join(corpusRoot, "manifest.json")
	writeManifest(t, manifestPath, manifest)
	if err := Sync(context.Background(), SyncOptions{ManifestPath: manifestPath, CorpusRoot: corpusRoot, UpstreamCheckout: upstream}); err == nil || !strings.Contains(err.Error(), "source_counts mismatch") {
		t.Fatalf("Sync accepted source-count mismatch: %v", err)
	}
	if _, err := os.Stat(filepath.Join(corpusRoot, "projects", "third_party", "one")); !os.IsNotExist(err) {
		t.Fatalf("source-count mismatch published a project tree, stat error = %v", err)
	}
}

func TestValidateManifestRejectsInvalidClassificationKindPairs(t *testing.T) {
	for _, test := range []struct {
		name, path, kind, want string
	}{
		{"standard source as document", "Main.bas", ModuleKindDocument, "must use kind \"standard\""},
		{"form source as class", "Dialog.frm", ModuleKindClass, "must use kind \"form\""},
		{"class source as form", "Sheet.cls", ModuleKindForm, "unsupported kind"},
	} {
		t.Run(test.name, func(t *testing.T) {
			manifest := fixtureManifest("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa")
			manifest.Projects[0].Classifications = []Classification{{Path: test.path, Kind: test.kind}}
			if err := ValidateManifest(manifest); err == nil || !strings.Contains(err.Error(), test.want) {
				t.Fatalf("invalid classification pair error = %v, want %q", err, test.want)
			}
		})
	}
}

func TestValidateManifestRejectsCaseInsensitiveCollisions(t *testing.T) {
	manifest := fixtureManifest("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa")
	manifest.Projects[1] = manifest.Projects[0]
	manifest.Projects[1].ID = "two"
	manifest.Projects[1].Path = "projects/third_party/ONE"
	manifest.Projects[1].Source.Path = "examples/third_party/ONE"
	manifest.Projects[1].Notes = "changed"
	if err := ValidateManifest(manifest); err == nil {
		t.Fatal("ValidateManifest accepted case-insensitive project collision")
	}
}

func TestSyncLocalCheckoutIsDeterministicAndRemovesStaleFiles(t *testing.T) {
	upstream, commit := createGitFixture(t)
	corpusRoot := t.TempDir()
	manifest := fixtureManifest(commit)
	manifestPath := filepath.Join(corpusRoot, "manifest.json")
	writeManifest(t, manifestPath, manifest)

	if err := Sync(context.Background(), SyncOptions{ManifestPath: manifestPath, CorpusRoot: corpusRoot, UpstreamCheckout: upstream}); err != nil {
		t.Fatal(err)
	}
	target := filepath.Join(corpusRoot, "projects", "third_party")
	if _, err := os.Stat(filepath.Join(target, "one", "LICENSE")); err != nil {
		t.Fatal(err)
	}
	mainContents, err := os.ReadFile(filepath.Join(target, "one", "Main.bas"))
	if err != nil {
		t.Fatal(err)
	}
	if string(mainContents) != "Attribute VB_Name = \"Main\"\r\n" {
		t.Fatalf("copied project content changed: %q", mainContents)
	}
	afterFirstSync, err := TreeDigest(target)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(target, "stale.bas"), []byte("stale"), 0o644); err != nil {
		t.Fatal(err)
	}
	withStale, err := TreeDigest(target)
	if err != nil {
		t.Fatal(err)
	}
	if withStale == afterFirstSync {
		t.Fatal("digest unexpectedly ignored stale file")
	}
	if err := Sync(context.Background(), SyncOptions{ManifestPath: manifestPath, CorpusRoot: corpusRoot, UpstreamCheckout: upstream}); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Stat(filepath.Join(target, "stale.bas")); !os.IsNotExist(err) {
		t.Fatalf("stale file still exists, stat error = %v", err)
	}
	afterSecondSync, err := TreeDigest(target)
	if err != nil {
		t.Fatal(err)
	}
	if afterFirstSync != afterSecondSync {
		t.Fatalf("resync changed the managed tree: %s != %s", afterFirstSync, afterSecondSync)
	}
	third, err := TreeDigest(target)
	if err != nil {
		t.Fatal(err)
	}
	if afterSecondSync != third {
		t.Fatalf("second sync was not stable: %s != %s", afterSecondSync, third)
	}
}

func TestSyncRejectsCommitMismatchWithoutChangingExistingTree(t *testing.T) {
	upstream, commit := createGitFixture(t)
	corpusRoot := t.TempDir()
	manifest := fixtureManifest(commit)
	manifestPath := filepath.Join(corpusRoot, "manifest.json")
	writeManifest(t, manifestPath, manifest)
	if err := Sync(context.Background(), SyncOptions{ManifestPath: manifestPath, CorpusRoot: corpusRoot, UpstreamCheckout: upstream}); err != nil {
		t.Fatal(err)
	}
	target := filepath.Join(corpusRoot, "projects", "third_party")
	before, err := TreeDigest(target)
	if err != nil {
		t.Fatal(err)
	}
	manifest.Upstream.Commit = strings.Repeat("0", 40)
	writeManifest(t, manifestPath, manifest)
	if err := Sync(context.Background(), SyncOptions{ManifestPath: manifestPath, CorpusRoot: corpusRoot, UpstreamCheckout: upstream}); err == nil {
		t.Fatal("Sync accepted a checkout at the wrong commit")
	}
	after, err := TreeDigest(target)
	if err != nil {
		t.Fatal(err)
	}
	if before != after {
		t.Fatalf("failed sync changed existing tree: %s != %s", before, after)
	}
}

func TestSyncRejectsDirtyManagedTree(t *testing.T) {
	upstream, commit := createGitFixture(t)
	corpusRoot := t.TempDir()
	for _, args := range [][]string{{"init", "--quiet"}, {"config", "user.email", "test@example.invalid"}, {"config", "user.name", "xlflow test"}, {"commit", "--quiet", "--allow-empty", "-m", "baseline"}} {
		if err := runGit(t.Context(), corpusRoot, args...); err != nil {
			t.Fatal(err)
		}
	}
	manifestPath := filepath.Join(corpusRoot, "manifest.json")
	writeManifest(t, manifestPath, fixtureManifest(commit))
	target := filepath.Join(corpusRoot, "projects", "third_party")
	if err := os.MkdirAll(target, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(target, "local-change.bas"), []byte("dirty"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := Sync(context.Background(), SyncOptions{ManifestPath: manifestPath, CorpusRoot: corpusRoot, UpstreamCheckout: upstream}); err == nil || !strings.Contains(err.Error(), "uncommitted changes") {
		t.Fatalf("Sync() error = %v, want dirty-tree rejection", err)
	}
}

func TestPublishManagedTreeRestoresPreviousTreeAfterRenameFailure(t *testing.T) {
	root := t.TempDir()
	staged := filepath.Join(root, "stage", "third_party")
	target := filepath.Join(root, "projects", "third_party")
	if err := os.MkdirAll(staged, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.MkdirAll(target, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(target, "old.bas"), []byte("old"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(staged, "new.bas"), []byte("new"), 0o644); err != nil {
		t.Fatal(err)
	}
	before, err := TreeDigest(target)
	if err != nil {
		t.Fatal(err)
	}
	failPublish := func(old, new string) error {
		if strings.HasSuffix(filepath.ToSlash(old), "/stage/third_party") {
			return os.ErrPermission
		}
		return os.Rename(old, new)
	}
	if err := publishManagedTreeWith(staged, target, root, failPublish); err == nil {
		t.Fatal("publishManagedTreeWith unexpectedly succeeded")
	}
	after, err := TreeDigest(target)
	if err != nil {
		t.Fatal(err)
	}
	if before != after {
		t.Fatalf("rollback changed previous tree: %s != %s", before, after)
	}
	if _, err := os.Stat(filepath.Join(target, "old.bas")); err != nil {
		t.Fatalf("old tree was not restored: %v", err)
	}
}

func fixtureManifest(commit string) Manifest {
	return Manifest{
		SchemaVersion: SchemaVersion,
		Upstream:      Upstream{Repository: "harumiWeb/tree-sitter-vba", Commit: commit},
		Projects: []Project{
			{ID: "one", Path: "projects/third_party/one", Profile: ProfileGenericVBA, Enabled: true, Source: Source{Origin: OriginTreeSitterVBA, Path: "examples/third_party/one"}, SourceCounts: SourceCounts{Bas: 1}, Provenance: Provenance{Repository: "https://example.test/one", License: "MIT", LicenseFile: "LICENSE", SourceFile: "SOURCE.md"}},
			{ID: "two", Path: "projects/third_party/two", Profile: ProfileExcel, Enabled: false, Notes: "fixture disabled in this test", Source: Source{Origin: OriginTreeSitterVBA, Path: "examples/third_party/two"}, SourceCounts: SourceCounts{Bas: 1}, Provenance: Provenance{Repository: "https://example.test/two", License: "MIT", LicenseFile: "LICENSE", SourceFile: "SOURCE.md"}},
		},
	}
}

func createGitFixture(t *testing.T) (string, string) {
	t.Helper()
	root := t.TempDir()
	for _, project := range []string{"one", "two"} {
		dir := filepath.Join(root, "examples", "third_party", project)
		if err := os.MkdirAll(dir, 0o755); err != nil {
			t.Fatal(err)
		}
		for name, body := range map[string]string{"Main.bas": "Attribute VB_Name = \"Main\"\r\n", "LICENSE": "MIT\n", "SOURCE.md": "source\n"} {
			if err := os.WriteFile(filepath.Join(dir, name), []byte(body), 0o644); err != nil {
				t.Fatal(err)
			}
		}
	}
	for _, args := range [][]string{{"init", "--quiet"}, {"config", "user.email", "test@example.invalid"}, {"config", "user.name", "xlflow test"}, {"add", "."}, {"commit", "--quiet", "-m", "fixture"}} {
		if err := runGit(t.Context(), root, args...); err != nil {
			t.Fatal(err)
		}
	}
	commit, err := runGitOutput(t.Context(), root, "rev-parse", "HEAD")
	if err != nil {
		t.Fatal(err)
	}
	return root, strings.TrimSpace(commit)
}

func writeManifest(t *testing.T, path string, manifest Manifest) {
	t.Helper()
	body, err := json.MarshalIndent(manifest, "", "  ")
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, append(body, '\n'), 0o644); err != nil {
		t.Fatal(err)
	}
}
