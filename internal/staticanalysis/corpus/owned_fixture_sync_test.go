package corpus

import (
	"context"
	"os"
	"path/filepath"
	"testing"
)

func TestSyncCopiesOnlyPinnedOwnedFixtureAndPreservesExistingTreeOnFailure(t *testing.T) {
	repositoryRoot, err := filepath.Abs(filepath.Join("..", "..", ".."))
	if err != nil {
		t.Fatal(err)
	}
	upstream, commit := createGitFixture(t)
	tempRepo := t.TempDir()
	corpusRoot := filepath.Join(tempRepo, "testdata", "static-analysis-corpus")
	if err := os.MkdirAll(corpusRoot, 0o755); err != nil {
		t.Fatal(err)
	}
	license, err := os.ReadFile(filepath.Join(repositoryRoot, "LICENSE"))
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(tempRepo, "LICENSE"), license, 0o644); err != nil {
		t.Fatal(err)
	}
	fixtureSource := filepath.Join(corpusRoot, filepath.FromSlash(ownedQueryP01SourcePath))
	if err := os.MkdirAll(fixtureSource, 0o755); err != nil {
		t.Fatal(err)
	}
	actualFixture := filepath.Join(repositoryRoot, "testdata", "static-analysis-corpus", filepath.FromSlash(ownedQueryP01SourcePath))
	for _, name := range []string{"Main.bas", "Designer.frm", "LICENSE", "SOURCE.md"} {
		body, err := os.ReadFile(filepath.Join(actualFixture, name))
		if err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(filepath.Join(fixtureSource, name), body, 0o644); err != nil {
			t.Fatal(err)
		}
	}
	manifest := Manifest{
		SchemaVersion: SchemaVersion,
		Upstream:      Upstream{Repository: "harumiWeb/tree-sitter-vba", Commit: commit},
		Projects: []Project{
			{ID: "one", Path: "projects/third_party/one", Profile: ProfileGenericVBA, Enabled: true,
				Source: Source{Origin: OriginTreeSitterVBA, Path: "examples/third_party/one"}, SourceCounts: SourceCounts{Bas: 1},
				Provenance: Provenance{Repository: "https://example.test/one", License: "MIT", LicenseFile: "LICENSE", SourceFile: "SOURCE.md"}},
			{ID: OwnedQueryP01ProjectID, Path: ownedQueryP01ProjectPath, Profile: ProfileGenericVBA, Enabled: false,
				Notes:  "developer-only P01 fixture; excluded from default corpus evaluation and real-project accuracy denominator",
				Source: Source{Origin: OriginOwnedFixture, Path: ownedQueryP01SourcePath}, SourceCounts: SourceCounts{Bas: 1, Frm: 1},
				Provenance:      Provenance{Repository: "https://github.com/harumiWeb/xlflow", License: "MIT", LicenseFile: "LICENSE", SourceFile: "SOURCE.md"},
				Classifications: []Classification{{Path: "Main.bas", Kind: ModuleKindForm}}},
		},
	}
	manifestPath := filepath.Join(corpusRoot, "manifest.json")
	writeManifest(t, manifestPath, manifest)
	if err := Sync(context.Background(), SyncOptions{ManifestPath: manifestPath, CorpusRoot: corpusRoot, UpstreamCheckout: upstream}); err != nil {
		t.Fatal(err)
	}
	target := filepath.Join(corpusRoot, filepath.FromSlash(ownedQueryP01ProjectPath))
	for _, name := range []string{"Main.bas", "Designer.frm", "LICENSE", "SOURCE.md"} {
		want, err := os.ReadFile(filepath.Join(fixtureSource, name))
		if err != nil {
			t.Fatal(err)
		}
		got, err := os.ReadFile(filepath.Join(target, name))
		if err != nil || string(got) != string(want) {
			t.Fatalf("synced owned fixture %s changed: %v", name, err)
		}
	}
	before, err := TreeDigest(filepath.Join(corpusRoot, "projects", "third_party"))
	if err != nil {
		t.Fatal(err)
	}
	codePath := filepath.Join(fixtureSource, "Main.bas")
	code, err := os.ReadFile(codePath)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(codePath, append(code, ' '), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := Sync(context.Background(), SyncOptions{ManifestPath: manifestPath, CorpusRoot: corpusRoot, UpstreamCheckout: upstream}); err == nil {
		t.Fatal("Sync accepted changed owned fixture bytes")
	}
	after, err := TreeDigest(filepath.Join(corpusRoot, "projects", "third_party"))
	if err != nil {
		t.Fatal(err)
	}
	if before != after {
		t.Fatalf("failed fixture sync changed managed tree: %s != %s", before, after)
	}
}
