package corpus

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestValidateInventoryWithSourceRootSeparatesOwnedFixtureRoots(t *testing.T) {
	repositoryRoot, err := filepath.Abs(filepath.Join("..", "..", ".."))
	if err != nil {
		t.Fatal(err)
	}
	actual := filepath.Join(repositoryRoot, "testdata", "static-analysis-corpus", filepath.FromSlash(ownedQueryP01SourcePath))
	manifestRoot := filepath.Join(t.TempDir(), "manifest")
	outputRoot := filepath.Join(t.TempDir(), "output")
	source := filepath.Join(manifestRoot, filepath.FromSlash(ownedQueryP01SourcePath))
	destination := filepath.Join(outputRoot, filepath.FromSlash(ownedQueryP01ProjectPath))
	copyFixture := func(root string) {
		if err := os.MkdirAll(root, 0o755); err != nil {
			t.Fatal(err)
		}
		for _, name := range []string{"Main.bas", "Designer.frm", "LICENSE", "SOURCE.md"} {
			body, err := os.ReadFile(filepath.Join(actual, name))
			if err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(filepath.Join(root, name), body, 0o644); err != nil {
				t.Fatal(err)
			}
		}
	}
	for _, root := range []string{source, destination} {
		copyFixture(root)
	}
	manifest := Manifest{Projects: []Project{{
		ID: OwnedQueryP01ProjectID, Path: ownedQueryP01ProjectPath, Profile: ProfileGenericVBA, Enabled: false,
		Notes:  "developer-only P01 fixture; excluded from default corpus evaluation and real-project accuracy denominator",
		Source: Source{Origin: OriginOwnedFixture, Path: ownedQueryP01SourcePath}, SourceCounts: SourceCounts{Bas: 1, Frm: 1},
		Provenance:      Provenance{Repository: "https://github.com/harumiWeb/xlflow", License: "MIT", LicenseFile: "LICENSE", SourceFile: "SOURCE.md"},
		Classifications: []Classification{{Path: "Main.bas", Kind: ModuleKindForm}},
	}}}
	if _, err := ValidateInventoryWithSourceRoot(outputRoot, manifestRoot, manifest); err != nil {
		t.Fatalf("ValidateInventoryWithSourceRoot rejected matching registered roots: %v", err)
	}
	if _, err := ValidateInventory(outputRoot, manifest); err == nil {
		t.Fatalf("same-root compatibility entry point unexpectedly found the separated source root: %v", err)
	}
	if _, err := ValidateInventoryWithSourceRoot(outputRoot, filepath.Join(manifestRoot, "missing"), manifest); err == nil {
		t.Fatal("inventory accepted a missing registered source root")
	}

	sourceMainPath := filepath.Join(source, "Main.bas")
	sourceBody, err := os.ReadFile(sourceMainPath)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(sourceMainPath, append(sourceBody, ' '), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, err := ValidateInventoryWithSourceRoot(outputRoot, manifestRoot, manifest); err == nil || !strings.Contains(err.Error(), "owned fixture Main.bas digest changed") {
		t.Fatalf("inventory accepted changed registered source bytes: %v", err)
	}
	if err := os.WriteFile(sourceMainPath, sourceBody, 0o644); err != nil {
		t.Fatal(err)
	}

	mainPath := filepath.Join(destination, "Main.bas")
	body, err := os.ReadFile(mainPath)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(mainPath, append(body, ' '), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, err := ValidateInventoryWithSourceRoot(outputRoot, manifestRoot, manifest); err == nil || !strings.Contains(err.Error(), "digest changed") {
		t.Fatalf("inventory accepted a changed registered destination: %v", err)
	}

	sameRoot := t.TempDir()
	copyFixture(filepath.Join(sameRoot, filepath.FromSlash(ownedQueryP01SourcePath)))
	copyFixture(filepath.Join(sameRoot, filepath.FromSlash(ownedQueryP01ProjectPath)))
	if _, err := ValidateInventory(sameRoot, manifest); err != nil {
		t.Fatalf("same-root compatibility entry point rejected matching registered roots: %v", err)
	}
}
