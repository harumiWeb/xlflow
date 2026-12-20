package typedb

import (
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestRuntimeMissingObservationRemainsIncompleteAfterPublication(t *testing.T) {
	for _, legacy := range []bool{false, true} {
		name := "generation only"
		if legacy {
			name = "legacy positive preserved"
		}
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			output := "test.1234567890abcdef1234567890abcdef.generated.json"
			if err := os.WriteFile(filepath.Join(dir, output), []byte(`{"types":[{"name":"TestLib.GeneratedOnly","library":"TestLib"}]}`), 0o644); err != nil {
				t.Fatal(err)
			}
			if legacy {
				if err := os.WriteFile(filepath.Join(dir, "manual.generated.json"), []byte(`{"constants":[{"name":"ManualPositive","library":"Manual"}]}`), 0o644); err != nil {
					t.Fatal(err)
				}
			}
			observations := 0
			read := func(path string) (Manifest, error) {
				observations++
				if observations != 1 {
					return ReadManifest(path)
				}
				// Record the real missing state, then let publication finish before
				// file selection resumes. This needs no timing or shared globals.
				missing, err := ReadManifest(path)
				if !errors.Is(err, os.ErrNotExist) {
					t.Fatalf("missing control: %v", err)
				}
				if writeErr := WriteManifest(path, Manifest{Libraries: []ManifestLibrary{{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1, Output: output}}}); writeErr != nil {
					t.Fatal(writeErr)
				}
				return missing, err
			}
			result, err := loadForRuntimeWithManifestReader(dir, read)
			if err != nil {
				t.Fatal(err)
			}
			if result.Complete {
				t.Error("missing selection was promoted complete by later manifest publication")
			}
			if observations != 1 {
				t.Errorf("manifest observed %d times, want once", observations)
			}
			if !strings.Contains(strings.Join(result.Warnings, "\n"), "manifest is missing") {
				t.Error("missing-manifest warning was lost")
			}
			if _, found := result.DB.ResolveType("TestLib.GeneratedOnly"); found {
				t.Error("initial missing observation loaded an unpublished generation")
			}
			_, found := result.DB.ResolveConstant("ManualPositive")
			if found != legacy || result.Generated != legacy {
				t.Errorf("manual compatibility: found=%v generated=%v want %v", found, result.Generated, legacy)
			}
			// A separate subsequent load may consume the now-published generation.
			published, err := LoadForRuntime(dir)
			if err != nil {
				t.Fatal(err)
			}
			if _, found := published.DB.ResolveType("TestLib.GeneratedOnly"); !found || !published.Generated || !published.Complete {
				t.Fatalf("subsequent published control: found=%v generated=%v complete=%v", found, published.Generated, published.Complete)
			}
		})
	}
}
