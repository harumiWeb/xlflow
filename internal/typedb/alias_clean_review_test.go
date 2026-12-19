package typedb

import (
	"context"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/coordination"
)

func reviewDirectoryAlias(t *testing.T, alias, target string) {
	t.Helper()
	if runtime.GOOS == "windows" {
		if output, err := exec.Command("cmd", "/c", "mklink", "/J", alias, target).CombinedOutput(); err != nil {
			t.Fatalf("private junction fixture: %v: %s", err, output)
		}
	} else if err := os.Symlink(target, alias); err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = os.Remove(alias) })
	info, err := os.Lstat(alias)
	if err != nil {
		t.Fatal(err)
	}
	t.Logf("private final alias mode: %s", info.Mode())
}

func TestReviewCleanRejectsFinalAliasWithoutDeletingTarget(t *testing.T) {
	parent := t.TempDir()
	target := filepath.Join(parent, "target")
	if err := os.Mkdir(target, 0o700); err != nil {
		t.Fatal(err)
	}
	writeSnapshot(t, target, snapshotInventory(`"major":1,"minor":0,"lcid":0`))
	before, err := cleanIdentity(target)
	if err != nil {
		t.Fatal(err)
	}
	alias := filepath.Join(parent, "alias")
	reviewDirectoryAlias(t, alias, target)
	canonical, _, key, err := coordination.TypeDBLocation(target)
	if err != nil {
		t.Fatal(err)
	}
	aliasCanonical, _, aliasKey, err := coordination.TypeDBLocation(alias)
	if err != nil || canonical != aliasCanonical || key != aliasKey {
		t.Fatalf("shared lease identity changed: %q/%q %q/%q %v", canonical, aliasCanonical, key, aliasKey, err)
	}
	if _, err := Clean(alias); err == nil || !strings.Contains(err.Error(), "final alias") {
		t.Errorf("expected explicit final-alias refusal: %v", err)
	}
	after, err := cleanIdentity(target)
	if err != nil || string(before) != string(after) {
		t.Errorf("target generation changed: %v", err)
	}
	if _, err := os.Lstat(alias); err != nil {
		t.Errorf("refused alias was removed: %v", err)
	}
	if _, err := Clean(canonical); err != nil {
		t.Fatalf("explicit canonical directory clean: %v", err)
	}
	if _, err := os.Stat(target); !os.IsNotExist(err) {
		t.Fatal("explicit canonical directory was not cleaned")
	}
}

func TestReviewCleanRechecksFinalAliasAfterLeaseWait(t *testing.T) {
	parent := t.TempDir()
	dir := filepath.Join(parent, "selected")
	target := filepath.Join(parent, "other")
	for _, path := range []string{dir, target} {
		if err := os.Mkdir(path, 0o700); err != nil {
			t.Fatal(err)
		}
		writeSnapshot(t, path, snapshotInventory(`"major":1,"minor":0,"lcid":0`))
	}
	_, err := cleanWithLease(context.Background(), dir, func(string) (func() error, error) {
		if err := os.Rename(dir, filepath.Join(parent, "original")); err != nil {
			t.Fatal(err)
		}
		reviewDirectoryAlias(t, dir, target)
		return func() error { return nil }, nil
	})
	if err == nil || !strings.Contains(err.Error(), "final alias") {
		t.Errorf("expected explicit final-alias refusal after lease acquisition: %v", err)
	}
	for _, path := range []string{target, filepath.Join(parent, "original")} {
		if _, err := os.Stat(ManifestPath(path)); err != nil {
			t.Errorf("preserved generation missing: %s: %v", path, err)
		}
	}
}

func TestReviewGeneratedExplicitAliasesPrecedePortableAliases(t *testing.T) {
	dir := t.TempDir()
	ref := PortableReferences()[0]
	writeProjectMetadata(t, dir, ref, `{"types":[{"name":"VBA.ZCustom","library":"VBA","kind":"generated-marker","aliases":["VBA","VBA.Collection"]}]}`, nil)
	got, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"VBA", "VBA.VBA"} {
		result := got.Symbols.Resolve(name, SymbolType)
		if result.Type == nil || result.Type.Kind != "generated-marker" {
			t.Errorf("generated explicit alias lost for %s: %+v", name, result)
		}
	}
	if result := got.Symbols.Resolve("VBA.Collection", SymbolType); result.Type == nil || result.Type.Name != "VBA.Collection" {
		t.Errorf("alias shadowed canonical type: %+v", result)
	}
	if got.Symbols.Resolve("Abs", SymbolValue).State != Resolved || got.Symbols.Resolve("UnknownFixtureType", SymbolType).State != Incomplete {
		t.Fatal("portable positive or partial negative boundary changed")
	}
}
