package coordination

import (
	"context"
	"errors"
	"os"
	"path/filepath"
	"runtime"
	"testing"
)

func TestTypeDBCommonLeaseCannotBeRemovedWithItsDestination(t *testing.T) {
	dir := filepath.Join(t.TempDir(), "metadata")
	if err := os.Mkdir(dir, 0o755); err != nil {
		t.Fatal(err)
	}
	lease, err := AcquireTypeDB(context.Background(), dir, false)
	if err != nil {
		t.Fatal(err)
	}
	if filepath.Dir(lease.Marker) == dir {
		t.Fatal("marker inside destination")
	}
	if err := os.Remove(dir); err != nil {
		t.Fatal(err)
	}
	if _, err := AcquireTypeDB(context.Background(), dir, false); err == nil {
		t.Fatal("deleted destination dropped lease")
	}
	if err := lease.Release(); err != nil {
		t.Fatal(err)
	}
}

func TestTypeDBCommonQuarantineCancellationAndKeys(t *testing.T) {
	dir := t.TempDir()
	_, root, key, err := TypeDBLocation(dir)
	if err != nil {
		t.Fatal(err)
	}
	_, aliasRoot, aliasKey, err := TypeDBLocation(filepath.Join(dir, "."))
	if err != nil || aliasRoot != root || aliasKey != key {
		t.Fatal("canonical alias key mismatch", err)
	}
	workbookKey, err := CommonKey(ResourceWorkbook, "fixture")
	if err != nil {
		t.Fatal(err)
	}
	dbKey, err := CommonKey(ResourceTypeDBDirectory, "fixture")
	if err != nil || workbookKey == dbKey {
		t.Fatal("resource scopes collided")
	}
	for _, contents := range []string{"", `{"token":"foreign"}`} {
		marker := filepath.Join(root, key, "writer.json")
		if err := os.MkdirAll(filepath.Dir(marker), 0o700); err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(marker, []byte(contents), 0o600); err != nil {
			t.Fatal(err)
		}
		if _, err := AcquireTypeDB(context.Background(), dir, false); err == nil {
			t.Fatal("quarantine automatically reclaimed")
		}
		if err := os.Remove(marker); err != nil {
			t.Fatal(err)
		} // Explicit test-owned offline cleanup.
	}
	ctx, cancel := context.WithCancel(context.Background())
	cancel()
	if _, err := AcquireTypeDB(ctx, dir, false); !errors.Is(err, context.Canceled) {
		t.Fatal(err)
	}
	lease, err := AcquireTypeDB(context.Background(), dir, false)
	if err != nil {
		t.Fatal(err)
	}
	if err := lease.Release(); err != nil {
		t.Fatal(err)
	}
}

func TestTypeDBUNCIsRejectedBeforeCanonicalFilesystemProbes(t *testing.T) {
	if runtime.GOOS != "windows" {
		return
	}
	for _, path := range []string{`\\uncontacted-server\share\metadata`, `\\?\UNC\uncontacted-server\share\metadata`} {
		if _, _, _, err := TypeDBLocation(path); err == nil {
			t.Fatal("UNC alias accepted")
		}
	}
}
