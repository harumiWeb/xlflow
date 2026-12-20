package typedb

import (
	"context"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/coordination"
)

const snapshotGeneration = "123456789012345678901234567890ab"
const snapshotGUID = "{11111111-2222-3333-4444-555555555555}"

func writeSnapshot(t *testing.T, dir, inventory string) Manifest {
	t.Helper()
	output := "test." + snapshotGeneration + ".generated.json"
	body := []byte(`{"schema_version":2,"symbols":{"types":[{"name":"TestLib.Widget","library":"TestLib"}],"constants":[{"name":"Known","library":"TestLib"}]}}`)
	digest := func(b []byte) string { s := sha256.Sum256(b); return hex.EncodeToString(s[:]) }
	name := "reference-inventory." + snapshotGeneration + ".json"
	for n, b := range map[string][]byte{output: body, name: []byte(inventory)} {
		if err := os.WriteFile(filepath.Join(dir, n), b, 0o644); err != nil {
			t.Fatal(err)
		}
	}
	m := Manifest{CatalogRevision: 6, Publication: "generation-v1", Generation: snapshotGeneration, ReferenceInventory: &ManifestInventory{Output: name, SHA256: digest([]byte(inventory))}, Libraries: []ManifestLibrary{{Name: "TestLib", LibID: snapshotGUID, Major: 1, Output: output, NamespaceCoverage: &NamespaceCoverage{Types: true, Values: true, Evidence: "controlled full namespace", SHA256: digest(body)}}}}
	if err := WriteManifest(dir, m); err != nil {
		t.Fatal(err)
	}
	return m
}

func snapshotInventory(fields string) string {
	return `{"complete":true,"references":[{"name":"TestLib","libid":"` + snapshotGUID + `",` + fields + `}]}`
}

func TestCapturedSnapshotIdentityFallback(t *testing.T) {
	for _, fields := range []string{`"major":1,"minor":0,"lcid":0`, `"major":null,"minor":0,"lcid":0`, `"major":1,"lcid":0`, `"major":1,"minor":0,"lcid":null`, `"major":1,"minor":0`, `"major":1,"minor":0,"lcid":0,"broken":true`, `"major":1,"minor":0,"lcid":0,"source_unavailable":true`} {
		t.Run(fields, func(t *testing.T) {
			dir := t.TempDir()
			writeSnapshot(t, dir, snapshotInventory(fields))
			got, err := LoadCapturedSnapshot(dir)
			if err != nil {
				t.Fatal(err)
			}
			valid := fields == `"major":1,"minor":0,"lcid":0`
			if got.Inventory.Complete != valid || got.Metadata.Complete != valid {
				t.Fatalf("nullable/zero parity lost: %+v", got.Inventory)
			}
			want := Incomplete
			if valid {
				want = Absent
			}
			if state := got.Metadata.Symbols.Resolve("Miss", SymbolValue).State; state != want {
				t.Fatalf("miss %s want %s", state, want)
			}
			if valid && got.Metadata.Symbols.Resolve("Known", SymbolValue).State != Resolved {
				t.Fatal("positive lost")
			}
			got.InventoryJSON[0] = 'x'
			again, err := LoadCapturedSnapshot(dir)
			if err != nil || again.InventoryJSON[0] != '{' {
				t.Fatal("returned bytes changed source or later call")
			}
		})
	}
}

func TestCapturedSnapshotRejectsUnboundIdentity(t *testing.T) {
	for _, bad := range []string{"not-a-guid", ""} {
		dir := t.TempDir()
		writeSnapshot(t, dir, strings.ReplaceAll(snapshotInventory(`"major":1,"minor":0,"lcid":0`), snapshotGUID, bad))
		got, err := LoadCapturedSnapshot(dir)
		if err != nil {
			t.Fatal(err)
		}
		if got.Inventory.Complete || got.Metadata.Symbols.Resolve("Miss", SymbolValue).State != Incomplete {
			t.Fatal("invalid GUID established absence")
		}
	}
}

func TestCapturedSnapshotRejectsChangedOrUnboundPublication(t *testing.T) {
	for _, kind := range []string{"digest", "path", "missing", "old-revision", "registry", "output-digest", "manifest-race", "duplicate-output"} {
		t.Run(kind, func(t *testing.T) {
			dir := t.TempDir()
			m := writeSnapshot(t, dir, snapshotInventory(`"major":1,"minor":0,"lcid":0`))
			switch kind {
			case "duplicate-output":
				m.Libraries = append(m.Libraries, m.Libraries[0])
			case "digest":
				m.ReferenceInventory.SHA256 = strings.Repeat("0", 64)
			case "path":
				m.ReferenceInventory.Output = "../inventory.json"
			case "missing":
				if err := os.Remove(filepath.Join(dir, m.ReferenceInventory.Output)); err != nil {
					t.Fatal(err)
				}
			case "old-revision":
				m.CatalogRevision = 5
			case "registry":
				m.ReferenceInventory = nil
			case "output-digest":
				m.Libraries[0].NamespaceCoverage.SHA256 = strings.Repeat("0", 64)
			}
			if err := WriteManifest(dir, m); err != nil {
				t.Fatal(err)
			}
			count := 0
			_, err := loadCapturedSnapshot(dir, func(path string) ([]byte, error) {
				b, e := os.ReadFile(path)
				if path == ManifestPath(dir) {
					count++
					if kind == "manifest-race" && count == 2 {
						b = append(b, ' ')
					}
				}
				return b, e
			})
			if err == nil {
				t.Fatal("unbound snapshot accepted")
			}
			if kind == "registry" && !errors.Is(err, ErrCaptureInventoryUnavailable) {
				t.Fatal(err)
			}
		})
	}
}

func TestCleanRefusesSuccessorIncludingManifestFreeTransition(t *testing.T) {
	for _, beforeManifest := range []bool{true, false} {
		dir := t.TempDir()
		if beforeManifest {
			if err := os.WriteFile(ManifestPath(dir), []byte(`{"generation":"old"}`), 0o644); err != nil {
				t.Fatal(err)
			}
		}
		_, err := cleanWithLease(context.Background(), dir, func(path string) (func() error, error) {
			if e := os.WriteFile(ManifestPath(dir), []byte(`{"generation":"successor"}`), 0o644); e != nil {
				t.Fatal(e)
			}
			lease, e := coordination.AcquireTypeDB(context.Background(), path, false)
			if e != nil {
				return nil, e
			}
			return lease.Release, nil
		})
		if !errors.Is(err, ErrGenerationChanged) {
			t.Fatalf("successor removed: %v", err)
		}
		if _, e := os.Stat(ManifestPath(dir)); e != nil {
			t.Fatal(e)
		}
	}
}

func TestCleanCommonExclusionCancellationAndIndependentDirectory(t *testing.T) {
	dir := t.TempDir()
	writeSnapshot(t, dir, snapshotInventory(`"major":1,"minor":0,"lcid":0`))
	lease, err := coordination.AcquireTypeDB(context.Background(), dir, false)
	if err != nil {
		t.Fatal(err)
	}
	if _, err = Clean(dir); err == nil {
		t.Fatal("clean bypassed common owner")
	}
	if _, err = Clean(t.TempDir()); err != nil {
		t.Fatal(err)
	}
	if err = lease.Release(); err != nil {
		t.Fatal(err)
	}
	ctx, cancel := context.WithCancel(context.Background())
	cancel()
	if _, err = CleanContext(ctx, dir); !errors.Is(err, context.Canceled) {
		t.Fatal(err)
	}
	if _, err = Clean(dir); err != nil {
		t.Fatal(err)
	}
}

// Keep the fixture's manifest JSON shape independently inspectable.
func TestSnapshotManifestHasSeparateInventoryAndCoverageDigests(t *testing.T) {
	dir := t.TempDir()
	writeSnapshot(t, dir, snapshotInventory(`"major":1,"minor":0,"lcid":0`))
	body, err := os.ReadFile(ManifestPath(dir))
	if err != nil {
		t.Fatal(err)
	}
	var raw map[string]json.RawMessage
	if err = json.Unmarshal(body, &raw); err != nil || len(raw["reference_inventory"]) == 0 {
		t.Fatal(err)
	}
}
