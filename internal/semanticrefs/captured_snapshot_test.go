package semanticrefs

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/typedb"
)

// This synthetic fixture attests a test namespace only, never an Office catalog.
func capturedFixture(t *testing.T, complete bool, mutate func(map[string]any)) (string, map[string]any) {
	t.Helper()
	dir := t.TempDir()
	generation := strings.Repeat("a", 32)
	output := "test." + generation + ".generated.json"
	inventoryName := "reference-inventory." + generation + ".json"
	body := []byte(`{"schema_version":2,"symbols":{"constants":[{"name":"KnownExternal","library":"TestLib","value":"1"}],"value_name_guards":[{"name":"GuardOnly","library":"TestLib"}]}}`)
	if err := os.WriteFile(filepath.Join(dir, output), body, 0600); err != nil {
		t.Fatal(err)
	}
	ref := map[string]any{"name": "TestLib", "libid": "{11111111-1111-1111-1111-111111111111}", "major": 1, "minor": 0, "lcid": 0}
	input := map[string]any{"schema_version": 1, "complete": complete, "references": []map[string]any{ref}}
	if mutate != nil {
		mutate(input)
	}
	encoded, err := json.Marshal(input)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, inventoryName), encoded, 0600); err != nil {
		t.Fatal(err)
	}
	libraryBody, err := json.Marshal(typedb.ManifestLibrary{
		Name: "TestLib", LibID: ref["libid"].(string), Major: 1, Output: output,
		NamespaceCoverage: &typedb.NamespaceCoverage{Values: true, Contract: "typelib-value-name-superset-v1", Evidence: "synthetic consumer snapshot boundary", SHA256: snapshotDigest(body)},
	})
	if err != nil {
		t.Fatal(err)
	}
	var library map[string]any
	if err := json.Unmarshal(libraryBody, &library); err != nil {
		t.Fatal(err)
	}
	manifest := map[string]any{
		"schema_version": 1, "generator": "xlflow", "catalog_revision": 6,
		"publication": "generation-v1", "generation": generation,
		"reference_inventory": map[string]any{"output": inventoryName, "sha256": snapshotDigest(encoded)},
		"libraries":           []map[string]any{library},
	}
	writeCapturedManifest(t, dir, manifest)
	return dir, manifest
}

func snapshotDigest(body []byte) string {
	sum := sha256.Sum256(body)
	return hex.EncodeToString(sum[:])
}

func writeCapturedManifest(t *testing.T, dir string, manifest map[string]any) {
	t.Helper()
	body, err := json.Marshal(manifest)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "manifest.json"), body, 0600); err != nil {
		t.Fatal(err)
	}
}

func TestCapturedSnapshotExplicitAdapterParity(t *testing.T) {
	for _, mode := range []string{"exact zero", "incomplete", "unknown broken", "source unavailable", "invalid identity", "missing major", "null major", "missing minor", "null minor", "missing locale", "null locale"} {
		t.Run(mode, func(t *testing.T) {
			dir, _ := capturedFixture(t, mode != "incomplete", func(input map[string]any) {
				if mode == "exact zero" || mode == "incomplete" {
					return
				}
				unknown := map[string]any{"name": "UnknownLib", "libid": "{22222222-2222-2222-2222-222222222222}", "major": 1, "minor": 0, "lcid": 0}
				switch mode {
				case "unknown broken":
					unknown["name"], unknown["libid"], unknown["broken"] = "BrokenReference1", "", true
				case "source unavailable":
					unknown["source_unavailable"] = true
				case "invalid identity":
					unknown["libid"] = "not-a-guid"
				default:
					field := strings.TrimPrefix(strings.TrimPrefix(mode, "missing "), "null ")
					if field == "locale" {
						field = "lcid"
					}
					if strings.HasPrefix(mode, "missing ") {
						delete(unknown, field)
					} else {
						unknown[field] = nil
					}
				}
				input["references"] = append(input["references"].([]map[string]any), unknown)
			})
			snapshot, err := typedb.LoadCapturedSnapshot(dir)
			if err != nil {
				t.Fatal(err)
			}
			cfg, warnings, err := ConfigFromInventoryJSON(snapshot.InventoryJSON)
			if err != nil {
				t.Fatal(err)
			}
			wantComplete := mode == "exact zero"
			if cfg.ReferencesComplete != wantComplete || snapshot.Inventory.Complete != wantComplete || len(cfg.References) != 1 || cfg.References[0].Minor != 0 || cfg.References[0].LCID != 0 {
				t.Fatalf("adapter/snapshot completeness drift: cfg=%+v snapshot=%+v warnings=%v", cfg, snapshot.Inventory, warnings)
			}
			legacy, err := Load(dir, cfg)
			if err != nil {
				t.Fatal(err)
			}
			for name, expected := range map[string]typedb.ResolutionState{"KnownExternal": typedb.Resolved, "GuardOnly": typedb.Incomplete, "MissingRead": typedb.Incomplete, "TestLib.MissingRead": typedb.Incomplete} {
				if wantComplete && strings.Contains(name, "MissingRead") {
					expected = typedb.Absent
				}
				if got, old := snapshot.Metadata.Symbols.Resolve(name, typedb.SymbolValue).State, legacy.Symbols.Resolve(name, typedb.SymbolValue).State; got != expected || old != expected {
					t.Fatalf("%s snapshot=%s explicit-config=%s want=%s", name, got, old, expected)
				}
			}
		})
	}
}

func TestCapturedSnapshotRejectsUnboundGeneration(t *testing.T) {
	for _, mode := range []string{"mixed inventory bytes", "mixed output bytes", "missing inventory", "missing inventory entry", "bad digest", "missing output", "parent inventory path", "absolute inventory path", "other generation inventory", "parent output path", "registry with stale sidecar", "legacy revision", "unknown publication"} {
		t.Run(mode, func(t *testing.T) {
			dir, manifest := capturedFixture(t, true, nil)
			inv := manifest["reference_inventory"].(map[string]any)
			lib := manifest["libraries"].([]map[string]any)[0]
			inventoryPath := filepath.Join(dir, inv["output"].(string))
			outputPath := filepath.Join(dir, lib["output"].(string))
			var err error
			switch mode {
			case "mixed inventory bytes":
				err = os.WriteFile(inventoryPath, []byte(`{"complete":false,"references":[]}`), 0600)
			case "mixed output bytes":
				err = os.WriteFile(outputPath, []byte(`{"constants":[]}`), 0600)
			case "missing inventory":
				err = os.Remove(inventoryPath)
			case "missing inventory entry":
				delete(manifest, "reference_inventory")
			case "bad digest":
				inv["sha256"] = strings.Repeat("0", 64)
			case "missing output":
				err = os.Remove(outputPath)
			case "parent inventory path":
				inv["output"] = "../" + inv["output"].(string)
			case "absolute inventory path":
				inv["output"] = inventoryPath
			case "other generation inventory":
				inv["output"] = "reference-inventory." + strings.Repeat("b", 32) + ".json"
			case "parent output path":
				lib["output"] = "../" + lib["output"].(string)
			case "registry with stale sidecar":
				delete(manifest, "reference_inventory")
				err = os.WriteFile(filepath.Join(dir, "reference-inventory.json"), []byte(`{"complete":true,"references":[]}`), 0600)
			case "legacy revision":
				manifest["catalog_revision"] = 5
			case "unknown publication":
				manifest["publication"] = "future"
			}
			if err != nil {
				t.Fatal(err)
			}
			writeCapturedManifest(t, dir, manifest)
			if snapshot, err := typedb.LoadCapturedSnapshot(dir); err == nil {
				t.Fatalf("unbound snapshot accepted: generation=%s inventory=%+v", snapshot.Generation, snapshot.Inventory)
			}
		})
	}
}
