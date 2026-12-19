package typedb

import (
	"strings"
	"testing"
)

func TestCapturedManifestFlatRuntimeCannotEstablishProjectNegatives(t *testing.T) {
	for _, complete := range []bool{false, true} {
		t.Run(map[bool]string{false: "incomplete", true: "complete"}[complete], func(t *testing.T) {
			dir := t.TempDir()
			inventory := snapshotInventory(`"major":1,"minor":0,"lcid":0`)
			if !complete {
				inventory = strings.Replace(inventory, `"complete":true`, `"complete":false`, 1)
			}
			manifest := writeSnapshot(t, dir, inventory)
			flat, err := LoadForRuntime(dir)
			if err != nil {
				t.Fatal(err)
			}
			if flat.Complete || !flat.Generated {
				t.Errorf("flat captured subset claimed project completeness: complete=%v generated=%v", flat.Complete, flat.Generated)
			}
			if _, ok := flat.DB.ResolveConstant("Known"); !ok {
				t.Fatal("flat positive lost")
			}
			snapshot, err := LoadCapturedSnapshot(dir)
			if err != nil {
				t.Fatal(err)
			}
			if snapshot.Inventory.Complete != complete || snapshot.Metadata.Complete != complete || snapshot.Metadata.Symbols.Resolve("Known", SymbolValue).State != Resolved {
				t.Fatal("matching snapshot completeness/positive changed")
			}
			want := Incomplete
			if complete {
				want = Absent
			}
			if got := snapshot.Metadata.Symbols.Resolve("Missing", SymbolValue).State; got != want {
				t.Fatalf("scoped coverage lost: %s want %s", got, want)
			}
			// Registry manifests do not adopt a leftover captured inventory.
			manifest.ReferenceInventory = nil
			if err := WriteManifest(dir, manifest); err != nil {
				t.Fatal(err)
			}
			registry, err := LoadForRuntime(dir)
			if err != nil || !registry.Complete || !registry.Generated {
				t.Fatal("registry artifact-health compatibility changed", err)
			}
		})
	}
}

func TestCapturedStrictMajorZeroRemainsDistinctFromManualProjectZero(t *testing.T) {
	dir := t.TempDir()
	manifest := writeSnapshot(t, dir, snapshotInventory(`"major":0,"minor":0,"lcid":0`))
	manifest.Libraries[0].Major = 0
	if err := WriteManifest(dir, manifest); err != nil {
		t.Fatal(err)
	}
	snapshot, err := LoadCapturedSnapshot(dir)
	if err != nil {
		t.Fatal(err)
	}
	if snapshot.Inventory.Complete || len(snapshot.Inventory.References) != 0 || snapshot.Metadata.Symbols.Resolve("Known", SymbolValue).State != Incomplete {
		t.Fatal("strict captured major-zero contract changed")
	}
	manual, err := LoadForProject(dir, ReferenceInventory{Complete: true, References: []Reference{{Name: "TestLib", LibID: snapshotGUID, Major: 0}}})
	if err != nil {
		t.Fatal(err)
	}
	if !manual.Complete || manual.Symbols.Resolve("Known", SymbolValue).State != Resolved || manual.Symbols.Resolve("Missing", SymbolValue).State != Absent {
		t.Fatal("explicit manual project major-zero contract changed")
	}
}
