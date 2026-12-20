package typedb

import (
	"strings"
	"testing"
)

func TestTier2OfficeReferenceBoundaries(t *testing.T) {
	office := PortableReferences()[2]
	for _, mode := range []string{"applicable", "incomplete inventory", "unreferenced", "version", "locale", "identity", "broken"} {
		t.Run(mode, func(t *testing.T) {
			ref := office
			inventory := ReferenceInventory{References: []Reference{ref}, Complete: true}
			switch mode {
			case "incomplete inventory":
				inventory.Complete = false
			case "unreferenced":
				inventory.References = nil
			case "version":
				inventory.References[0].Minor++
			case "locale":
				inventory.References[0].LCID = 1033
			case "identity":
				inventory.References[0].LibID = "{11111111-1111-1111-1111-111111111111}"
			case "broken":
				inventory.References[0].Broken = true
			}
			result, err := LoadForProject(t.TempDir(), inventory)
			if err != nil {
				t.Fatal(err)
			}
			want := Incomplete
			if mode == "applicable" || mode == "incomplete inventory" {
				want = Resolved
			}
			for _, name := range []string{"msoFileDialogFolderPicker", "Office.msoFileDialogFolderPicker", "MsoFileDialogType.msoFileDialogFolderPicker", "Office.MsoFileDialogType.msoFileDialogFolderPicker", "msoShapeDiamond"} {
				got := result.Symbols.Resolve(name, SymbolValue)
				if got.State != want || (want == Resolved && (got.Constant == nil || got.Library != "Office")) {
					t.Errorf("%s: %+v want %s", name, got, want)
				}
			}
			for _, name := range []string{"UnknownTier2", "Office.UnknownTier2", "Office.xlThin", "SoftEdgeTypeMixed", "msoSoftEdgeTypeMixed", "msoIgxGraphic", "msoSmartArt", "Scripting.ForReading", "MSXML.DOMDocument"} {
				if got := result.Symbols.Resolve(name, SymbolAny); got.State != Incomplete {
					t.Errorf("unproven symbol %s: %+v", name, got)
				}
			}
			if result.Complete || result.Generated || (mode != "unreferenced" && !strings.Contains(strings.Join(result.Warnings, "\n"), "partial")) {
				t.Fatal("Tier2 positives must retain partial, curated metadata")
			}
		})
	}
}

func TestTier2ScriptingHasNoInventedPortableProfile(t *testing.T) {
	// This is a synthetic candidate, not newly accepted profile evidence.
	ref := Reference{Name: "Scripting", LibID: "{420B2830-E718-11CF-893D-00A0C9054228}", Major: 1}
	result, err := LoadForProject(t.TempDir(), ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"Scripting.Dictionary", "Scripting.FileSystemObject", "ForReading", "Scripting.ForReading"} {
		if got := result.Symbols.Resolve(name, SymbolAny); got.State != Incomplete {
			t.Errorf("unaudited profile leaked %s: %+v", name, got)
		}
	}
	if !strings.Contains(strings.Join(result.Warnings, "\n"), "no applicable metadata") {
		t.Fatal("missing actionable unsupported-profile warning")
	}
}

func TestTier2OfficePriorityCanonicalAndAliasCollision(t *testing.T) {
	office := PortableReferences()[2]
	other := Reference{Name: "Other", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	dir := t.TempDir()
	writeProjectMetadata(t, dir, other, `{"types":[{"name":"Other.FileDialogFilters","library":"Other"},{"name":"Other.Helper","library":"Other","aliases":["FileDialogFilters"]}],"constants":[{"name":"msoFileDialogFolderPicker","library":"Other","value":"999"}]}`, nil)
	for _, refs := range [][]Reference{{office, other}, {other, office}} {
		result, err := LoadForProject(dir, ReferenceInventory{References: refs, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		for _, name := range []string{"FileDialogFilters", "msoFileDialogFolderPicker"} {
			if got := result.Symbols.Resolve(name, SymbolAny); got.State != Resolved || got.Library != refs[0].Name {
				t.Errorf("reference priority %s: %+v", name, got)
			}
		}
		if got := result.Symbols.Resolve("Other.FileDialogFilters", SymbolType); got.Type == nil || got.Type.Name != "Other.FileDialogFilters" {
			t.Fatalf("alias displaced canonical declaration: %+v", got)
		}
		if got := result.Symbols.Resolve("Office.msoFileDialogFolderPicker", SymbolValue); got.Constant == nil || got.Constant.Value != "4" {
			t.Fatalf("qualified Office constant lost: %+v", got)
		}
		if got := result.Symbols.Resolve("Other.msoFileDialogFolderPicker", SymbolValue); got.Constant == nil || got.Constant.Value != "999" {
			t.Fatalf("qualified local constant lost: %+v", got)
		}
	}
}
