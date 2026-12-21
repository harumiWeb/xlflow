package typedb

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestTier3VBIDEHasNoInventedPortableProfile(t *testing.T) {
	// Candidate identities/locales below are negative probes, never profile evidence.
	ref := Reference{Name: "VBIDE", LibID: "{0002E157-0000-0000-C000-000000000046}", Major: 5, Minor: 3}
	for _, mode := range []string{"NoRef", "unknown profile", "unknown version", "version mismatch", "locale mismatch", "broken", "unrelated"} {
		t.Run(mode, func(t *testing.T) {
			refs := []Reference{ref}
			switch mode {
			case "NoRef":
				refs = nil
			case "unknown version":
				refs[0].Major, refs[0].Minor = 0, 0
			case "version mismatch":
				refs[0].Minor++
			case "locale mismatch":
				refs[0].LCID = 1033
			case "broken":
				refs[0].Broken = true
			case "unrelated":
				refs = PortableReferences()
			}
			result, err := LoadForProject(t.TempDir(), ReferenceInventory{References: refs, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			for _, name := range []string{"CodeModule", "VBIDE.CodeModule", "VBIDE", "MSXML.DOMDocument"} {
				if got := result.Symbols.Resolve(name, SymbolAny); got.State != Incomplete {
					t.Errorf("unqualified profile leaked %s: %+v", name, got)
				}
			}
			if _, ok := result.DB.ResolveMember("VBIDE.CodeModule", "ReplaceLine"); ok {
				t.Fatal("embedded member leaked into scoped database")
			}
			if result.Complete {
				t.Fatal("partial metadata proved completeness")
			}
			if mode == "unknown profile" && !strings.Contains(strings.Join(result.Warnings, "\n"), "no applicable metadata") {
				t.Fatal("missing unsupported profile warning")
			}
		})
	}
}

func TestTier3ExplicitMetadataStandsAloneAndKeepsReferenceOrder(t *testing.T) {
	ref := Reference{Name: "VBIDE", LibID: "{0002E157-0000-0000-C000-000000000046}", Major: 5, Minor: 3}
	other := Reference{Name: "Other", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	dir := t.TempDir()
	for name, body := range map[string]string{
		"vbide.generated.json": `{"types":[{"name":"VBIDE.CodeModule","library":"VBIDE","properties":[{"name":"ProvidedOnly","return_type":"String"}]}]}`,
		"other.generated.json": `{"types":[{"name":"Other.CodeModule","library":"Other"}]}`,
	} {
		if err := os.WriteFile(filepath.Join(dir, name), []byte(body), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{
		{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "vbide.generated.json"},
		{Name: other.Name, LibID: other.LibID, Major: other.Major, Minor: other.Minor, Output: "other.generated.json"},
	}}); err != nil {
		t.Fatal(err)
	}
	for _, refs := range [][]Reference{{ref, other}, {other, ref}} {
		result, err := LoadForProject(dir, ReferenceInventory{References: refs, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		if got := result.Symbols.Resolve("CodeModule", SymbolType); got.State != Resolved || got.Library != refs[0].Name {
			t.Fatalf("order changed: %+v", got)
		}
		if _, ok := result.DB.ResolveMember("VBIDE.CodeModule", "ProvidedOnly"); !ok {
			t.Fatal("explicit metadata lost")
		}
		if _, ok := result.DB.ResolveMember("VBIDE.CodeModule", "ReplaceLine"); ok {
			t.Fatal("unscoped catalog overlaid explicit metadata")
		}
	}
}
