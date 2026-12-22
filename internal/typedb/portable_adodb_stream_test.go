package typedb

import (
	"os"
	"path/filepath"
	"testing"
)

func TestADODBStreamUnscopedOnlyAndNoInventedProfile(t *testing.T) {
	unscoped, err := LoadForRuntime(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	if _, ok := unscoped.DB.ResolveMember("ADODB.Stream", "ReadText"); !ok {
		t.Fatal("historical unscoped positive missing")
	}
	// Candidate identity/version/locale values are negative probes, not qualification evidence.
	ref := Reference{Name: "ADODB", LibID: "{00000201-0000-0010-8000-00AA006D2EA4}", Major: 2, Minor: 5}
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
			for _, name := range []string{"Stream", "ADODB.Stream", "adReadAll", "ADODB.adReadAll", "stWriteChar", "MSXML.DOMDocument"} {
				if got := result.Symbols.Resolve(name, SymbolAny); got.State != Incomplete {
					t.Errorf("partial miss/scoped leak: %s %+v", name, got)
				}
			}
			if _, ok := result.DB.ResolveMember("ADODB.Stream", "ReadText"); ok {
				t.Fatal("embedded member leaked")
			}
			if _, ok := result.DB.ResolveProgID("ADODB.Stream"); ok {
				t.Fatal("embedded ProgID leaked")
			}
			if result.Complete {
				t.Fatal("partial metadata became complete")
			}
		})
	}
}

func TestADODBStreamExplicitMetadataAndReferenceOrder(t *testing.T) {
	ref := Reference{Name: "ADODB", LibID: "{00000201-0000-0010-8000-00AA006D2EA4}", Major: 2, Minor: 5}
	other := Reference{Name: "Other", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	dir := t.TempDir()
	for name, body := range map[string]string{
		"ado.generated.json":   `{"types":[{"name":"ADODB.Stream","library":"ADODB","properties":[{"name":"ProvidedOnly","return_type":"String"}]}],"constants":[{"name":"adReadAll","library":"ADODB","type":"Long","value":"4"}]}`,
		"other.generated.json": `{"types":[{"name":"Other.Stream","library":"Other"}],"constants":[{"name":"adReadAll","library":"Other","type":"Long","value":"8"}]}`,
	} {
		if err := os.WriteFile(filepath.Join(dir, name), []byte(body), 0o644); err != nil {
			t.Fatal(err)
		}
	}
	if err := WriteManifest(dir, Manifest{Libraries: []ManifestLibrary{
		{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, Output: "ado.generated.json"},
		{Name: other.Name, LibID: other.LibID, Major: other.Major, Minor: other.Minor, Output: "other.generated.json"},
	}}); err != nil {
		t.Fatal(err)
	}
	for _, refs := range [][]Reference{{ref, other}, {other, ref}} {
		result, err := LoadForProject(dir, ReferenceInventory{References: refs, Complete: true})
		if err != nil {
			t.Fatal(err)
		}
		if got := result.Symbols.Resolve("Stream", SymbolType); got.State != Resolved || got.Library != refs[0].Name {
			t.Fatalf("reference order: %+v", got)
		}
		if _, ok := result.DB.ResolveMember("ADODB.Stream", "ProvidedOnly"); !ok {
			t.Fatal("explicit metadata lost")
		}
		if _, ok := result.DB.ResolveMember("ADODB.Stream", "ReadText"); ok {
			t.Fatal("embedded data supplemented scoped authority")
		}
		if got := result.Symbols.Resolve("ADODB.adReadAll", SymbolValue); got.State != Resolved || got.Library != "ADODB" {
			t.Fatalf("qualified explicit symbol lost: %+v", got)
		}
		for _, c := range result.DB.ResolveConstants("adReadAll") {
			if c.Library == "ADODB" && c.Value != "4" {
				t.Fatalf("explicit value replaced: %+v", c)
			}
		}
	}
}
