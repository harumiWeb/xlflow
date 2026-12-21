package config

import (
	"bytes"
	"strings"
	"testing"
)

func TestWithSemanticReferencesPreservesAuthoredBytesAndConflict(t *testing.T) {
	cfg := SemanticConfig{References: []SemanticReference{{Name: "Synthetic", LibID: "{11111111-2222-3333-4444-555555555555}", Major: 2}}}
	for _, nl := range []string{"\n", "\r\n"} {
		prefix := strings.ReplaceAll("# Keep my comment\n[excel]\npath = 'book.xlsm' # spelling retained\n[lint]\nmax_procedure_lines = 77\n", "\n", nl)
		original := []byte(prefix)
		got, err := WithSemanticReferences(original, cfg, false)
		if err != nil {
			t.Fatal(err)
		}
		if !bytes.HasPrefix(got, original) || !bytes.Contains(got, []byte("references_complete = false")) {
			t.Fatal("unrelated authored bytes changed")
		}
		if _, err := WithSemanticReferences(got, cfg, false); err == nil {
			t.Fatal("implicit overwrite accepted")
		}
		replaced, err := WithSemanticReferences(got, cfg, true)
		if err != nil || !bytes.HasPrefix(replaced, original) {
			t.Fatalf("replacement: %s %v", replaced, err)
		}
	}
}

func TestWithSemanticReferencesRejectsUnsafeLayoutsAndProtectsMultilineStrings(t *testing.T) {
	cfg := SemanticConfig{References: []SemanticReference{{Name: "Synthetic", LibID: "{11111111-2222-3333-4444-555555555555}", Major: 2}}}
	for _, original := range []string{
		`semantic = {references_complete = true}`,
		"[\"semantic\"]\nreferences_complete = true\n",
		"[semantic]\nreferences_complete = true\n['semantic'.references]\nname='alternate'\n",
		"[excel]\npath = '''\n[semantic]\nnot a real header\n'''\n",
	} {
		if _, err := WithSemanticReferences([]byte(original), cfg, true); err == nil {
			t.Fatalf("unsafe layout accepted: %s", original)
		}
	}
	original := "[excel]\npath = 'book.xlsm'\n[semantic]\nreferences_complete = true\n[[semantic.references]]\nname='Old'\nlibid='{99999999-8888-7777-6666-555555555555}'\nmajor=1\nminor=0\n[lint]\n# retain after semantic\nmax_procedure_lines=37\n"
	got, err := WithSemanticReferences([]byte(original), cfg, true)
	if err != nil {
		t.Fatal(err)
	}
	if bytes.Contains(got, []byte("Old")) || !bytes.Contains(got, []byte("[lint]\n# retain after semantic\nmax_procedure_lines=37\n")) {
		t.Fatalf("replacement damage: %s", got)
	}
}

func TestWithSemanticReferencesPreservesFollowingTableComments(t *testing.T) {
	cfg := SemanticConfig{References: []SemanticReference{{Name: "Synthetic", LibID: "{11111111-2222-3333-4444-555555555555}", Major: 2}}}
	for _, nl := range []string{"\n", "\r\n"} {
		tail := strings.ReplaceAll("\n# Lint budget rationale\n# Preserve these exact bytes\n[lint]\nmax_procedure_lines = 37\n", "\n", nl)
		original := []byte(strings.ReplaceAll("[semantic]\nreferences_complete = true\n", "\n", nl) + tail)
		got, err := WithSemanticReferences(original, cfg, true)
		if err != nil {
			t.Fatal(err)
		}
		if !bytes.Contains(got, []byte(tail)) {
			t.Errorf("following-table comment bytes lost: %q", got)
		}
		if _, err := WithSemanticReferences(original, cfg, false); err == nil {
			t.Fatal("replacement approval bypassed")
		}
	}
}

func TestWithSemanticReferencesSpacedBareHeaders(t *testing.T) {
	cfg := SemanticConfig{References: []SemanticReference{{Name: "New", LibID: "{11111111-2222-3333-4444-555555555555}", Major: 2}}}
	for _, nl := range []string{"\n", "\r\n"} {
		for _, header := range []string{"[ semantic ]", "[\tsemantic\t]"} {
			original := strings.ReplaceAll(header+"\nreferences_complete=true\n[[ semantic.references ]]\nname='Old'\nlibid='{99999999-8888-7777-6666-555555555555}'\nmajor=1\nminor=0\n# retained rationale\n[lint]\nmax_procedure_lines=37\n", "\n", nl)
			got, err := WithSemanticReferences([]byte(original), cfg, true)
			if err != nil || bytes.Contains(got, []byte("name='Old'")) || !bytes.Contains(got, []byte("# retained rationale"+nl+"[lint]")) {
				t.Errorf("spaced header replacement: %q %v", got, err)
			}
			if _, err := WithSemanticReferences([]byte(original), cfg, false); err == nil {
				t.Fatal("explicit replacement guard lost")
			}
		}
	}
	for _, original := range []string{`["semantic"]` + "\nreferences_complete=true\n", `['semantic']` + "\nreferences_complete=true\n", "semantic.references_complete=true\n", "[ semantic ]\nreferences_complete=true\n[semantic.extra]\nvalue=1\n"} {
		if _, err := WithSemanticReferences([]byte(original), cfg, true); err == nil {
			t.Errorf("unsupported quoted/dotted layout accepted: %s", original)
		}
	}
}
