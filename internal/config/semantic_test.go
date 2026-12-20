package config

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestSemanticReferenceInventory(t *testing.T) {
	const body = `[semantic]
references_complete = true
[[semantic.references]]
name = "VBA"
libid = "{000204EF-0000-0000-C000-000000000046}"
major = 4
minor = 2
[[semantic.references]]
name = "Excel"
libid = "{00020813-0000-0000-C000-000000000046}"
major = 1
minor = 9
lcid = 0
`
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, FileName), []byte(body), 0600); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if !cfg.Semantic.ReferencesComplete || len(cfg.Semantic.References) != 2 || cfg.Semantic.References[0].Name != "VBA" || cfg.Semantic.References[1].Name != "Excel" {
		t.Fatalf("inventory=%+v", cfg.Semantic)
	}
	written := t.TempDir()
	if err := Write(filepath.Join(written, FileName), cfg); err != nil {
		t.Fatal(err)
	}
	roundtrip, err := Load(written)
	if err != nil {
		t.Fatal(err)
	}
	if roundtrip.Semantic.References[1] != cfg.Semantic.References[1] || !roundtrip.Semantic.ReferencesComplete {
		t.Fatalf("roundtrip=%+v", roundtrip.Semantic)
	}
	for _, replacement := range []struct{ from, to string }{
		{"major = 4\n", ""},
		{"minor = 2\n", ""},
		{"major = 1\n", ""},
		{"minor = 9\n", ""},
		{"major = 4", "major = -1"},
		{"lcid = 0", "lcid = -1"},
		{"00020813-0000-0000-C000-000000000046", "invalid"},
		{"00020813-0000-0000-C000-000000000046", "000204EF-0000-0000-C000-000000000046"},
		{"references_complete = true", "reference_complete = true"},
	} {
		if err := os.WriteFile(filepath.Join(dir, FileName), []byte(strings.Replace(body, replacement.from, replacement.to, 1)), 0600); err != nil {
			t.Fatal(err)
		}
		if _, err := Load(dir); err == nil {
			t.Errorf("accepted invalid change %s", replacement.to)
		}
	}
}

func TestSemanticReferenceExplicitZeroMinorAndOptionalLCID(t *testing.T) {
	dir := t.TempDir()
	body := "[[semantic.references]]\nname = \"Example\"\nlibid = \"{000204EF-0000-0000-C000-000000000046}\"\nmajor = 1\nminor = 0\n"
	if err := os.WriteFile(filepath.Join(dir, FileName), []byte(body), 0600); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Semantic.References[0].Minor != 0 || cfg.Semantic.References[0].LCID != 0 {
		t.Fatalf("reference=%+v", cfg.Semantic.References[0])
	}
}
