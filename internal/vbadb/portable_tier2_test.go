package vbadb_test

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestTier2ManifestAndLegacyPreservation(t *testing.T) {
	read := func(path string) []byte {
		t.Helper()
		body, err := os.ReadFile(path)
		if err != nil {
			t.Fatal(err)
		}
		return body
	}
	digest := func(body []byte) string {
		sum := sha256.Sum256(body)
		return hex.EncodeToString(sum[:])
	}
	var manifest struct {
		Coverage              string `json:"coverage"`
		GeneratorSHA256       string `json:"generator_sha256"`
		SharedGeneratorSHA256 string `json:"shared_generator_sha256"`
		SourceLockSHA256      string `json:"source_lock_sha256"`
		Inputs                []struct {
			Path   string `json:"path"`
			SHA256 string `json:"sha256"`
		} `json:"inputs"`
		Licenses []struct {
			Path   string `json:"path"`
			SHA256 string `json:"sha256"`
		} `json:"licenses"`
		Output struct {
			SHA256 string `json:"sha256"`
		} `json:"output"`
	}
	if err := json.Unmarshal(read("builtin/portable-tier2-provenance.json"), &manifest); err != nil {
		t.Fatal(err)
	}
	body := read("builtin/zz-portable-tier2.json")
	if digest(body) != manifest.Output.SHA256 || manifest.Coverage != "partial-positive-only" {
		t.Fatal("output digest/coverage lost")
	}
	bundle := filepath.Join("..", "..", "scripts", "portable-catalog", "tier2")
	for _, item := range append(manifest.Inputs, manifest.Licenses...) {
		if digest(read(filepath.Join(bundle, filepath.FromSlash(item.Path)))) != item.SHA256 {
			t.Errorf("source selection changed: %s", item.Path)
		}
	}
	for path, want := range map[string]string{"generate.py": manifest.GeneratorSHA256, "../generate.py": manifest.SharedGeneratorSHA256, "sources.lock.json": manifest.SourceLockSHA256} {
		if digest(read(filepath.Join(bundle, path))) != want {
			t.Errorf("producer changed: %s", path)
		}
	}
	legacy := vbadb.New()
	files, err := filepath.Glob("builtin/*.json")
	if err != nil {
		t.Fatal(err)
	}
	for _, file := range files {
		if filepath.Base(file) == "zz-portable-tier2.json" {
			continue
		}
		if err := legacy.MergeJSON(read(file)); err != nil {
			t.Fatal(err)
		}
	}
	combined, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	for _, typ := range legacy.Types {
		for _, member := range typ.Members() {
			got, ok := combined.ResolveMember(typ.Name, member.Name)
			if !ok || !reflect.DeepEqual(got, member) {
				t.Errorf("legacy signature changed: %s.%s: %+v", typ.Name, member.Name, got)
			}
		}
	}
	documentation := vbadb.New()
	if err := documentation.MergeJSON(body); err != nil {
		t.Fatal(err)
	}
	for _, typ := range documentation.Types {
		if typ.Source != "xlflow" || typ.Confidence != "curated" || len(typ.Aliases) > 0 || typ.DefaultMember != "" {
			t.Errorf("unproven provenance/default/alias: %+v", typ)
		}
	}
	for _, constant := range documentation.AllConstantsList() {
		for _, old := range legacy.ResolveConstants(constant.Name) {
			if strings.EqualFold(old.Library, constant.Library) && old.Value != constant.Value {
				t.Errorf("legacy value changed: %+v", constant)
			}
		}
	}
}

func TestTier2MembersOptionalAccessAndLegacyHints(t *testing.T) {
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	for _, tt := range []struct {
		receiver, member, result string
		parameters               int
		readOnly, writeOnly      bool
	}{
		{"Office.FileDialog", "FilterIndex", "Long", 0, false, false},
		{"Office.FileDialog", "Filters", "Office.FileDialogFilters", 0, true, false},
		{"Office.FileDialogFilter", "Description", "String", 0, true, false},
		{"Office.FileDialogFilters", "Add", "Office.FileDialogFilter", 3, false, false},
		{"Office.FileDialogFilters", "Delete", "", 1, false, false},
		{"Scripting.Dictionary", "Key", "Variant", 1, false, true},
		{"Scripting.FileSystemObject", "CopyFile", "", 3, false, false},
		{"Scripting.FileSystemObject", "GetBaseName", "String", 1, false, false},
		{"Scripting.TextStream", "AtEndOfStream", "Boolean", 0, true, false},
		{"Scripting.TextStream", "Read", "String", 1, false, false},
		{"Scripting.TextStream", "SkipLine", "", 0, false, false},
	} {
		m, ok := db.ResolveMember(tt.receiver, tt.member)
		if !ok || m.ReturnType != tt.result || len(m.Parameters) != tt.parameters || m.ReadOnly != tt.readOnly || m.WriteOnly != tt.writeOnly {
			t.Errorf("%s.%s: %+v", tt.receiver, tt.member, m)
		}
	}
	for _, receiver := range []string{"Office.FileDialogFilters", "Scripting.FileSystemObject"} {
		name := "Add"
		if receiver == "Scripting.FileSystemObject" {
			name = "CopyFile"
		}
		m, _ := db.ResolveMember(receiver, name)
		if len(m.Parameters) != 3 || !m.Parameters[2].Optional || m.Parameters[0].Optional || m.Parameters[1].Optional {
			t.Errorf("optional parameter contract: %+v", m)
		}
	}
	for _, receiver := range []string{"Scripting.Dictionary", "Office.FileDialogSelectedItems"} {
		typ, ok := db.ResolveType(receiver)
		if !ok || typ.DefaultMember != "Item" {
			t.Errorf("legacy default hint lost: %+v", typ)
		}
	}
	filters, ok := db.ResolveType("FileDialogFilters")
	if !ok || filters.Name != "Office.FileDialogFilters" || !filters.Collection || filters.DefaultMember != "" {
		t.Errorf("collection/short-name or unproven default: %+v", filters)
	}
	for _, name := range []string{"Dispose", "GetEnumerator", "Factory"} {
		if _, ok := db.ResolveMember("Office.FileDialogFilters", name); ok {
			t.Errorf("wrapper helper imported: %s", name)
		}
	}
}
