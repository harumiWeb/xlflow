package vbadb_test

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestADODBStreamSourceManifestAndPriorCatalogs(t *testing.T) {
	read := func(path string) []byte {
		t.Helper()
		b, err := os.ReadFile(path)
		if err != nil {
			t.Fatal(err)
		}
		return b
	}
	digest := func(b []byte) string { sum := sha256.Sum256(b); return hex.EncodeToString(sum[:]) }
	var manifest struct {
		Coverage              string `json:"coverage"`
		GeneratorSHA256       string `json:"generator_sha256"`
		SharedGeneratorSHA256 string `json:"shared_generator_sha256"`
		SourceLockSHA256      string `json:"source_lock_sha256"`
		SourceLock            struct {
			Sources []struct{ Path, SHA256 string } `json:"sources"`
		} `json:"source_lock"`
		Output struct{ SHA256 string } `json:"output"`
	}
	if err := json.Unmarshal(read("builtin/portable-adodb-stream-provenance.json"), &manifest); err != nil {
		t.Fatal(err)
	}
	if manifest.Coverage != "partial-positive-only" || digest(read("builtin/zz-portable-adodb-stream.json")) != manifest.Output.SHA256 {
		t.Fatal("output provenance mismatch")
	}
	bundle := filepath.Join("..", "..", "scripts", "portable-catalog", "adodb-stream")
	for _, src := range manifest.SourceLock.Sources {
		if digest(read(filepath.Join(bundle, filepath.FromSlash(src.Path)))) != src.SHA256 {
			t.Errorf("source changed: %s", src.Path)
		}
	}
	for path, expected := range map[string]string{"generate.py": manifest.GeneratorSHA256, "../generate.py": manifest.SharedGeneratorSHA256, "sources.lock.json": manifest.SourceLockSHA256} {
		if digest(read(filepath.Join(bundle, path))) != expected {
			t.Errorf("producer changed: %s", path)
		}
	}
	prior := vbadb.New()
	files, err := filepath.Glob("builtin/*.json")
	if err != nil {
		t.Fatal(err)
	}
	for _, file := range files {
		if filepath.Base(file) != "zz-portable-adodb-stream.json" && filepath.Base(file) != "zz-portable-adodb-stream-mode.json" {
			if err := prior.MergeJSON(read(file)); err != nil {
				t.Fatal(err)
			}
		}
	}
	combined, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	for _, typ := range prior.Types {
		got, ok := combined.ResolveType(typ.Name)
		if !ok || !reflect.DeepEqual(typ, got) {
			t.Errorf("prior type changed: %s", typ.Name)
		}
	}
	for _, c := range prior.AllConstantsList() {
		found := false
		for _, got := range combined.ResolveConstants(c.Name) {
			found = found || reflect.DeepEqual(c, got)
		}
		if !found {
			t.Errorf("prior constant changed: %s", c.Name)
		}
	}
}

func TestADODBStreamBoundedMembersConstantsAndOmissions(t *testing.T) {
	// A1 remains exactly its reviewed 12-member raw projection. A2 is tested separately.
	raw, err := os.ReadFile("builtin/zz-portable-adodb-stream.json")
	if err != nil {
		t.Fatal(err)
	}
	db := vbadb.New()
	err = db.MergeJSON(raw)
	if err != nil {
		t.Fatal(err)
	}
	typ, ok := db.ResolveType("ADODB.Stream")
	if !ok || len(typ.Members()) != 12 || typ.Source != "xlflow" || typ.Confidence != "curated" || typ.DefaultMember != "" || typ.Collection || len(typ.Aliases) != 0 {
		t.Fatalf("unsupported type/default/coverage assertion: %+v", typ)
	}
	for _, tt := range []struct {
		name, result string
		args         int
		readOnly     bool
	}{
		{"Close", "", 0, false}, {"Read", "Variant", 1, false}, {"ReadText", "String", 1, false},
		{"Write", "", 1, false}, {"WriteText", "", 2, false}, {"LoadFromFile", "", 1, false},
		{"Charset", "String", 0, false}, {"Position", "Long", 0, false}, {"Type", "ADODB.StreamTypeEnum", 0, false},
		{"Size", "Long", 0, true}, {"EOS", "Boolean", 0, true}, {"State", "Long", 0, true},
	} {
		m, ok := db.ResolveMember("ADODB.Stream", tt.name)
		if !ok || m.ReturnType != tt.result || len(m.Parameters) != tt.args || m.ReadOnly != tt.readOnly || m.WriteOnly {
			t.Errorf("%s: %+v", tt.name, m)
		}
	}
	for _, name := range []string{"Read", "ReadText", "WriteText"} {
		m, _ := db.ResolveMember("ADODB.Stream", name)
		if !m.Parameters[len(m.Parameters)-1].Optional {
			t.Errorf("optional argument lost: %+v", m)
		}
	}
	for _, name := range []string{"Write", "WriteText", "LoadFromFile"} {
		m, _ := db.ResolveMember("ADODB.Stream", name)
		if m.Parameters[0].Optional {
			t.Errorf("required argument lost: %+v", m)
		}
	}
	for name, value := range map[string]string{"adTypeBinary": "1", "adTypeText": "2", "adSaveCreateNotExist": "1", "adSaveCreateOverWrite": "2", "adReadAll": "-1", "adReadLine": "-2", "adWriteChar": "0", "adWriteLine": "1"} {
		c, ok := db.ResolveConstant(name)
		if !ok || c.Value != value || c.Type != "Long" || c.Library != "ADODB" {
			t.Errorf("constant %s: %+v", name, c)
		}
	}
	for _, name := range []string{"Open", "SaveToFile", "CopyTo", "Mode", "SetEOS", "Item", "Dispose"} {
		if _, ok := db.ResolveMember("ADODB.Stream", name); ok {
			t.Errorf("unreviewed member imported: %s", name)
		}
	}
	for _, name := range []string{"stWriteChar", "stWriteLine", "adSaveCreateNotExists"} {
		if _, ok := db.ResolveConstant(name); ok {
			t.Errorf("unreviewed alias imported: %s", name)
		}
	}
	if got, ok := db.ResolveProgID("ADODB.Stream"); !ok || got.Name != "ADODB.Stream" {
		t.Fatalf("ProgID: %+v %t", got, ok)
	}
}
