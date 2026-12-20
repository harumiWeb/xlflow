package semanticrefs

import (
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"os"
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/testsupport/refmetadata"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestCapturedInventoryConversionPreservesExactness(t *testing.T) {
	dir := t.TempDir()
	exact := refmetadata.Write(t, dir, true)
	ref := exact.References[0]
	entry := func() map[string]any {
		return map[string]any{"name": ref.Name, "libid": ref.LibID, "major": ref.Major, "minor": ref.Minor, "lcid": 0, "broken": false}
	}
	for _, mode := range []string{"normal zero", "source incomplete", "unknown broken", "null locale", "missing locale", "unavailable source", "invalid identity", "known broken"} {
		t.Run(mode, func(t *testing.T) {
			complete := mode != "source incomplete"
			refs := []map[string]any{entry()}
			if mode == "known broken" {
				refs[0]["broken"] = true
			} else if mode != "normal zero" && mode != "source incomplete" {
				unknown := entry()
				unknown["name"], unknown["libid"] = "Unavailable", "{22222222-2222-2222-2222-222222222222}"
				switch mode {
				case "unknown broken":
					unknown["name"], unknown["libid"], unknown["broken"] = "BrokenReference1", "", true
				case "null locale":
					unknown["lcid"] = nil
				case "missing locale":
					delete(unknown, "lcid")
				case "unavailable source":
					unknown["source_unavailable"], unknown["source_error"] = true, "private source cannot be loaded"
				case "invalid identity":
					unknown["libid"] = "not-a-guid"
				}
				refs = append(refs, unknown)
			}
			body, err := json.Marshal(map[string]any{"complete": complete, "references": refs})
			if err != nil {
				t.Fatal(err)
			}
			got, warnings, err := ConfigFromInventoryJSON(body)
			if err != nil {
				t.Fatal(err)
			}
			wantComplete := mode == "normal zero"
			if got.ReferencesComplete != wantComplete || len(got.References) != 1 || got.References[0].LCID != 0 || got.References[0].Name != ref.Name {
				t.Fatalf("conversion=%+v warnings=%v", got, warnings)
			}
			if (len(warnings) == 0) != wantComplete {
				t.Fatalf("incomplete exclusions need warnings: %v", warnings)
			}
			cfg := config.Default()
			cfg.Semantic = got
			project := t.TempDir()
			if err := config.Write(filepath.Join(project, config.FileName), cfg); err != nil {
				t.Fatal(err)
			}
			roundtrip, err := config.Load(project)
			if err != nil || roundtrip.Semantic.ReferencesComplete != wantComplete || len(roundtrip.Semantic.References) != 1 {
				t.Fatalf("config roundtrip=%+v err=%v", roundtrip.Semantic, err)
			}
			loaded, err := Load(dir, roundtrip.Semantic)
			if err != nil {
				t.Fatal(err)
			}
			want := typedb.Incomplete
			if wantComplete {
				want = typedb.Absent
			}
			for _, name := range []string{"UnknownRead", "TestLib.UnknownRead"} {
				if state := loaded.Symbols.Resolve(name, typedb.SymbolValue).State; state != want {
					t.Fatalf("%s absence=%s want %s", name, state, want)
				}
			}
			if mode != "known broken" && loaded.Symbols.Resolve("KnownExternal", typedb.SymbolValue).State != typedb.Resolved {
				t.Fatal("known positive lost after excluding an unknown reference")
			}
		})
	}
}

func TestCapturedInventoryExclusionKeepsReferencePriority(t *testing.T) {
	dir := t.TempDir()
	refmetadata.Write(t, dir, true)
	body := []byte(`{"constants":[{"name":"KnownExternal","library":"SecondLib","value":"2"}]}`)
	if err := os.WriteFile(filepath.Join(dir, "second.generated.json"), body, 0600); err != nil {
		t.Fatal(err)
	}
	manifest, err := typedb.ReadManifest(dir)
	if err != nil {
		t.Fatal(err)
	}
	sum := sha256.Sum256(body)
	manifest.Libraries = append(manifest.Libraries, typedb.ManifestLibrary{Name: "SecondLib", LibID: "{22222222-2222-2222-2222-222222222222}", Major: 1, Output: "second.generated.json", NamespaceCoverage: &typedb.NamespaceCoverage{Types: true, Values: true, Evidence: "synthetic priority test", SHA256: hex.EncodeToString(sum[:])}})
	if err := typedb.WriteManifest(dir, manifest); err != nil {
		t.Fatal(err)
	}
	input := []byte(`{"complete":true,"references":[{"name":"SecondLib","libid":"{22222222-2222-2222-2222-222222222222}","major":1,"minor":0,"lcid":0},{"name":"BrokenReference1","libid":"","major":0,"minor":0,"lcid":0,"broken":true},{"name":"TestLib","libid":"{11111111-1111-1111-1111-111111111111}","major":1,"minor":0,"lcid":0}]}`)
	cfg, warnings, err := ConfigFromInventoryJSON(input)
	if err != nil || cfg.ReferencesComplete || len(warnings) == 0 || len(cfg.References) != 2 || cfg.References[0].Name != "SecondLib" || cfg.References[1].Name != "TestLib" {
		t.Fatalf("priority conversion=%+v warnings=%v err=%v", cfg, warnings, err)
	}
	for _, value := range []string{"2", "1"} {
		loaded, err := Load(dir, cfg)
		if err != nil {
			t.Fatal(err)
		}
		got := loaded.Symbols.Resolve("KnownExternal", typedb.SymbolValue)
		if got.State != typedb.Resolved || got.Constant == nil || got.Constant.Value != value || loaded.Symbols.Resolve("Missing", typedb.SymbolValue).State != typedb.Incomplete {
			t.Fatalf("priority/absence drift: %+v", got)
		}
		cfg.References[0], cfg.References[1] = cfg.References[1], cfg.References[0]
	}
}

func TestCapturedInventoryInvalidAndEmptyInputs(t *testing.T) {
	for _, body := range []string{"", "null", "[]", "{", `{"schema_version":null}`, `{"schema_version":2}`, `{"schema_version":"future"}`} {
		if got, _, err := ConfigFromInventoryJSON([]byte(body)); err == nil || got.ReferencesComplete {
			t.Fatalf("accepted invalid inventory %q: %+v err=%v", body, got, err)
		}
	}
	for _, body := range []string{`{}`, `{"complete":true,"references":[]}`, `{"schema_version":1,"complete":true,"references":[{"name":"BrokenReference1","libid":"","major":0,"minor":0,"lcid":0,"broken":true}]}`} {
		got, warnings, err := ConfigFromInventoryJSON([]byte(body))
		if err != nil || got.ReferencesComplete || len(got.References) != 0 || len(warnings) == 0 {
			t.Fatalf("empty inventory promoted: %+v warnings=%v err=%v", got, warnings, err)
		}
	}
}
