// Package refmetadata builds synthetic exhaustive namespaces for tests.
// These fixtures are not harvested Office metadata or VBE coverage evidence.
package refmetadata

import (
	"crypto/sha256"
	"encoding/hex"
	"os"
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
)

func Write(t testing.TB, dir string, covered bool) config.SemanticConfig {
	t.Helper()
	const name = "TestLib"
	const id = "{11111111-1111-1111-1111-111111111111}"
	body := []byte(`{"types":[{"name":"TestLib.Widget","library":"TestLib"},{"name":"TestLib.Global","library":"TestLib","global_namespace":true,"properties":[{"name":"Debug","return_type":"Object"}]}],"constants":[{"name":"KnownExternal","library":"TestLib","value":"1"},{"name":"vbCrLf","library":"TestLib","value":"0"},{"name":"xlUp","library":"TestLib","value":"-4162"},{"name":"fmShowDropButtonWhenAlways","library":"TestLib","value":"2"}]}`)
	if err := os.MkdirAll(dir, 0700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "test.generated.json"), body, 0600); err != nil {
		t.Fatal(err)
	}
	sum := sha256.Sum256(body)
	coverage := &typedb.NamespaceCoverage{Types: covered, Values: covered, Evidence: "synthetic:test-only-reference-namespace", SHA256: hex.EncodeToString(sum[:])}
	if err := typedb.WriteManifest(dir, typedb.Manifest{Libraries: []typedb.ManifestLibrary{{Name: name, LibID: id, Major: 1, Minor: 0, Output: "test.generated.json", NamespaceCoverage: coverage}}}); err != nil {
		t.Fatal(err)
	}
	return config.SemanticConfig{ReferencesComplete: true, References: []config.SemanticReference{{Name: name, LibID: id, Major: 1}}}
}
