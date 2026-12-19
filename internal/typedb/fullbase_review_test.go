package typedb

import (
	"os"
	"path/filepath"
	"runtime"
	"testing"
)

func TestFullbaseGeneratedTypeOwnsBareAndQualifiedSpellings(t *testing.T) {
	dir := t.TempDir()
	ref := PortableReferences()[1]
	writeProjectMetadata(t, dir, ref, `{"types":[{"name":"Range","library":"Excel","kind":"generated-marker"}]}`, nil)
	got, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"Range", "Excel.Range"} {
		r := got.Symbols.Resolve(name, SymbolType)
		if r.Type == nil || r.Type.Kind != "generated-marker" {
			t.Errorf("generated priority lost for %s: %+v", name, r)
		}
	}
}

func TestFullbaseGlobalMemberEnumerationCannotFollowAnotherTypeAlias(t *testing.T) {
	dir := t.TempDir()
	ref := PortableReferences()[0]
	writeProjectMetadata(t, dir, ref, `{"types":[{"name":"VBA.Custom","library":"VBA","aliases":["VBA.Global"],"methods":[{"name":"InstanceOnly"}]}]}`, nil)
	got, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}})
	if err != nil {
		t.Fatal(err)
	}
	if got.Symbols.Resolve("InstanceOnly", SymbolValue).State == Resolved {
		t.Error("instance member leaked globally")
	}
	if got.Symbols.Resolve("Abs", SymbolValue).State != Resolved {
		t.Error("canonical global member lost")
	}
}

func TestFullbaseDeleteOnlyPayloadPermissionDoesNotBlockCoordinatedClean(t *testing.T) {
	if runtime.GOOS == "windows" || os.Geteuid() == 0 {
		t.Skip("POSIX non-root permission control")
	}
	dir := t.TempDir()
	m := writeSnapshot(t, dir, snapshotInventory(`"major":1,"minor":0,"lcid":0`))
	payload := filepath.Join(dir, m.ReferenceInventory.Output)
	if err := os.Chmod(payload, 0); err != nil {
		t.Fatal(err)
	}
	defer func() { _ = os.Chmod(payload, 0600) }()
	if _, err := Clean(dir); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Stat(dir); !os.IsNotExist(err) {
		t.Fatal("cache not removed")
	}
}
