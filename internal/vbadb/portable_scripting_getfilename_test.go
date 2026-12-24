package vbadb

import (
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"
)

func TestScriptingGetFileNameOverlayPreservesPriorFSO(t *testing.T) {
	before, err := LoadFiles()
	if err != nil {
		t.Fatal(err)
	}
	files, err := os.ReadDir("builtin")
	if err != nil {
		t.Fatal(err)
	}
	for _, file := range files {
		if strings.HasSuffix(file.Name(), ".json") && !strings.Contains(file.Name(), "provenance") && !strings.Contains(file.Name(), "scripting-getfilename") {
			body, err := os.ReadFile(filepath.Join("builtin", file.Name()))
			if err != nil {
				t.Fatal(err)
			}
			if err = before.MergeJSON(body); err != nil {
				t.Fatal(err)
			}
		}
	}
	previous, ok := before.ResolveType("Scripting.FileSystemObject")
	if !ok {
		t.Fatal("prior project missing")
	}
	after, err := LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	current, ok := after.ResolveType("Scripting.FileSystemObject")
	if !ok {
		t.Fatal("project missing")
	}
	member, ok := after.ResolveMember("Scripting.FileSystemObject", "GetFileName")
	if !ok || member.ReturnType != "String" || len(member.Parameters) != 1 || member.Parameters[0].Type != "Variant" || member.Parameters[0].Optional {
		t.Fatalf("GetFileName %+v", member)
	}
	kept := make([]MemberInfo, 0, len(current.Methods)-1)
	for _, m := range current.Methods {
		if !strings.EqualFold(m.Name, "GetFileName") {
			kept = append(kept, m)
		}
	}
	current.Methods = kept
	if !reflect.DeepEqual(previous, current) {
		t.Fatalf("prior project fields changed\nbefore%+v\nafter%+v", previous, current)
	}
	body, err := os.ReadFile("builtin/zz-portable-scripting-getfilename.json")
	if err != nil {
		t.Fatal(err)
	}
	var raw struct {
		Types     []json.RawMessage `json:"types"`
		Constants []json.RawMessage `json:"constants"`
	}
	if err = json.Unmarshal(body, &raw); err != nil {
		t.Fatal(err)
	}
	if len(raw.Types) != 1 || len(raw.Constants) != 0 {
		t.Fatal("scope widened")
	}
}
