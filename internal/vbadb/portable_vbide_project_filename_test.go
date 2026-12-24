package vbadb

import (
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"
)

func TestVBIDEProjectFileNameOverlayPreservesPriorProject(t *testing.T) {
	before, err := LoadFiles()
	if err != nil {
		t.Fatal(err)
	}
	files, err := os.ReadDir("builtin")
	if err != nil {
		t.Fatal(err)
	}
	for _, file := range files {
		if strings.HasSuffix(file.Name(), ".json") && !strings.Contains(file.Name(), "provenance") && !strings.Contains(file.Name(), "vbide-project-filename") {
			body, err := os.ReadFile(filepath.Join("builtin", file.Name()))
			if err != nil {
				t.Fatal(err)
			}
			if err = before.MergeJSON(body); err != nil {
				t.Fatal(err)
			}
		}
	}
	previous, ok := before.ResolveType("VBIDE.VBProject")
	if !ok {
		t.Fatal("prior project missing")
	}
	after, err := LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	current, ok := after.ResolveType("VBIDE.VBProject")
	if !ok {
		t.Fatal("project missing")
	}
	member, ok := after.ResolveMember("VBIDE.VBProject", "FileName")
	if !ok || member.ReturnType != "String" || !member.ReadOnly || len(member.Parameters) != 0 {
		t.Fatalf("FileName %+v", member)
	}
	kept := make([]MemberInfo, 0, len(current.Properties)-1)
	for _, m := range current.Properties {
		if !strings.EqualFold(m.Name, "FileName") {
			kept = append(kept, m)
		}
	}
	current.Properties = kept
	if !reflect.DeepEqual(previous, current) {
		t.Fatalf("prior project fields changed\nbefore%+v\nafter%+v", previous, current)
	}
	body, err := os.ReadFile("builtin/zz-portable-vbide-project-filename.json")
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
