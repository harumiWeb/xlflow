package vbadb_test

import (
	"encoding/json"
	"os"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestTier3CodeModuleReviewedMembersAndLegacyPreservation(t *testing.T) {
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	for _, tt := range []struct {
		name, result string
		args         int
		readOnly     bool
	}{
		{"AddFromFile", "", 1, false}, {"CreateEventProc", "Long", 2, false},
		{"DeleteLines", "", 2, false}, {"InsertLines", "", 2, false}, {"ReplaceLine", "", 2, false},
		{"CountOfDeclarationLines", "Long", 0, true}, {"CountOfLines", "Long", 0, true}, {"Lines", "String", 2, false},
	} {
		m, ok := db.ResolveMember("CodeModule", tt.name)
		if !ok || m.ReturnType != tt.result || len(m.Parameters) != tt.args || m.ReadOnly != tt.readOnly || m.WriteOnly {
			t.Errorf("%s: %+v", tt.name, m)
		}
	}
	deletion, _ := db.ResolveMember("VBIDE.CodeModule", "DeleteLines")
	if deletion.Parameters[0].Optional || !deletion.Parameters[1].Optional {
		t.Fatal("optional count contract lost")
	}
	typ, _ := db.ResolveType("CodeModule")
	if typ.Confidence != "curated" || typ.Source != "xlflow" || typ.DefaultMember != "" || typ.Collection {
		t.Fatalf("unsupported applicability/default assertions: %+v", typ)
	}
	legacy := vbadb.New()
	body, err := os.ReadFile("builtin/common-com.json")
	if err != nil {
		t.Fatal(err)
	}
	if err = legacy.MergeJSON(body); err != nil {
		t.Fatal(err)
	}
	for _, oldType := range legacy.Types {
		for _, member := range oldType.Members() {
			if oldType.Name == "VBIDE.CodeModule" && (member.Name == "DeleteLines" || member.Name == "InsertLines") {
				continue
			}
			got, ok := db.ResolveMember(oldType.Name, member.Name)
			// B1 intentionally refines this getter; every other field is retained.
			if oldType.Name == "VBIDE.VBProject" && member.Name == "VBComponents" {
				if got.ReturnType != "VBIDE.VBComponents" {
					t.Errorf("B1 getter precision missing: %+v", got)
				}
				got.ReturnType = member.ReturnType
			}
			if !ok || !reflect.DeepEqual(member, got) {
				t.Errorf("legacy member changed: %s.%s", oldType.Name, member.Name)
			}
		}
	}
	var payload struct {
		Types []vbadb.TypeInfo `json:"types"`
	}
	body, err = os.ReadFile("builtin/zz-portable-tier3.json")
	if err != nil {
		t.Fatal(err)
	}
	if err = json.Unmarshal(body, &payload); err != nil {
		t.Fatal(err)
	}
	if len(payload.Types) != 1 || len(payload.Types[0].Members()) != 8 {
		t.Fatal("bounded allowlist changed")
	}
	for _, name := range []string{"ProcOfLine", "ProcStartLine", "Dispose", "GetEnumerator"} {
		if _, ok := db.ResolveMember("CodeModule", name); ok {
			t.Errorf("excluded member imported: %s", name)
		}
	}
}
