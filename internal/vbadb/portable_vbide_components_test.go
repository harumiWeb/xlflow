package vbadb_test

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func TestVBIDEComponentsBoundedProjectionAndPriorPreservation(t *testing.T) {
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		t.Fatal(err)
	}
	collection, ok := db.ResolveType("VBComponents")
	if !ok || collection.Name != "VBIDE.VBComponents" || collection.Kind != "collection" || !collection.Collection || collection.DefaultMember != "" || collection.ElementType != "" || collection.Source != "xlflow" || collection.Confidence != "curated" {
		t.Fatalf("unsupported collection assertions: %+v", collection)
	}
	for _, tt := range []struct {
		receiver, name, result string
		args                   int
		readOnly               bool
	}{
		{"VBIDE.VBComponents", "Import", "VBIDE.VBComponent", 1, false},
		{"VBIDE.VBComponents", "Count", "Long", 0, true},
		{"VBIDE.VBComponent", "Export", "", 1, false},
		{"VBIDE.VBProject", "VBComponents", "VBIDE.VBComponents", 0, false},
	} {
		m, found := db.ResolveMember(tt.receiver, tt.name)
		if !found || m.ReturnType != tt.result || len(m.Parameters) != tt.args || m.ReadOnly != tt.readOnly || m.WriteOnly || m.Default {
			t.Errorf("%s.%s: %+v", tt.receiver, tt.name, m)
		}
		if tt.args == 1 && !reflect.DeepEqual(m.Parameters, []vbadb.ParamInfo{{Name: "filename", Type: "String"}}) {
			t.Errorf("required filename contract: %+v", m)
		}
	}
	for _, name := range []string{"Item", "_NewEnum", "GetEnumerator", "Add", "Remove"} {
		if _, found := db.ResolveMember("VBIDE.VBComponents", name); found {
			t.Errorf("excluded member imported: %s", name)
		}
	}
	prior := vbadb.New()
	files, err := filepath.Glob("builtin/*.json")
	if err != nil {
		t.Fatal(err)
	}
	for _, path := range files {
		if filepath.Base(path) == "zz-portable-vbide-components.json" {
			continue
		}
		body, readErr := os.ReadFile(path)
		if readErr != nil {
			t.Fatal(readErr)
		}
		if err := prior.MergeJSON(body); err != nil {
			t.Fatal(err)
		}
	}
	for _, typ := range prior.Types {
		got, found := db.ResolveType(typ.Name)
		if !found {
			t.Fatalf("prior type missing: %s", typ.Name)
		}
		if typ.Name == "VBIDE.VBProject" {
			for i, member := range got.Properties {
				if member.Name == "VBComponents" {
					got.Properties = append([]vbadb.MemberInfo(nil), got.Properties...)
					got.Properties[i].ReturnType = "Object"
				}
			}
		}
		if typ.Name == "VBIDE.VBComponent" {
			var retained []vbadb.MemberInfo
			for _, m := range got.Methods {
				if m.Name != "Export" {
					retained = append(retained, m)
				}
			}
			got.Methods = retained
		}
		// Overlay merging can normalize omitted nil slices to empty slices;
		// compare the catalog fields, whose omitempty contract treats them alike.
		beforeJSON, beforeErr := json.Marshal(typ)
		afterJSON, afterErr := json.Marshal(got)
		if beforeErr != nil || afterErr != nil || !bytes.Equal(beforeJSON, afterJSON) {
			t.Errorf("unapproved prior type delta: %s\nbefore=%+v\nafter=%+v", typ.Name, typ, got)
		}
	}
	if !reflect.DeepEqual(prior.AllConstantsList(), db.AllConstantsList()) || !reflect.DeepEqual(prior.ProgIDs, db.ProgIDs) {
		t.Fatal("unrelated constants/ProgIDs changed")
	}
	body, err := os.ReadFile("builtin/portable-vbide-components-provenance.json")
	if err != nil {
		t.Fatal(err)
	}
	var provenance struct {
		Delta struct {
			Before vbadb.MemberInfo `json:"before"`
			After  vbadb.MemberInfo `json:"after"`
		} `json:"legacy_getter_delta"`
	}
	if err := json.Unmarshal(body, &provenance); err != nil {
		t.Fatal(err)
	}
	if provenance.Delta.Before.ReturnType != "Object" || provenance.Delta.After.ReturnType != "VBIDE.VBComponents" {
		t.Fatal("precision delta not recorded")
	}
	provenance.Delta.After.ReturnType = "Object"
	if !reflect.DeepEqual(provenance.Delta.Before, provenance.Delta.After) {
		t.Fatal("legacy parameter/flag/summary changed outside ReturnType")
	}
}
