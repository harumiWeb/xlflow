package vbaproject

import (
	"bytes"
	"fmt"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/pack/cfb"
	"github.com/harumiWeb/xlflow/internal/pack/ovba"
)

func TestSavedReferenceRequiresProjectModulesBoundary(t *testing.T) {
	for _, cp := range []uint16{1252, 932} {
		p, err := NewProject(NewProjectSpec{Name: "Synthetic", CodePage: cp})
		if err != nil {
			t.Fatal(err)
		}
		modules, err := ovba.BuildProjectModules(nil, cp)
		if err != nil {
			t.Fatal(err)
		}
		prefix := append(bytes.Clone(p.ProjectInfoRaw), p.ReferencesRaw...)
		unknownRaw := append(bytes.Clone(p.ReferencesRaw), inventoryRecord(0x7FFF, []byte("unsupported"))...)
		unknownPrefix := append(inventoryRecord(0x7FFF, []byte("unsupported")), p.ReferencesRaw...)
		for _, tc := range []struct {
			name  string
			plain []byte
			valid bool
			count int
			raw   []byte
		}{
			{"registered", append(bytes.Clone(prefix), modules...), true, 2, p.ReferencesRaw},
			{"missing PROJECTMODULES", prefix, false, 0, nil},
			{"codepage only", inventoryRecord(3, []byte{byte(cp), byte(cp >> 8)}), false, 0, nil},
			{"valid empty inventory", append(bytes.Clone(p.ProjectInfoRaw), modules...), true, 0, nil},
			{"unsupported group keeps raw", append(append(bytes.Clone(p.ProjectInfoRaw), unknownRaw...), modules...), true, 0, unknownRaw},
			{"unsupported prefix keeps raw", append(append(bytes.Clone(p.ProjectInfoRaw), unknownPrefix...), modules...), true, 0, unknownPrefix},
			{"unsupported only keeps raw", append(append(bytes.Clone(p.ProjectInfoRaw), inventoryRecord(0x7FFF, []byte("unsupported"))...), modules...), true, 0, inventoryRecord(0x7FFF, []byte("unsupported"))},
		} {
			t.Run(fmt.Sprintf("%s/%d", tc.name, cp), func(t *testing.T) {
				before := bytes.Clone(tc.plain)
				// Preserve the shared parser's partial-metadata acceptance policy.
				di, err := ovba.ParseDir(tc.plain)
				if err != nil || di.HasProjectModules != tc.valid {
					t.Fatalf("general parser policy changed: %+v %v", di, err)
				}
				compressed, err := ovba.Compress(tc.plain)
				if err != nil {
					t.Fatal(err)
				}
				w := cfb.NewWriter()
				w.AddStream([]string{"VBA", "dir"}, compressed)
				body, err := w.Bytes()
				if err != nil {
					t.Fatal(err)
				}
				got, err := ReadReferenceInventory(body)
				if !tc.valid {
					if err == nil || !strings.Contains(err.Error(), "PROJECTMODULES") {
						t.Fatalf("structural input accepted as empty inventory: %+v, err=%v", got, err)
					}
				} else if err != nil || got.Complete || len(got.References) != tc.count || !bytes.Equal(got.ReferencesRaw, tc.raw) {
					t.Fatalf("valid inventory/raw changed: %+v, err=%v", got, err)
				}
				if !bytes.Equal(tc.plain, before) {
					t.Fatal("input dir bytes modified")
				}
				if tc.valid && tc.count == 0 && len(tc.raw) > 0 && len(got.Warnings) < 2 {
					t.Fatal("unsupported group was mistaken for a known empty inventory")
				}
			})
		}
	}
}
