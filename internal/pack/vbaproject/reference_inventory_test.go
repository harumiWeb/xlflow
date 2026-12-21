package vbaproject

import (
	"archive/zip"
	"bytes"
	"encoding/binary"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/pack/ovba"
)

// All new wire data here is authored synthetically, not extracted from Office.
const inventoryTestLIBID = `*\G{ABCDEF01-2345-6789-ABCD-0123456789ab}#FFFF.a#409#Z:\never-open\library.tlb#Synthetic`

func inventoryRecord(id uint16, body []byte) []byte {
	raw := binary.LittleEndian.AppendUint16(nil, id)
	raw = binary.LittleEndian.AppendUint32(raw, uint32(len(body)))
	return append(raw, body...)
}

func sizedInventoryLIBID(libid string, tail int) []byte {
	raw := binary.LittleEndian.AppendUint32(nil, uint32(len(libid)))
	raw = append(raw, []byte(libid)...)
	return append(raw, make([]byte, tail)...)
}

func registeredInventoryBytes(t *testing.T, name, libid string, cp uint16) []byte {
	t.Helper()
	raw, err := ovba.BuildProjectReferences([]ovba.RegisteredReferenceSpec{{Name: name, LibID: libid}}, cp)
	if err != nil {
		t.Fatal(err)
	}
	return raw
}

func TestSavedReferenceWireHexCodePagesAndOrder(t *testing.T) {
	for _, tc := range []struct {
		cp   uint16
		name string
	}{{1252, "Café"}, {932, "参照"}} {
		t.Run(tc.name, func(t *testing.T) {
			first := registeredInventoryBytes(t, tc.name, inventoryTestLIBID, tc.cp)
			second := registeredInventoryBytes(t, "Zero", `*\H{11111111-2222-3333-4444-555555555555}#0.0#0##`, tc.cp)
			p := &Project{Props: ProjectProps{CodePage: tc.cp}, ReferencesRaw: append(first, second...)}
			before := bytes.Clone(p.ReferencesRaw)
			got := p.ReferenceInventory()
			if got.Complete || len(got.References) != 2 {
				t.Fatalf("inventory: %+v", got)
			}
			r := got.References[0]
			if r.Order != 0 || r.Name != tc.name || r.Kind != "REGISTERED" || r.Stored.LibID != "{ABCDEF01-2345-6789-ABCD-0123456789AB}" || *r.Stored.Major != 65535 || *r.Stored.Minor != 10 || *r.Stored.LCID != 1033 || r.Broken != nil || r.Effective != nil {
				t.Fatalf("hex/unknowns: %+v %+v", r, r.Stored)
			}
			zero := got.References[1].Stored
			if zero.Major == nil || *zero.Major != 0 || zero.Minor == nil || *zero.Minor != 0 || zero.LCID == nil || *zero.LCID != 0 {
				t.Fatal("explicit zeros lost")
			}
			body, _ := json.Marshal(got)
			if _, err := DecodeReviewedInventory(body); err != nil {
				t.Fatal(err)
			}
			if !bytes.Equal(before, p.ReferencesRaw) || !bytes.Equal(got.ReferencesRaw, before) {
				t.Fatal("raw bytes mutated")
			}
			got.ReferencesRaw[0] ^= 1
			if !bytes.Equal(before, p.ReferencesRaw) {
				t.Fatal("raw ownership aliases project")
			}
			p.ReferencesRaw = append(bytes.Clone(second), first...)
			if r := p.ReferenceInventory().References[0]; r.Order != 0 || r.Name != "Zero" {
				t.Fatal("order was sorted")
			}
		})
	}
}

func TestSavedReferenceProjectControlAndOriginal(t *testing.T) {
	paths := binary.LittleEndian.AppendUint32(nil, uint32(len(`*\CZ:\missing.xlsm`)))
	paths = append(paths, []byte(`*\CZ:\missing.xlsm`)...)
	paths = binary.LittleEndian.AppendUint32(paths, uint32(len(`*\Cmissing.xlsm`)))
	paths = append(paths, []byte(`*\Cmissing.xlsm`)...)
	paths = binary.LittleEndian.AppendUint32(paths, 0xF1234567)
	paths = binary.LittleEndian.AppendUint16(paths, 0xFFFF)
	project := inventoryRecord(0x000E, paths)
	original := inventoryRecord(0x0033, []byte(inventoryTestLIBID))
	twiddled := inventoryRecord(0x002F, sizedInventoryLIBID(`*\G{00000000-0000-0000-0000-000000000000}#0.0#0##`, 6))
	extendedID := `*\G{99999999-8888-7777-6666-555555555555}#2.0#0#Z:\missing.exd#Synthetic control`
	extendedBody := sizedInventoryLIBID(extendedID, 26)
	guid := [16]byte{0x01, 0xEF, 0xCD, 0xAB, 0x45, 0x23, 0x89, 0x67, 0xAB, 0xCD, 1, 0x23, 0x45, 0x67, 0x89, 0xAB}
	copy(extendedBody[len(extendedBody)-20:], guid[:])
	control := append(bytes.Clone(twiddled), inventoryRecord(0x0030, extendedBody)...)
	for _, withOriginal := range []bool{false, true} {
		raw := bytes.Clone(project)
		if withOriginal {
			raw = append(raw, original...)
		}
		raw = append(raw, control...)
		p := &Project{Props: ProjectProps{CodePage: 1252}, ReferencesRaw: raw}
		got := p.ReferenceInventory()
		if len(got.References) != 2 || got.Complete {
			t.Fatalf("groups: %+v", got)
		}
		pr, cr := got.References[0], got.References[1]
		if pr.Kind != "PROJECT" || pr.Stored != nil || *pr.ProjectMajor != 0xF1234567 || *pr.ProjectMinor != 65535 || pr.ProjectAbsolute != `*\CZ:\missing.xlsm` {
			t.Fatalf("project: %+v", pr)
		}
		if cr.OriginalTypeLib != "{ABCDEF01-2345-6789-ABCD-0123456789AB}" || cr.Stored.LibID == cr.OriginalTypeLib || cr.Twiddled == nil || cr.Effective != nil || (cr.Original != nil) != withOriginal {
			t.Fatalf("control: %+v", cr)
		}
		if withOriginal && (cr.Kind != "ORIGINAL/CONTROL" || cr.Original.LibID != cr.OriginalTypeLib) {
			t.Fatal("original not retained separately")
		}
		body, _ := json.Marshal(got)
		if _, err := DecodeReviewedInventory(body); err != nil {
			t.Fatal(err)
		}
	}
	// Every nonempty truncation of a CONTROL group is incomplete, never accepted.
	for n := 1; n < len(control); n++ {
		p := &Project{Props: ProjectProps{CodePage: 1252}, ReferencesRaw: control[:n]}
		got := p.ReferenceInventory()
		if len(got.References) != 0 || len(got.Warnings) < 2 || !bytes.Equal(got.ReferencesRaw, control[:n]) {
			t.Fatalf("truncated at %d: %+v", n, got)
		}
	}
	for n := 1; n < len(project); n++ {
		if _, err := ovba.ParseProjectReferences(project[:n], 1252); err == nil {
			t.Fatalf("accepted PROJECT truncation %d", n)
		}
	}
}

func TestSavedReferenceMalformedAndReviewTampering(t *testing.T) {
	valid := registeredInventoryBytes(t, "Synthetic", inventoryTestLIBID, 1252)
	duplicate := (&Project{Props: ProjectProps{CodePage: 1252}, ReferencesRaw: append(bytes.Clone(valid), valid...)}).ReferenceInventory()
	if len(duplicate.References) != 2 || duplicate.Complete {
		t.Fatal("duplicate groups must remain visible and ordered")
	}
	for _, raw := range [][]byte{inventoryRecord(0x7FFF, []byte("unsupported")), inventoryRecord(0x0033, []byte(inventoryTestLIBID)), inventoryRecord(0x000D, []byte{255, 255, 255, 255}), inventoryRecord(0x000E, []byte{255, 255, 255, 255}), []byte{13}} {
		p := &Project{Props: ProjectProps{CodePage: 1252}, ReferencesRaw: append(bytes.Clone(valid), raw...)}
		i := p.ReferenceInventory()
		if len(i.References) != 0 || len(i.Warnings) < 2 || !bytes.Equal(i.ReferencesRaw, p.ReferencesRaw) {
			t.Fatal("malformed suffix hidden")
		}
	}
	p := &Project{Props: ProjectProps{CodePage: 1252}, ReferencesRaw: valid}
	base, _ := json.Marshal(p.ReferenceInventory())
	for _, change := range []struct{ old, new string }{{`"complete":false`, `"complete":true`}, {`"major":65535`, `"major":0`}, {`"lcid":1033`, `"lcid":null`}, {`"broken":null`, `"broken":false`}, {`"schema_version":1`, `"schema_version":2`}, {`"code_page":1252`, `"code_page":0`}} {
		body := bytes.Replace(base, []byte(change.old), []byte(change.new), 1)
		if bytes.Equal(base, body) {
			t.Fatal("test replacement missed input")
		}
		if _, err := DecodeReviewedInventory(body); err == nil {
			t.Fatalf("tamper accepted: %s", body)
		}
	}
	for _, body := range [][]byte{nil, []byte(`null`), []byte(`{}`), append(bytes.Clone(base), []byte(` {}`)...)} {
		if _, err := DecodeReviewedInventory(body); err == nil {
			t.Fatal("invalid review accepted")
		}
	}
	// Missing optional REFERENCENAME remains absent, distinct from explicit zero.
	raw := bytes.Clone(valid)
	for range 2 {
		raw = raw[6+int(binary.LittleEndian.Uint32(raw[2:])):]
	}
	p.ReferencesRaw = raw
	if r := p.ReferenceInventory().References[0]; r.Name != "" || r.Stored == nil {
		t.Fatalf("unnamed group: %+v", r)
	}
}

func TestSavedReferenceGeneratedReadbackDoesNotInventLiveInventory(t *testing.T) {
	for _, cp := range []uint16{1252, 932} {
		p, err := NewProject(NewProjectSpec{Name: "Synthetic", CodePage: cp})
		if err != nil {
			t.Fatal(err)
		}
		for _, forms := range []bool{false, true} {
			if forms {
				p, err = EnsureMSFormsReference(p)
				if err != nil {
					t.Fatal(err)
				}
			}
			body, err := Write(p)
			if err != nil {
				t.Fatal(err)
			}
			i, err := ReadReferenceInventory(body)
			if err != nil {
				t.Fatal(err)
			}
			want := 2
			if forms {
				want = 3
			}
			if i.Complete || len(i.References) != want || !bytes.Equal(i.ReferencesRaw, p.ReferencesRaw) {
				t.Fatalf("readback: %+v", i)
			}
			for _, r := range i.References {
				if r.Name == "VBA" || r.Name == "Excel" || r.Effective != nil {
					t.Fatal("invented implicit/effective identity")
				}
				if r.Name == "Office" && (*r.Stored.Major != 2 || *r.Stored.Minor != 0) {
					t.Fatal("wire 2.0 rewritten as observed 2.8")
				}
			}
		}
	}
}

func TestSavedReferenceWorkbookPackageBounds(t *testing.T) {
	p, err := NewProject(NewProjectSpec{Name: "Synthetic", CodePage: 1252})
	if err != nil {
		t.Fatal(err)
	}
	bin, err := Write(p)
	if err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name  string
		parts []string
		body  []byte
		valid bool
	}{
		{"valid", []string{"xl/vbaProject.bin"}, bin, true},
		{"duplicate", []string{"xl/vbaProject.bin", "xl/vbaProject.bin"}, bin, false},
		{"missing", []string{"unrelated.bin"}, bin, false},
		{"case alias", []string{"xl/VbaProject.bin"}, bin, false},
		{"oversized", []string{"xl/vbaProject.bin"}, bytes.Repeat([]byte{0}, MaxSavedProjectBytes+1), false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			var buf bytes.Buffer
			z := zip.NewWriter(&buf)
			for name, body := range map[string]string{
				"xl/workbook.xml":            `<workbook/>`,
				"_rels/.rels":                `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
				"xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>`,
			} {
				w, err := z.Create(name)
				if err != nil {
					t.Fatal(err)
				}
				if _, err := w.Write([]byte(body)); err != nil {
					t.Fatal(err)
				}
			}
			for _, path := range tc.parts {
				w, err := z.Create(path)
				if err != nil {
					t.Fatal(err)
				}
				if _, err := w.Write(tc.body); err != nil {
					t.Fatal(err)
				}
			}
			if err := z.Close(); err != nil {
				t.Fatal(err)
			}
			path := filepath.Join(t.TempDir(), "book.xlsm")
			if err := os.WriteFile(path, buf.Bytes(), 0600); err != nil {
				t.Fatal(err)
			}
			_, err := ReadWorkbookReferenceInventory(path)
			if (err == nil) != tc.valid {
				t.Fatalf("valid=%t error=%v", tc.valid, err)
			}
			if tc.name == "oversized" && !strings.Contains(err.Error(), "67108864") {
				t.Fatal(err)
			}
		})
	}
}
