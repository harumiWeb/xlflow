package vbaproject

import (
	"archive/zip"
	"bytes"
	"os"
	"path/filepath"
	"testing"
)

func TestSavedReferenceSelectedWorkbookPartPresence(t *testing.T) {
	p, err := NewProject(NewProjectSpec{Name: "Synthetic", CodePage: 1252})
	if err != nil {
		t.Fatal(err)
	}
	bin, err := Write(p)
	if err != nil {
		t.Fatal(err)
	}
	for _, copies := range []int{0, 1, 2} {
		var buf bytes.Buffer
		z := zip.NewWriter(&buf)
		for name, body := range map[string][]byte{
			"_rels/.rels":                []byte(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
			"xl/_rels/workbook.xml.rels": []byte(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>`),
			"xl/vbaProject.bin":          bin,
		} {
			w, err := z.Create(name)
			if err != nil {
				t.Fatal(err)
			}
			if _, err := w.Write(body); err != nil {
				t.Fatal(err)
			}
		}
		for range copies {
			w, err := z.Create("xl/workbook.xml")
			if err != nil {
				t.Fatal(err)
			}
			if _, err := w.Write([]byte(`<workbook/>`)); err != nil {
				t.Fatal(err)
			}
		}
		if err := z.Close(); err != nil {
			t.Fatal(err)
		}
		path := filepath.Join(t.TempDir(), "synthetic.xlsm")
		if err := os.WriteFile(path, buf.Bytes(), 0600); err != nil {
			t.Fatal(err)
		}
		inventory, err := ReadWorkbookReferenceInventory(path)
		if copies != 1 {
			if err == nil {
				t.Errorf("accepted %d selected workbook parts", copies)
			}
		} else if err != nil || !bytes.Equal(inventory.ReferencesRaw, p.ReferencesRaw) {
			t.Fatalf("normal package/raw changed: %+v %v", inventory, err)
		}
	}
}
