package vbaproject

import (
	"archive/zip"
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestSavedReferenceRequiresSelectedConventionalRoot(t *testing.T) {
	p, err := NewProject(NewProjectSpec{Name: "Synthetic", CodePage: 1252})
	if err != nil {
		t.Fatal(err)
	}
	bin, err := Write(p)
	if err != nil {
		t.Fatal(err)
	}
	const ns = `http://schemas.openxmlformats.org/package/2006/relationships`
	const root = `<Relationships xmlns="` + ns + `"><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`
	const workbook = `<Relationships xmlns="` + ns + `"><Relationship Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>`
	for _, tc := range []struct {
		name, root, workbook string
		duplicate            bool
		valid                bool
	}{
		{"positive", root, workbook, false, true},
		{"alternate root", strings.Replace(root, "xl/workbook.xml", "other/workbook.xml", 1), workbook, false, false},
		{"alternate project", root, strings.Replace(workbook, "Target=\"vbaProject.bin\"", "Target=\"other.bin\"", 1), false, false},
		{"external project", root, strings.Replace(workbook, "Target=", "TargetMode=\"External\" Target=", 1), false, false},
		{"external root", strings.Replace(root, "Target=", "TargetMode=\"External\" Target=", 1), workbook, false, false},
		{"duplicate root part", root, workbook, true, false},
		{"missing root", "", workbook, false, false},
		{"missing VBA relationship", root, `<Relationships xmlns="` + ns + `"/>`, false, false},
		{"multiple VBA relationships", root, strings.Replace(workbook, "</Relationships>", strings.TrimPrefix(workbook, `<Relationships xmlns="`+ns+`">`), 1), false, false},
		{"foreign namespace", root, strings.ReplaceAll(workbook, ns, "urn:unsupported"), false, false},
		{"malformed XML", root, "<Relationships", false, false},
		{"oversized rels", strings.Repeat(" ", (1<<20)+1), workbook, false, false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			var buf bytes.Buffer
			z := zip.NewWriter(&buf)
			for _, part := range []struct {
				name string
				body []byte
			}{{"_rels/.rels", []byte(tc.root)}, {"xl/_rels/workbook.xml.rels", []byte(tc.workbook)}, {"xl/workbook.xml", []byte(`<workbook/>`)}, {"xl/vbaProject.bin", bin}} {
				if len(part.body) == 0 {
					continue
				}
				w, err := z.Create(part.name)
				if err != nil {
					t.Fatal(err)
				}
				if _, err := w.Write(part.body); err != nil {
					t.Fatal(err)
				}
			}
			if tc.duplicate {
				w, err := z.Create("_rels/.rels")
				if err != nil {
					t.Fatal(err)
				}
				if _, err := w.Write([]byte(root)); err != nil {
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
			_, err := ReadWorkbookReferenceInventory(path)
			if (err == nil) != tc.valid {
				t.Fatalf("valid=%t err=%v", tc.valid, err)
			}
		})
	}
}
