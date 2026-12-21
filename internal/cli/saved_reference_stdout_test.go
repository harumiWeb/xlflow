package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/pack/cfb"
	"github.com/harumiWeb/xlflow/internal/pack/ovba"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
)

func TestSavedReferencesJSONRetainsUnknownOnlyEvidence(t *testing.T) {
	t.Setenv("XLFLOW_WSL", "0")
	project, err := vbaproject.NewProject(vbaproject.NewProjectSpec{Name: "Synthetic", CodePage: 1252})
	if err != nil {
		t.Fatal(err)
	}
	modules, err := ovba.BuildProjectModules(nil, 1252)
	if err != nil {
		t.Fatal(err)
	}
	for _, raw := range [][]byte{nil, {0xff, 0x7f, 3, 0, 0, 0, 'x', 'y', 'z'}} {
		dir := t.TempDir()
		plain := append(append(bytes.Clone(project.ProjectInfoRaw), raw...), modules...)
		compressed, err := ovba.Compress(plain)
		if err != nil {
			t.Fatal(err)
		}
		writer := cfb.NewWriter()
		writer.AddStream([]string{"VBA", "dir"}, compressed)
		bin, err := writer.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		book := buildPackWorkbookFixtureWithEntries(t, bin, map[string][]byte{
			"_rels/.rels":                []byte(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
			"xl/_rels/workbook.xml.rels": []byte(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>`),
		})
		path := filepath.Join(dir, "synthetic.xlsm")
		if err := os.WriteFile(path, book, 0600); err != nil {
			t.Fatal(err)
		}
		text, err := savedReferenceCommand(t, dir, "inspect", "references", "--path", path)
		if err != nil {
			t.Fatal(err)
		}
		body, err := savedReferenceCommand(t, dir, "inspect", "references", "--path", path, "--json")
		if err != nil {
			t.Fatal(err)
		}
		var envelope struct {
			Inspect struct {
				Inventory vbaproject.SavedReferenceInventory `json:"inventory"`
			} `json:"inspect"`
		}
		if err := json.Unmarshal([]byte(body), &envelope); err != nil {
			t.Fatal(err)
		}
		inventory := envelope.Inspect.Inventory
		if inventory.Complete || len(inventory.References) != 0 || !bytes.Equal(inventory.ReferencesRaw, raw) {
			t.Fatal("JSON lost evidence", body)
		}
		if !strings.Contains(text, "saved references: 0") || strings.Contains(text, "references_raw") {
			t.Fatal("text summary contract changed", text)
		}
		if len(raw) > 0 && (len(inventory.Warnings) < 2 || !strings.Contains(strings.Join(inventory.Warnings, " "), "unsupported")) {
			t.Fatal("JSON lost unknown warning", body)
		}
		t.Logf("raw=%x text=%q json=%s", raw, text, body)
		if after, err := os.ReadFile(path); err != nil || !bytes.Equal(after, book) {
			t.Fatal("stdout changed workbook", err)
		}
	}
}
