package cli

import (
	"archive/zip"
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/pack/cfb"
	"github.com/harumiWeb/xlflow/internal/pack/ovba"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
)

func TestSavedReferencesCLIStructuralFailureIsNotEmptyEvidence(t *testing.T) {
	t.Setenv("XLFLOW_WSL", "0")
	root := t.TempDir()
	path := savedReferenceWorkbook(t, root)
	template, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	z, err := zip.NewReader(bytes.NewReader(template), int64(len(template)))
	if err != nil {
		t.Fatal(err)
	}
	project, err := vbaproject.NewProject(vbaproject.NewProjectSpec{Name: "Synthetic", CodePage: 1252})
	if err != nil {
		t.Fatal(err)
	}
	modules, err := ovba.BuildProjectModules(nil, 1252)
	if err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name  string
		plain []byte
		valid bool
	}{
		{"missing-modules", append(bytes.Clone(project.ProjectInfoRaw), project.ReferencesRaw...), false},
		{"codepage-only", []byte{3, 0, 2, 0, 0, 0, 0xE4, 4}, false},
		{"valid-empty", append(bytes.Clone(project.ProjectInfoRaw), modules...), true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			compressed, err := ovba.Compress(tc.plain)
			if err != nil {
				t.Fatal(err)
			}
			w := cfb.NewWriter()
			w.AddStream([]string{"VBA", "dir"}, compressed)
			bin, err := w.Bytes()
			if err != nil {
				t.Fatal(err)
			}
			var book bytes.Buffer
			zw := zip.NewWriter(&book)
			for _, entry := range z.File {
				if entry.Name != "xl/vbaProject.bin" {
					if err := zw.Copy(entry); err != nil {
						t.Fatal(err)
					}
					continue
				}
				part, err := zw.Create(entry.Name)
				if err != nil {
					t.Fatal(err)
				}
				if _, err := part.Write(bin); err != nil {
					t.Fatal(err)
				}
			}
			if err := zw.Close(); err != nil {
				t.Fatal(err)
			}
			dir := t.TempDir()
			bookPath := filepath.Join(dir, "book.xlsm")
			if err := os.WriteFile(bookPath, book.Bytes(), 0600); err != nil {
				t.Fatal(err)
			}
			if err := config.Write(filepath.Join(dir, config.FileName), config.Default()); err != nil {
				t.Fatal(err)
			}
			before, err := os.ReadFile(filepath.Join(dir, config.FileName))
			if err != nil {
				t.Fatal(err)
			}
			assertStructure := func(out string, err error) {
				t.Helper()
				if !tc.valid {
					if err == nil || !strings.Contains(out, "saved_references_invalid") || !strings.Contains(out, "PROJECTMODULES") {
						t.Fatalf("malformed discovery produced empty success: %s %v", out, err)
					}
				} else if err != nil || !strings.Contains(out, `"references_raw": ""`) {
					t.Fatalf("valid empty rejected: %s %v", out, err)
				}
			}
			// Structure is observable through stdout on every OS, independently
			// of whether that OS can safely publish a private review file.
			out, err := savedReferenceCommand(t, dir, "inspect", "references", "--path", bookPath, "--json")
			assertStructure(out, err)
			out, err = savedReferenceCommand(t, dir, "inspect", "references", "--path", bookPath, "--out", "review.json", "--json")
			unsupported := checkReferenceFileWrites() != nil
			if unsupported {
				if err == nil || !strings.Contains(out, "saved_references_output_unsupported") || !strings.Contains(out, "stdout") {
					t.Fatalf("unsupported export did not retain its exact boundary: %s %v", out, err)
				}
			} else {
				assertStructure(out, err)
			}
			if unsupported || !tc.valid {
				if _, err := os.Lstat(filepath.Join(dir, "review.json")); !os.IsNotExist(err) {
					t.Fatal("rejected export published review evidence")
				}
			}
			if tc.valid {
				out, err = savedReferenceCommand(t, dir, "type", "db", "apply-references", "--inventory", "review.json", "--json")
				if unsupported {
					if err == nil || !strings.Contains(out, "saved_references_apply_unsupported") {
						t.Fatalf("unsupported apply did not retain its exact boundary: %s %v", out, err)
					}
				} else if err == nil || !strings.Contains(out, "no usable exact registered references") {
					t.Fatalf("empty inventory applied: %s %v", out, err)
				}
			}
			if matches, err := filepath.Glob(filepath.Join(dir, ".xlflow-references-*.tmp")); err != nil || len(matches) != 0 {
				t.Fatal("rejected operation created a config sibling")
			}
			after, err := os.ReadFile(filepath.Join(dir, config.FileName))
			if err != nil {
				t.Fatal(err)
			}
			if !bytes.Equal(before, after) {
				t.Fatal("structural/empty input changed authored config")
			}
			unchanged, err := os.ReadFile(bookPath)
			if err != nil {
				t.Fatal(err)
			}
			if !bytes.Equal(unchanged, book.Bytes()) {
				t.Fatal("input workbook bytes changed")
			}
		})
	}
}
