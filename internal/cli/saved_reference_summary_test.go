package cli

import (
	"bytes"
	"encoding/base64"
	"encoding/binary"
	"encoding/hex"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/pack/cfb"
	"github.com/harumiWeb/xlflow/internal/pack/ovba"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
)

const referenceSummarySentinel = "PRIVATE_REFERENCE_SENTINEL"

func referenceSummaryRaw(t *testing.T, kind string) []byte {
	t.Helper()
	registered, err := ovba.BuildProjectReferences([]ovba.RegisteredReferenceSpec{{Name: referenceSummarySentinel,
		LibID: `*\G{ABCDEF01-2345-6789-ABCD-0123456789AB}#2.0#0#Z:\PRIVATE_REFERENCE_SENTINEL\library.tlb#PRIVATE_REFERENCE_SENTINEL`}}, 1252)
	if err != nil {
		t.Fatal(err)
	}
	record := func(id uint16, body []byte) []byte {
		value := binary.LittleEndian.AppendUint16(nil, id)
		value = binary.LittleEndian.AppendUint32(value, uint32(len(body)))
		return append(value, body...)
	}
	switch kind {
	case "decoded":
		abs, rel := `*\CZ:\PRIVATE_REFERENCE_SENTINEL\Project.xlsm`, `*\CPRIVATE_REFERENCE_SENTINEL.xlsm`
		body := binary.LittleEndian.AppendUint32(nil, uint32(len(abs)))
		body = append(body, abs...)
		body = binary.LittleEndian.AppendUint32(body, uint32(len(rel)))
		body = append(body, rel...)
		body = binary.LittleEndian.AppendUint32(body, 1)
		body = binary.LittleEndian.AppendUint16(body, 0)
		return append(registered, record(0x000E, body)...)
	case "duplicate":
		return append(bytes.Clone(registered), registered...)
	case "unknown":
		return record(0x7fff, []byte(referenceSummarySentinel))
	case "empty":
		return nil
	default:
		t.Fatal(kind)
		return nil
	}
}

func referenceSummaryWorkbook(t *testing.T, root, kind string) (string, vbaproject.SavedReferenceInventory) {
	t.Helper()
	project, err := vbaproject.NewProject(vbaproject.NewProjectSpec{Name: "Synthetic", CodePage: 1252})
	if err != nil {
		t.Fatal(err)
	}
	modules, err := ovba.BuildProjectModules(nil, 1252)
	if err != nil {
		t.Fatal(err)
	}
	raw := referenceSummaryRaw(t, kind)
	plain := append(append(bytes.Clone(project.ProjectInfoRaw), raw...), modules...)
	compressed, err := ovba.Compress(plain)
	if err != nil {
		t.Fatal(err)
	}
	w := cfb.NewWriter()
	w.AddStream([]string{"VBA", "dir"}, compressed)
	bin, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	book := buildPackWorkbookFixtureWithEntries(t, bin, map[string][]byte{
		"_rels/.rels":                []byte(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
		"xl/_rels/workbook.xml.rels": []byte(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>`),
	})
	path := filepath.Join(root, kind+".xlsm")
	if err := os.WriteFile(path, book, 0600); err != nil {
		t.Fatal(err)
	}
	inventory, err := vbaproject.ReadWorkbookReferenceInventory(path)
	if err != nil {
		t.Fatal(err)
	}
	return path, inventory
}

func TestSavedReferencesSummaryRequiresExplicitEvidence(t *testing.T) {
	t.Setenv("XLFLOW_WSL", "0")
	for _, kind := range []string{"decoded", "duplicate", "unknown", "empty"} {
		t.Run(kind, func(t *testing.T) {
			root := t.TempDir()
			path, want := referenceSummaryWorkbook(t, root, kind)
			original, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}
			for _, detail := range []string{"text", "json", "format-json"} {
				for _, export := range []bool{false, true} {
					t.Run(detail+"/export="+map[bool]string{false: "false", true: "true"}[export], func(t *testing.T) {
						var stdout, stderr bytes.Buffer
						a := &app{cwd: root, stdout: &stdout, stderr: &stderr}
						cmd := a.rootCommand()
						args := []string{"inspect", "references", "--path", path}
						switch detail {
						case "json":
							args = append(args, "--json")
						case "format-json":
							args = append(args, "--format", "json")
						}
						review := filepath.Join(root, referenceSummarySentinel+"-"+detail+".json")
						if export {
							args = append(args, "--out", review)
						}
						cmd.SetArgs(args)
						err := cmd.ExecuteContext(t.Context())
						if export && checkReferenceFileWrites() != nil {
							if err == nil || !strings.Contains(stdout.String(), "saved_references_output_unsupported") {
								t.Fatal("OS refusal changed", err, stdout.String())
							}
							if _, err := os.Lstat(review); !os.IsNotExist(err) {
								t.Fatal("unsupported export created file")
							}
							return
						}
						if err != nil || stderr.Len() != 0 {
							t.Fatal(err, stdout.String(), stderr.String())
						}
						checkInventory := func(got vbaproject.SavedReferenceInventory) {
							t.Helper()
							a, _ := json.Marshal(got)
							b, _ := json.Marshal(want)
							if !bytes.Equal(a, b) || got.Complete {
								t.Fatal("full inventory/unknown evidence changed")
							}
							if _, err := vbaproject.DecodeReviewedInventory(a); err != nil {
								t.Fatal(err)
							}
						}
						if detail == "text" {
							for _, forbidden := range []string{referenceSummarySentinel, "ABCDEF01", `"raw"`, "Z:", "Semantic TOML preview"} {
								if strings.Contains(stdout.String()+stderr.String(), forbidden) {
									t.Fatalf("default status leaked %q: %s", forbidden, stdout.String())
								}
							}
							rawSpans := [][]byte{want.ReferencesRaw}
							for _, ref := range want.References {
								rawSpans = append(rawSpans, ref.Raw)
							}
							for _, raw := range rawSpans {
								if len(raw) > 0 && (strings.Contains(stdout.String(), base64.StdEncoding.EncodeToString(raw)) || strings.Contains(stdout.String(), hex.EncodeToString(raw))) {
									t.Fatal("default status leaked encoded reference bytes")
								}
							}
							if !strings.Contains(stdout.String(), "saved references:") || !strings.Contains(stdout.String(), "incomplete") || !strings.Contains(stdout.String(), "--json") {
								t.Fatal("missing safe summary/detail hint", stdout.String())
							}
						} else {
							var env struct {
								Inspect struct {
									Inventory vbaproject.SavedReferenceInventory `json:"inventory"`
									Preview   string                             `json:"semantic_toml"`
								} `json:"inspect"`
							}
							if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
								t.Fatal(err, stdout.String())
							}
							checkInventory(env.Inspect.Inventory)
							if kind == "decoded" && !strings.Contains(env.Inspect.Preview, referenceSummarySentinel) {
								t.Fatal("explicit preview lost name")
							}
							if kind == "duplicate" && (!strings.Contains(stdout.String(), referenceSummarySentinel) || !strings.Contains(stdout.String(), "semantic preview unavailable")) {
								t.Fatal("explicit JSON lost duplicate warning")
							}
						}
						if export {
							body, err := os.ReadFile(review)
							if err != nil {
								t.Fatal(err)
							}
							got, err := vbaproject.DecodeReviewedInventory(body)
							if err != nil {
								t.Fatal(err)
							}
							checkInventory(got)
						}
					})
				}
			}
			if after, err := os.ReadFile(path); err != nil || !bytes.Equal(original, after) {
				t.Fatal("inspection changed workbook", err)
			}
		})
	}
}
