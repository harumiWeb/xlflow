package excel

import (
	"archive/zip"
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"reflect"
	"strconv"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	excelbridge "github.com/harumiWeb/xlflow/internal/excel/bridge"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/pack"
	"github.com/harumiWeb/xlflow/internal/sourceinventory"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

// These are bridge-request/compiler tests, not Excel format-validation tests.
// The opaque package entries deliberately include binary payloads so compiling
// a form must not rewrite the workbook type or any unrelated package content.
func TestCanonicalCompilerPreservesWorkbookFormatAcrossBridgePhases(t *testing.T) {
	workbook, _, err := pack.BuildBlankWorkbook([]pack.SourceModule{
		{Name: "ThisWorkbook", Type: pack.ModuleTypeDocument, Source: "Option Explicit\n"},
		{Name: "Sheet1", Type: pack.ModuleTypeDocument, Source: "Option Explicit\n"},
		{Name: "UserForm1", Type: pack.ModuleTypeForm, FormSpec: &forms.FormSpec{
			SchemaVersion: 1, Kind: "xlflow.userform", Basis: "designer",
			Form: forms.FormSpecForm{Name: "UserForm1"}, Controls: []forms.FormSpecControl{},
		}},
	}, pack.BlankOptions{})
	if err != nil {
		t.Fatal(err)
	}
	projectBytes, err := readWorkbookVBAProject(workbook)
	if err != nil {
		t.Fatal(err)
	}
	for _, extension := range []string{".xlsm", ".xlam", ".xlsb", ".XLAM"} {
		for _, action := range []string{"build", "apply", "push"} {
			for _, session := range []bool{false, true} {
				t.Run(fmt.Sprintf("%s/%s/session=%v", extension, action, session), func(t *testing.T) {
					root := t.TempDir()
					cfg := config.Default()
					cfg.Excel.Path = filepath.Join("build", "Book"+extension)
					cfg.UserForm.CodeSource = "sidecar"
					specPath := filepath.Join(cfg.Src.Forms, "specs", "UserForm1.json")
					specBody := []byte(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"UserForm1"},"controls":[]}`)
					if err := os.MkdirAll(filepath.Join(root, filepath.Dir(specPath)), 0o755); err != nil {
						t.Fatal(err)
					}
					if err := os.WriteFile(filepath.Join(root, specPath), specBody, 0o600); err != nil {
						t.Fatal(err)
					}
					component, err := discoverFormWriteComponent(root, cfg, specPath, "UserForm1")
					if err != nil {
						t.Fatal(err)
					}
					workbookPart := "workbook.xml"
					contentType := "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
					if strings.EqualFold(extension, ".xlam") {
						contentType = "application/vnd.ms-excel.addin.macroEnabled.main+xml"
					} else if extension == ".xlsb" {
						workbookPart = "workbook.bin"
						contentType = "application/vnd.ms-excel.sheet.binary.macroEnabled.main"
					}
					entries := map[string][]byte{
						vbaProjectEntry:              projectBytes,
						"[Content_Types].xml":        []byte(fmt.Sprintf(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/%s" ContentType="%s"/></Types>`, workbookPart, contentType)),
						"xl/_rels/workbook.xml.rels": []byte("unchanged relationships"),
						"custom/opaque.bin":          {0, 255, 3, 128, 17},
					}
					if strings.EqualFold(extension, ".xlsb") {
						entries["xl/workbook.bin"] = []byte{0, 255, 128, 42}
					} else {
						entries["xl/workbook.xml"] = []byte("unchanged workbook XML")
					}
					var baseline bytes.Buffer
					writer := zip.NewWriter(&baseline)
					for name, body := range entries {
						entry, err := writer.Create(name)
						if err != nil {
							t.Fatal(err)
						}
						if _, err := entry.Write(body); err != nil {
							t.Fatal(err)
						}
					}
					if err := writer.Close(); err != nil {
						t.Fatal(err)
					}
					original := bridgeProviderForMode
					t.Cleanup(func() { bridgeProviderForMode = original })
					var phases, privatePaths []string
					bridgeProviderForMode = func(_ string, mode excelbridge.Mode) excelbridge.Provider {
						return callbackBridgeProvider{name: string(mode), responseFunc: func(req excelbridge.Request) excelbridge.Response {
							phase := req.Args["Phase"]
							phases = append(phases, phase)
							if req.Args["WorkbookPath"] != filepath.Join(root, cfg.Excel.Path) || req.Args["UseSession"] != strconv.FormatBool(session) || req.Args["NoSave"] != strconv.FormatBool(session) {
								t.Fatalf("target or session/save intent changed: %+v", req.Args)
							}
							key, basename := "PreparedWorkbookPath", "baseline"
							if phase == "import" {
								key, basename = "CompiledWorkbookPath", "compiled"
							} else if phase != "prepare" {
								t.Fatalf("unexpected phase %q", phase)
							}
							path := req.Args[key]
							privatePaths = append(privatePaths, path)
							if filepath.Base(path) != basename+extension || path == req.Args["WorkbookPath"] {
								t.Fatalf("%s = %q; want private %s%s", key, path, basename, extension)
							}
							if phase == "prepare" {
								if err := os.WriteFile(path, baseline.Bytes(), 0o600); err != nil {
									t.Fatal(err)
								}
							} else {
								body, err := os.ReadFile(path)
								if err != nil {
									t.Fatal(err)
								}
								reader, err := zip.NewReader(bytes.NewReader(body), int64(len(body)))
								if err != nil {
									t.Fatal(err)
								}
								if len(reader.File) != len(entries) {
									t.Fatalf("package entries changed: got %d, want %d", len(reader.File), len(entries))
								}
								for _, entry := range reader.File {
									got, err := readZipEntry(entry)
									if err != nil {
										t.Fatal(err)
									}
									if entry.Name != vbaProjectEntry && !bytes.Equal(got, entries[entry.Name]) {
										t.Errorf("unrelated package entry %q changed", entry.Name)
									}
								}
							}
							return excelbridge.Response{Stdout: []byte(`{"protocol_version":1,"status":"ok","command":"` + req.Command + `"}`)}
						}}
					}
					runner := Runner{RootDir: root, BridgeMode: "dotnet"}
					var env output.Envelope
					var code int
					if action == "push" {
						env, code, err = runner.pushCanonicalForms(cfg, PushOptions{Session: session, NoSave: session}, []sourceinventory.Component{*component}, []string{"UserForm1"})
					} else {
						env, code, err = runner.FormWrite(cfg, FormWriteOptions{Action: action, SpecPath: specPath, Spec: *component.FormSpec, Overwrite: true, Session: session, NoSave: session})
					}
					if err != nil || code != output.ExitSuccess {
						t.Fatalf("result: code=%d err=%v error=%+v", code, err, env.Error)
					}
					if !reflect.DeepEqual(phases, []string{"prepare", "import"}) {
						t.Fatalf("phases = %v", phases)
					}
					for _, path := range privatePaths {
						if _, err := os.Stat(path); !os.IsNotExist(err) {
							t.Errorf("private workbook was not cleaned: %q (%v)", path, err)
						}
					}
				})
			}
		}
	}
}

func TestPushPackSourcesCarriesCanonicalSpecAndCodeSidecarMetadata(t *testing.T) {
	spec := &forms.FormSpec{Form: forms.FormSpecForm{Name: "CanonicalForm"}}
	rawSpec := []byte("form:\n  name: CanonicalForm\n")
	code := []byte("Private Sub Button_Click()\nEnd Sub\n")
	picture := []byte{0, 1, 2, 3}
	components := []sourceinventory.Component{
		{Type: sourceinventory.ComponentStandard, Name: "Module1", SourcePath: "src/modules/Module1.bas", Source: []byte("Option Explicit\n")},
		{Type: sourceinventory.ComponentClass, Name: "Class1", SourcePath: "src/classes/Class1.cls", Source: []byte("Option Explicit\n")},
		{
			Type:                 sourceinventory.ComponentForm,
			Name:                 "CanonicalForm",
			SourcePath:           "src/forms/specs/CanonicalForm.yaml",
			Source:               rawSpec,
			FormSpec:             spec,
			PreserveExistingCode: true,
			Related: []sourceinventory.Artifact{
				{Path: "src/forms/specs/CanonicalForm.yaml", Source: rawSpec},
				{Path: "src/forms/code/CanonicalForm.bas", Source: code},
				{Path: "src/forms/assets/CanonicalForm.bas", Source: picture, Role: sourceinventory.ArtifactRolePicture},
			},
		},
		{Type: sourceinventory.ComponentForm, Name: "LegacyForm", SourcePath: "src/forms/LegacyForm.frm", Source: []byte("legacy"), FormSpec: nil},
	}

	got := pushPackSources(components, "sidecar")
	if len(got) != 3 {
		t.Fatalf("source count = %d, want standard, class, canonical form", len(got))
	}
	if got[0].Type != pack.ModuleTypeStandard || got[1].Type != pack.ModuleTypeClass {
		t.Fatalf("baseline module types were not preserved: %+v", got[:2])
	}
	form := got[2]
	if form.Type != pack.ModuleTypeForm || form.Name != "CanonicalForm" {
		t.Fatalf("canonical form source = %+v", form)
	}
	if form.SourcePath != "src/forms/code/CanonicalForm.bas" || form.FormSpecPath != "src/forms/specs/CanonicalForm.yaml" {
		t.Fatalf("source paths = source %q, spec %q", form.SourcePath, form.FormSpecPath)
	}
	if !reflect.DeepEqual(form.FormSpecSource, rawSpec) || form.Source != string(code) {
		t.Fatalf("spec bytes/source were not retained: spec=%q source=%q", form.FormSpecSource, form.Source)
	}
	if !form.PreserveExistingCode || form.FormSpec != spec {
		t.Fatalf("preservation/spec metadata was lost: %+v", form)
	}
	if !reflect.DeepEqual(form.RelatedPaths, []string{"src/forms/specs/CanonicalForm.yaml", "src/forms/code/CanonicalForm.bas", "src/forms/assets/CanonicalForm.bas"}) {
		t.Fatalf("related paths = %v", form.RelatedPaths)
	}
}

func TestDiscoverPushCompilerInputsIgnoresStaleCanonicalCompatibilityArtifacts(t *testing.T) {
	root := t.TempDir()
	cfg := config.Default()
	cfg.Src.Forms = filepath.Join("src", "forms")
	cfg.UserForm.CodeSource = "sidecar"
	write := func(relative string, body []byte) {
		t.Helper()
		path := filepath.Join(root, relative)
		if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(path, body, 0o600); err != nil {
			t.Fatal(err)
		}
	}
	write(filepath.Join("src", "forms", "specs", "Login.json"), []byte(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Login"},"controls":[]}`))
	write(filepath.Join("src", "forms", "Login.frm"), []byte("stale malformed compatibility artifact"))
	write(filepath.Join("src", "forms", "Login.frx"), []byte("stale binary compatibility artifact"))

	components, names, err := discoverPushCompilerInputs(root, cfg)
	if err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(names, []string{"Login"}) {
		t.Fatalf("canonical names = %v", names)
	}
	if len(components) != 1 || components[0].FormSpec == nil || !components[0].PreserveExistingCode {
		t.Fatalf("canonical component/preserve-code metadata = %+v", components)
	}
	for _, path := range components[0].RelatedPaths() {
		if filepath.Ext(path) == ".frm" || filepath.Ext(path) == ".frx" {
			t.Fatalf("stale compatibility artifact entered compiler inventory: %v", components[0].RelatedPaths())
		}
	}
}
