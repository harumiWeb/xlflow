package cli

import (
	"bytes"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
)

func formPositiveFixture(t *testing.T, expression string) (string, formPositiveManifest) {
	t.Helper()
	root := t.TempDir()
	for _, name := range []string{"src/forms/code", "src/modules"} {
		if err := os.MkdirAll(filepath.Join(root, name), 0755); err != nil {
			t.Fatal(err)
		}
	}
	write := func(name, body string) {
		t.Helper()
		if err := os.WriteFile(filepath.Join(root, name), []byte(body), 0644); err != nil {
			t.Fatal(err)
		}
	}
	write(config.FileName, "[excel]\npath = \"build/Book.xlsm\"\n")
	code := "Option Explicit\nPrivate Sub UserForm_Initialize()\n Debug.Print \"é😀\": " + expression + " = \"owned\"\nEnd Sub\n"
	designer := "VERSION 5.00\nBegin VB.UserForm CustomerForm\n Begin MSForms.TextBox txtName\n End\nEnd\nAttribute VB_Name = \"CustomerForm\"\nAttribute VB_PredeclaredId = False\n"
	m := formPositiveManifest{SchemaVersion: 1, Component: "CustomerForm", Assertion: intel.ExplicitOwnedFormPair, Code: "src/forms/code/CustomerForm.bas", Designer: "src/forms/CustomerForm.frm", CodeSHA256: formPositiveTestHash(code), DesignerSHA256: formPositiveTestHash(designer)}
	write(m.Code, code)
	write(m.Designer, designer)
	writeFormPositiveManifest(t, root, m)
	return root, m
}

func formPositiveTestHash(value string) string {
	h := sha256.Sum256([]byte(value))
	return hex.EncodeToString(h[:])
}
func writeFormPositiveManifest(t *testing.T, root string, m formPositiveManifest) {
	t.Helper()
	data, err := json.Marshal(m)
	if err != nil {
		t.Fatal(err)
	}
	if err = os.WriteFile(filepath.Join(root, "pair.json"), data, 0644); err != nil {
		t.Fatal(err)
	}
}
func runFormPositive(t *testing.T, root, query, pos string, extra ...string) (formPositivePayload, output.Envelope, error) {
	t.Helper()
	var out bytes.Buffer
	a := &app{cwd: root, stdout: &out, stderr: &bytes.Buffer{}}
	cmd := a.rootCommand()
	cmd.SetArgs(append([]string{"inspect", "form-positive", "--manifest", "pair.json", "--query", query, "--position", pos}, extra...))
	err := cmd.Execute()
	var env output.Envelope
	if e := json.Unmarshal(out.Bytes(), &env); e != nil {
		t.Fatalf("decode: %v %s", e, out.String())
	}
	var payload formPositivePayload
	data, _ := json.Marshal(env.Inspect)
	if e := json.Unmarshal(data, &payload); e != nil {
		t.Fatal(e)
	}
	return payload, env, err
}

func TestInspectFormPositivePayloads(t *testing.T) {
	for _, expr := range []string{"Me.txtName.Text", `Me.Controls("txtName").Text`} {
		t.Run(expr, func(t *testing.T) {
			root, m := formPositiveFixture(t, expr)
			data, _ := os.ReadFile(filepath.Join(root, m.Code))
			line := strings.Split(string(data), "\n")[2]
			index := strings.LastIndex(line, ".Text") + 1
			pos := intel.Position{Line: 2, Character: len([]rune(line[:index])) + 1} // astral prefix contributes the extra UTF-16 unit
			_, want := intel.WordAt(string(data), pos)
			position := "3:" + strconv.Itoa(pos.Character+1)
			h, env, err := runFormPositive(t, root, "hover", position)
			if err != nil || env.Status != "ok" || h.Hover == nil || !strings.Contains(h.Hover.Contents, "MSForms.TextBox.Text As String") || h.Hover.Range != want {
				t.Fatalf("hover=%+v env=%+v err=%v", h, env, err)
			}
			c, _, err := runFormPositive(t, root, "completion", position, "--format", "json")
			found := false
			for _, item := range c.Completions {
				if item.Label == "Text" {
					found = true
					if item.Detail != "MSForms.TextBox.Text As String" || item.ReplaceRange == nil || *item.ReplaceRange != want {
						t.Fatalf("candidate=%+v", item)
					}
				}
			}
			if err != nil || !found || h.Manifest != m || h.Revision.Generation != 1 {
				t.Fatalf("completion=%+v err=%v", c, err)
			}
		})
	}
}

func TestInspectFormPositiveUnknownIsSuccessful(t *testing.T) {
	for _, expr := range []string{`Me.Controls("txtName" & suffix).Text`, `Me.Controls("missing").Text`, "CustomerForm.txtName.Text", "txtName.Text", "Me.unknown.Text"} {
		t.Run(expr, func(t *testing.T) {
			root, _ := formPositiveFixture(t, expr)
			data, _ := os.ReadFile(filepath.Join(root, "src/forms/code/CustomerForm.bas"))
			line := strings.Split(string(data), "\n")[2]
			at := strings.LastIndex(line, ".Text") + 1
			pos := "3:" + strconv.Itoa(len([]rune(line[:at]))+2)
			for _, query := range []string{"hover", "completion"} {
				p, env, err := runFormPositive(t, root, query, pos)
				if err != nil || env.Status != "ok" || p.Hover != nil || len(p.Completions) != 0 || env.Diagnostics != nil {
					t.Fatalf("unknown=%+v env=%+v err=%v", p, env, err)
				}
			}
		})
	}
}

func TestInspectFormPositiveRejectsInputs(t *testing.T) {
	for _, tc := range []struct {
		name   string
		mutate func(*formPositiveManifest)
	}{
		{"version", func(m *formPositiveManifest) { m.SchemaVersion = 2 }}, {"assertion", func(m *formPositiveManifest) { m.Assertion = "inferred" }},
		{"component", func(m *formPositiveManifest) { m.Component = "Other" }}, {"stale", func(m *formPositiveManifest) { m.CodeSHA256 = strings.Repeat("0", 64) }},
		{"designer-stale", func(m *formPositiveManifest) { m.DesignerSHA256 = strings.Repeat("0", 64) }}, {"pin", func(m *formPositiveManifest) { m.CodeSHA256 = "bad" }},
		{"escape", func(m *formPositiveManifest) { m.Code = "../CustomerForm.bas" }}, {"alias", func(m *formPositiveManifest) { m.Code = "src/forms/code/../code/CustomerForm.bas" }},
		{"collision", func(m *formPositiveManifest) { m.Designer = m.Code }}, {"casecollision", func(m *formPositiveManifest) { m.Designer = strings.ToUpper(m.Code) }},
		{"standard", func(m *formPositiveManifest) { m.Code = "src/modules/CustomerForm.bas" }}, {"missing", func(m *formPositiveManifest) { m.Designer = "src/forms/missing.frm" }},
	} {
		t.Run(tc.name, func(t *testing.T) {
			root, m := formPositiveFixture(t, "Me.txtName.Text")
			data, _ := os.ReadFile(filepath.Join(root, m.Code))
			_ = os.WriteFile(filepath.Join(root, "src/modules/CustomerForm.bas"), data, 0644)
			tc.mutate(&m)
			writeFormPositiveManifest(t, root, m)
			_, env, err := runFormPositive(t, root, "hover", "3:27")
			if output.ExitCode(err) != 2 || env.Error == nil || env.Error.Code != "form_positive_input_invalid" {
				t.Fatalf("error=%v env=%+v", err, env)
			}
		})
	}
	for _, suffix := range []string{`,"unknown":1}`, `,"component":"CustomerForm"}`, `} {}`, `,"Component":"CustomerForm"}`} {
		t.Run(suffix, func(t *testing.T) {
			root, _ := formPositiveFixture(t, "Me.txtName.Text")
			p := filepath.Join(root, "pair.json")
			data, _ := os.ReadFile(p)
			_ = os.WriteFile(p, append(data[:len(data)-1], []byte(suffix)...), 0644)
			_, _, err := runFormPositive(t, root, "hover", "3:27")
			if output.ExitCode(err) != 2 {
				t.Fatal(err)
			}
		})
	}
}

func TestInspectFormPositiveNoCrossRequestCache(t *testing.T) {
	root, m := formPositiveFixture(t, "Me.txtName.Text")
	path := filepath.Join(root, m.Designer)
	old, _ := os.ReadFile(path)
	_, _, err := runFormPositive(t, root, "hover", "3:32")
	if err != nil {
		t.Fatal(err)
	}
	changed := strings.ReplaceAll(string(old), "txtName", "renamed")
	_ = os.WriteFile(path, []byte(changed), 0644)
	_, _, err = runFormPositive(t, root, "hover", "3:32")
	if output.ExitCode(err) != 2 {
		t.Fatal("stale pin accepted", err)
	}
	m.DesignerSHA256 = formPositiveTestHash(changed)
	writeFormPositiveManifest(t, root, m)
	p, _, err := runFormPositive(t, root, "hover", "3:32")
	if err != nil || p.Hover != nil {
		t.Fatalf("old control retained: %+v %v", p, err)
	}
	_ = os.WriteFile(path, old, 0644)
	writeFormPositiveManifest(t, root, m)
	_, _, err = runFormPositive(t, root, "hover", "3:32")
	if output.ExitCode(err) != 2 {
		t.Fatal("old generation accepted under new pin", err)
	}
}

func TestInspectFormPositivePositionsAndSyntax(t *testing.T) {
	for _, pos := range []string{"0:1", "1:0", "1:1:1", "999:1", "3:999", "3:17"} {
		t.Run(pos, func(t *testing.T) {
			root, _ := formPositiveFixture(t, "Me.txtName.Text")
			_, _, err := runFormPositive(t, root, "hover", pos)
			if output.ExitCode(err) != 2 {
				t.Fatal("invalid position accepted", pos, err)
			}
		})
	}
	for _, body := range []string{"#If VBA7 Then\n#End If\n", "Private Sub Broken(\n", "\ufeffOption Explicit\n"} {
		t.Run(body, func(t *testing.T) {
			root, m := formPositiveFixture(t, "Me.txtName.Text")
			_ = os.WriteFile(filepath.Join(root, m.Code), []byte(body), 0644)
			m.CodeSHA256 = formPositiveTestHash(body)
			writeFormPositiveManifest(t, root, m)
			_, env, err := runFormPositive(t, root, "hover", "1:1")
			want := output.ExitConfig
			if strings.HasPrefix(body, "\ufeff") {
				want = output.ExitValidation // Keep the common CLI encoding projection.
				if env.Error == nil || env.Error.Code != "source_encoding_invalid" {
					t.Fatal(env)
				}
			}
			if output.ExitCode(err) != want {
				t.Fatal("invalid pair accepted", err)
			}
		})
	}
}

func TestInspectFormPositivePhysicalAliases(t *testing.T) {
	root, m := formPositiveFixture(t, "Me.txtName.Text")
	alias := filepath.Join(root, "src/forms/alias.frm")
	if err := os.Link(filepath.Join(root, m.Code), alias); err != nil {
		t.Fatal(err)
	}
	if _, _, err := loadFormPositivePair(root, config.Default(), "pair.json"); err != nil {
		t.Fatal(err)
	}
	m.Designer = "src/forms/alias.frm"
	writeFormPositiveManifest(t, root, m)
	_, _, err := runFormPositive(t, root, "hover", "3:27")
	if output.ExitCode(err) != 2 {
		t.Fatal("aliased pair accepted", err)
	}
}

func TestInspectFormPositiveRequestValidation(t *testing.T) {
	for _, tc := range []struct {
		query, position string
		extra           []string
	}{
		{"", "3:27", nil}, {"diagnostics", "3:27", nil}, {"hover", "", nil},
		{"hover", "3:27", []string{"--format", "text"}},
		{"hover", "3:27", []string{"--format", "markdown"}},
	} {
		root, _ := formPositiveFixture(t, "Me.txtName.Text")
		_, env, err := runFormPositive(t, root, tc.query, tc.position, tc.extra...)
		if output.ExitCode(err) != output.ExitConfig || env.Error == nil || env.Error.Code != "form_positive_input_invalid" {
			t.Fatalf("request=%+v env=%+v err=%v", tc, env, err)
		}
	}
}

func TestInspectFormPositiveQualificationAndOwnership(t *testing.T) {
	for _, qualification := range []string{"True", "False", "missing"} {
		t.Run(qualification, func(t *testing.T) {
			root, m := formPositiveFixture(t, "Me.txtName.Text")
			designer, err := os.ReadFile(filepath.Join(root, m.Designer))
			if err != nil {
				t.Fatal(err)
			}
			text := strings.ReplaceAll(string(designer), "VB_PredeclaredId = False", "VB_PredeclaredId = "+qualification)
			if qualification == "missing" {
				text = strings.ReplaceAll(text, "Attribute VB_PredeclaredId = missing\n", "")
			}
			// Different basenames must not replace the explicitly selected pair.
			m.Designer = "src/forms/ExplicitOtherName.frm"
			if err := os.WriteFile(filepath.Join(root, m.Designer), []byte(text), 0644); err != nil {
				t.Fatal(err)
			}
			m.DesignerSHA256 = formPositiveTestHash(text)
			writeFormPositiveManifest(t, root, m)
			p, _, err := runFormPositive(t, root, "hover", "3:32")
			if err != nil || p.Hover == nil || !strings.Contains(p.Hover.Contents, "MSForms.TextBox.Text As String") {
				t.Fatalf("explicit selected pair failed: %+v %v", p, err)
			}
		})
	}
}
