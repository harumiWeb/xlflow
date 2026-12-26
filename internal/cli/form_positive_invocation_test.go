package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/output"
)

func TestInspectFormPositiveEarlyJSON(t *testing.T) {
	for _, tc := range []struct {
		name string
		args []string
		code string
	}{
		{"flag", []string{"--bogus"}, "cli_args_invalid"},
		{"extra", []string{"extra"}, "cli_args_invalid"},
		{"duration-parse", []string{"--wait-timeout=invalid"}, "cli_args_invalid"},
		{"wait", []string{"--wait"}, "coordination_wait_unsupported"},
		{"wait-timeout", []string{"--wait-timeout=0s"}, "coordination_wait_args_invalid"},
		{"wait-without-optin", []string{"--wait-timeout=1s"}, "coordination_wait_args_invalid"},
	} {
		for _, mode := range [][]string{nil, {"--json"}, {"--json=false"}} {
			t.Run(tc.name+strings.Join(mode, ""), func(t *testing.T) {
				args := append(append([]string{"inspect", "form-positive"}, tc.args...), mode...)
				var stdout, stderr bytes.Buffer
				a := &app{cwd: t.TempDir(), stdout: &stdout, stderr: &stderr, rawArgs: args}
				root := a.rootCommand()
				root.SetArgs(args)
				err := a.executeRoot(root)
				var env output.Envelope
				if output.ExitCode(err) != 2 || stderr.Len() != 0 || json.Unmarshal(stdout.Bytes(), &env) != nil || env.Error == nil || env.Error.Code != tc.code {
					t.Fatalf("args=%v exit=%d stdout=%q stderr=%q err=%v", args, output.ExitCode(err), stdout.String(), stderr.String(), err)
				}
			})
		}
	}
}

func TestInspectFormPositiveManifestUTF8(t *testing.T) {
	for _, invalid := range []bool{false, true} {
		t.Run(map[bool]string{false: "valid-replacement", true: "invalid-byte"}[invalid], func(t *testing.T) {
			root, m := formPositiveFixture(t, "Me.txtName.Text")
			data, err := os.ReadFile(filepath.Join(root, m.Code))
			if err != nil {
				t.Fatal(err)
			}
			m.Code = "src/forms/code/Customer\ufffdForm.bas"
			if err := os.WriteFile(filepath.Join(root, m.Code), data, 0644); err != nil {
				t.Fatal(err)
			}
			raw, err := json.Marshal(m)
			if err != nil {
				t.Fatal(err)
			}
			if invalid {
				raw = bytes.ReplaceAll(raw, []byte("\ufffd"), []byte{0xff})
			}
			if err := os.WriteFile(filepath.Join(root, "pair.json"), raw, 0644); err != nil {
				t.Fatal(err)
			}
			p, env, err := runFormPositive(t, root, "hover", "3:32")
			if invalid {
				if output.ExitCode(err) != 2 || env.Error == nil || env.Error.Code != "form_positive_input_invalid" || env.Inspect != nil {
					t.Fatalf("invalid raw path accepted: %+v %v", env, err)
				}
			} else if err != nil || p.Hover == nil || !strings.Contains(p.Hover.Contents, "MSForms.TextBox.Text As String") {
				t.Fatalf("valid Unicode path rejected: %+v %v", p, err)
			}
		})
	}
}

func TestInspectFormPositiveGUIDTextWithoutInlineControls(t *testing.T) {
	root, m := formPositiveFixture(t, "Me.txtName.Text")
	source := "VERSION 5.00\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} CustomerForm\n Caption = \"Owned GUID fixture\"\n OleObjectBlob = \"CustomerForm.frx\":0000\nEnd\nAttribute VB_Name = \"CustomerForm\"\nAttribute VB_PredeclaredId = True\n"
	if err := os.WriteFile(filepath.Join(root, m.Designer), []byte(source), 0644); err != nil {
		t.Fatal(err)
	}
	// This inert sentinel checks only that output gains no binary control facts;
	// it cannot detect a read whose bytes are discarded. It is not a valid native
	// FRX fixture or evidence that VBE accepts the form.
	if err := os.WriteFile(filepath.Join(root, "src/forms/CustomerForm.frx"), []byte("owned inert unread sentinel"), 0644); err != nil {
		t.Fatal(err)
	}
	m.DesignerSHA256 = formPositiveTestHash(source)
	writeFormPositiveManifest(t, root, m)
	for _, query := range []string{"hover", "completion"} {
		p, env, err := runFormPositive(t, root, query, "3:32")
		if err != nil || env.Status != "ok" || p.Hover != nil || len(p.Completions) != 0 || env.Diagnostics != nil {
			t.Fatalf("GUID text acquired unsupported facts: %+v %v", env, err)
		}
	}
}
