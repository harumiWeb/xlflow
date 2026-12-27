package semanticforms

import (
	"os"
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
)

const ordinaryCode = "Option Explicit\nPrivate Sub UserForm_Initialize()\n Me.ComboBox1.ShowDropButtonWhen = fmShowDropButtonWhenAlways\nEnd Sub\n"
const ordinarySpec = "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: Dialog\ncontrols:\n  - id: combo\n    name: ComboBox1\n    type: ComboBox\n"

func TestOrdinaryFormControlsUseCanonicalProducer(t *testing.T) {
	root := t.TempDir()
	path := filepath.Join(root, "src", "forms", "code", "Dialog.bas")
	spec := filepath.Join(root, "src", "forms", "specs", "Dialog.yaml")
	if err := os.MkdirAll(filepath.Dir(spec), 0755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(spec, []byte(ordinarySpec), 0644); err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name, code, kind string
		want             bool
	}{
		{"normal", ordinaryCode, "form", true},
		{"standard", ordinaryCode, "standard", false},
		{"class", ordinaryCode, "class", false},
		{"conditional", "#If Win64 Then\n" + ordinaryCode + "#End If\n", "form", false},
		{"recovery", "Option Explicit\nSub Broken(\n", "form", false},
		{"conflicting identity", "Attribute VB_Name = \"Other\"\n" + ordinaryCode, "form", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			form := Controls(root, config.Default(), path, tc.code, tc.kind, nil)
			if got := len(form.Controls) == 1 && form.Controls[0].Type == "MSForms.ComboBox"; got != tc.want {
				t.Fatalf("projection = %+v, want positive %v", form, tc.want)
			}
		})
	}
	// A request overlay is authoritative, including invalid/empty current input.
	for _, source := range []string{"invalid: [", "schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform:\n  name: Other\ncontrols: []\n"} {
		form := Controls(root, config.Default(), path, ordinaryCode, "form", func(p string) ([]byte, error) {
			if p == spec {
				return []byte(source), nil
			}
			return os.ReadFile(p)
		})
		if len(form.Controls) != 0 {
			t.Fatalf("invalid current Designer borrowed saved controls: %+v", form)
		}
	}
	if err := os.Remove(spec); err != nil {
		t.Fatal(err)
	}
	if got := Controls(root, config.Default(), path, ordinaryCode, "form", nil); len(got.Controls) != 0 {
		t.Fatalf("missing Designer: %+v", got)
	}
}
