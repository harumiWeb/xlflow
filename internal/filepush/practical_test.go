package filepush

import (
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/harumiWeb/xlflow/internal/filepull"
	"github.com/harumiWeb/xlflow/internal/pack"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

// This exercises saved ZIP/CFB artifacts and the public file push/pull paths.
// It runs on Linux without Excel and does not assert Excel acceptance.
func TestPracticalPropertiesRepeatedWorkbookPushPull(t *testing.T) {
	root := newSourceTree(t)
	blank, _, err := pack.BuildBlankWorkbook([]pack.SourceModule{
		{Name: "ThisWorkbook", Type: pack.ModuleTypeDocument, Source: "Option Explicit\n"},
		{Name: "Sheet1", Type: pack.ModuleTypeDocument, Source: "Option Explicit\n"},
	}, pack.BlankOptions{CodePage: 932})
	if err != nil {
		t.Fatal(err)
	}
	workbook := filepath.Join(root, "Book.xlsm")
	if err := os.WriteFile(workbook, blank, 0o600); err != nil {
		t.Fatal(err)
	}
	cfg := testConfig()
	cfg.UserForm.CodeSource = "sidecar"
	source := `{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Practical"},"controls":[{"id":"text","name":"Text1","type":"TextBox","text":"one\r\ntwo","multiLine":true,"enterKeyBehavior":true,"wordWrap":false,"scrollBars":3},{"id":"combo","name":"Combo1","type":"ComboBox","showDropButtonWhen":0,"value":""},{"id":"empty","name":"Empty1","type":"TextBox","multiLine":false,"enterKeyBehavior":false,"wordWrap":true,"scrollBars":0}]}`
	inputPath := filepath.Join(root, "src", "forms", "specs", "Practical.yaml")
	parsed, err := spec.ParseFormSpec(spec.SpecInput{Format: "json"}, []byte(source))
	if err != nil {
		t.Fatal(err)
	}
	body, err := spec.MarshalSnapshot("yaml", parsed)
	if err != nil {
		t.Fatal(err)
	}
	writeTestFile(t, inputPath, string(body))
	codePath := filepath.Join(root, "src", "forms", "code", "Practical.bas")
	writeTestFile(t, codePath, "Option Explicit\n")
	var previous spec.FormSpec
	for cycle := range 3 {
		if _, err := Push(root, cfg, workbook, Options{BackupMode: "never"}); err != nil {
			t.Fatalf("cycle %d push: %v", cycle, err)
		}
		if _, err := filepull.Pull(root, cfg, workbook); err != nil {
			t.Fatalf("cycle %d pull: %v", cycle, err)
		}
		current, err := spec.LoadFormSpec(spec.SpecInput{Path: inputPath, Format: "yaml"})
		if err != nil {
			t.Fatal(err)
		}
		if cycle > 0 && !reflect.DeepEqual(previous, current) {
			t.Fatalf("cycle %d extraction changed", cycle)
		}
		for i, want := range parsed.Controls {
			got := current.Controls[i]
			if !reflect.DeepEqual(want.MultiLine, got.MultiLine) || !reflect.DeepEqual(want.EnterKeyBehavior, got.EnterKeyBehavior) || !reflect.DeepEqual(want.WordWrap, got.WordWrap) || !reflect.DeepEqual(want.ScrollBars, got.ScrollBars) || !reflect.DeepEqual(want.ShowDropButtonWhen, got.ShowDropButtonWhen) {
				t.Fatalf("cycle %d control %s properties lost", cycle, want.Name)
			}
		}
		code, err := os.ReadFile(codePath)
		if err != nil {
			t.Fatal(err)
		}
		if string(code) != "Option Explicit\n" {
			t.Fatalf("unexpected generated initialization code: %s", code)
		}
		previous = current
	}
}
