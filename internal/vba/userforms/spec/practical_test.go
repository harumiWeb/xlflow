package spec

import (
	"encoding/json"
	"fmt"
	"testing"
)

func TestPracticalSourceValidationUsesExactPaths(t *testing.T) {
	for _, test := range []struct {
		kind, field, value string
		valid              bool
	}{
		{"TextBox", "multiLine", "false", true},
		{"TextBox", "enterKeyBehavior", "true", true},
		{"TextBox", "wordWrap", "null", true},
		{"TextBox", "scrollBars", "0", true},
		{"ComboBox", "showDropButtonWhen", "2", true},
		{"TextBox", "multiLine", `"false"`, false},
		{"TextBox", "enterKeyBehavior", "0", false},
		{"TextBox", "wordWrap", `""`, false},
		{"TextBox", "scrollBars", "4", false},
		{"TextBox", "scrollBars", "-1", false},
		{"TextBox", "scrollBars", "1.5", false},
		{"ComboBox", "showDropButtonWhen", "3", false},
		{"ComboBox", "showDropButtonWhen", `"2"`, false},
		{"ComboBox", "multiLine", "true", false},
		{"Label", "wordWrap", "true", false},
		{"Frame", "scrollBars", "0", false},
		{"TextBox", "showDropButtonWhen", "2", false},
		{"CommandButton", "textAlign", "2", false},
	} {
		for _, format := range []string{"json", "yaml"} {
			source := fmt.Sprintf(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"c","name":"Control1","type":%q,%q:%s}]}`, test.kind, test.field, test.value)
			if format == "yaml" {
				source = fmt.Sprintf("schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform: {name: Main}\ncontrols:\n  - id: c\n    name: Control1\n    type: %s\n    %s: %s\n", test.kind, test.field, test.value)
			}
			issues, err := ValidateFormSpecSource(SpecInput{Format: format}, []byte(source))
			if err != nil {
				t.Fatal(err)
			}
			if hasValidationErrors(issues) == test.valid {
				t.Fatalf("%s %s.%s=%s: %+v", format, test.kind, test.field, test.value, issues)
			}
			if !test.valid {
				found := false
				for _, issue := range issues {
					found = found || issue.Field == "controls[0]."+test.field
				}
				if !found {
					t.Fatalf("missing exact path: %+v", issues)
				}
			}
		}
	}
}

func TestPracticalMarshalRetainsFalseZeroAndOmission(t *testing.T) {
	control := FormSpecControl{Type: "TextBox", Name: "Text1", MultiLine: new(false), EnterKeyBehavior: new(false), WordWrap: new(false), ScrollBars: new(0)}
	body, err := json.Marshal(control)
	if err != nil {
		t.Fatal(err)
	}
	var fields map[string]any
	if err := json.Unmarshal(body, &fields); err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"multiLine", "enterKeyBehavior", "wordWrap", "scrollBars"} {
		if _, ok := fields[name]; !ok {
			t.Fatalf("lost explicit %s", name)
		}
	}
	if _, ok := fields["showDropButtonWhen"]; ok {
		t.Fatal("omission synthesized a value")
	}
}
