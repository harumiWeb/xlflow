package intel

import (
	"slices"
	"strings"
	"testing"
)

func TestPracticalCompletionUsesControlAndEnumContracts(t *testing.T) {
	for _, test := range []struct {
		kind, field string
		want        []string
	}{
		{"TextBox", "multiLine", []string{"false", "true"}},
		{"TextBox", "enterKeyBehavior", []string{"false", "true"}},
		{"TextBox", "wordWrap", []string{"false", "true"}},
		{"TextBox", "scrollBars", []string{"0", "1", "2", "3"}},
		{"ComboBox", "showDropButtonWhen", []string{"0", "1", "2"}},
		{"CommandButton", "multiLine", nil},
		{"TextBox", "showDropButtonWhen", nil},
	} {
		source := "controls:\n  - type: " + test.kind + "\n    " + test.field + ": "
		items := CompleteYAML(source, Position{Line: 2, Character: len(strings.Split(source, "\n")[2])})
		got := labels(items)
		slices.Sort(got)
		if !slices.Equal(got, test.want) {
			t.Fatalf("%s.%s: %v", test.kind, test.field, got)
		}
	}
}
