package intel

import (
	"path/filepath"
	"strings"
	"testing"
)

func TestPublicMemberCompletionDeclaredKinds(t *testing.T) {
	a := newTestAnalyzer(t)
	if err := a.DB.MergeJSON([]byte(`{"types":[{"name":"Test.Category","library":"Test","aliases":["CategoryAlias"],"default_member":"Synthetic","default_member_type":"String","properties":[{"name":"Shared","return_type":"String"}],"methods":[{"name":"shared","return_type":"Variant"}],"events":[{"name":"Changed"},{"name":"SHARED"}]}]}`)); err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct{ typ, prefix, label, kind, detail string }{
		{"Excel.Range", "Cal", "Calculate", "method", "Variant"},
		{"Excel.Range", "Cl", "Clear", "method", "Variant"},
		{"Excel.Range", "For", "Formula", "property", "Variant"},
		{"Test.Category", "Cha", "Changed", "event", "Changed"},
		{"CategoryAlias", "Sha", "Shared", "property", "String"},
		{"Test.Category", "Syn", "Synthetic", "property", "String"},
	} {
		t.Run(tc.typ+tc.label, func(t *testing.T) {
			line := "    obj." + tc.prefix
			doc := Document{Path: filepath.Join(a.RootDir, "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nSub Example()\n    Dim obj As " + tc.typ + "\n" + line + "\nEnd Sub\n"}
			items, err := a.Completions(doc, Position{Line: 3, Character: utf16Len(line)}, nil)
			if err != nil {
				t.Fatal(err)
			}
			count := 0
			for _, item := range items {
				if strings.EqualFold(item.Label, tc.label) {
					count++
					if item.Kind != tc.kind || !strings.Contains(item.Detail, tc.detail) {
						t.Errorf("completion = %+v; want %s / %s", item, tc.kind, tc.detail)
					}
				}
			}
			if count != 1 {
				t.Fatalf("got %d matching completions: %+v", count, items)
			}
		})
	}
}
