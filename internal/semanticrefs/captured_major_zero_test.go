package semanticrefs

import (
	"strings"
	"testing"
)

func TestCapturedMajorZeroExclusionPreservesOrder(t *testing.T) {
	for _, schema := range []string{"", `"schema_version":1,`} {
		label := "legacy shape"
		if schema != "" {
			label = "schema 1"
		}
		t.Run(label, func(t *testing.T) {
			input := []byte(`{` + schema + `"complete":true,"references":[
{"name":"ZeroA","libid":"{00000000-0000-0000-0000-000000000001}","major":0,"minor":0,"lcid":0},
{"name":"First","libid":"{11111111-1111-1111-1111-111111111111}","major":1,"minor":0,"lcid":0},
{"name":"ZeroB","libid":"{00000000-0000-0000-0000-000000000002}","major":0,"minor":2,"lcid":9},
{"name":"Second","libid":"{22222222-2222-2222-2222-222222222222}","major":1,"minor":0,"lcid":0}]}`)
			cfg, warnings, err := ConfigFromInventoryJSON(input)
			if err != nil {
				t.Fatal(err)
			}
			if cfg.ReferencesComplete || len(cfg.References) != 2 || cfg.References[0].Name != "First" || cfg.References[1].Name != "Second" {
				t.Fatalf("captured exclusion/priority=%+v warnings=%v", cfg, warnings)
			}
			if len(warnings) != 2 {
				t.Fatalf("each excluded captured zero requires a warning: %v", warnings)
			}
			for _, warning := range warnings {
				if !strings.Contains(warning, "captured major version") {
					t.Fatalf("warning does not explain captured policy: %q", warning)
				}
			}
			for _, ref := range cfg.References {
				if ref.Minor != 0 || ref.LCID != 0 {
					t.Fatalf("explicit minor/LCID zero changed: %+v", ref)
				}
			}
		})
	}
}
