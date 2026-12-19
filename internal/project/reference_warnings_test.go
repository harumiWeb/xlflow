package project

import "testing"

func assertOnlyReferenceCoverageWarnings(t *testing.T, warnings []map[string]any) {
	t.Helper()
	for _, warning := range warnings {
		if warning["code"] == "type_db_load_warning" {
			continue
		}
		if warning["code"] == "analysis_capability_unavailable" && (warning["capability"] == "external_value_references" || warning["capability"] == "implicit_value_references") {
			rules, ok := warning["rules"].([]string)
			if ok && len(rules) == 1 && rules[0] == "VB029" {
				continue
			}
		}
		t.Fatalf("unexpected scaffold warning: %+v", warning)
	}
}
