package spec

import (
	"encoding/json"
	"fmt"
	"strings"
	"testing"

	"gopkg.in/yaml.v3"
)

func TestFollowupObservedSpellingContract(t *testing.T) {
	for _, field := range observedPracticalProperties {
		kind := "TextBox"
		value := "false"
		if field == "textAlign" {
			value = "1"
		}
		if field == "scrollBars" {
			value = "0"
		}
		if field == "showDropButtonWhen" {
			kind = "ComboBox"
			value = "0"
		}
		for _, spelling := range []string{field, strings.ToUpper(field), strings.ToUpper(field[:1]) + field[1:]} {
			for _, v := range []string{value, "null"} {
				for _, format := range []string{"json", "yaml"} {
					source := fmt.Sprintf(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"c","name":"Control1","type":%q,"observed":{%q:%s}}]}`, kind, spelling, v)
					observedSource := fmt.Sprintf(`{%q:%s}`, spelling, v)
					if format == "yaml" {
						source = fmt.Sprintf("schemaVersion: 1\nkind: xlflow.userform\nbasis: designer\nform: {name: Main}\ncontrols:\n  - id: c\n    name: Control1\n    type: %s\n    observed: {%s: %s}\n", kind, spelling, v)
						observedSource = fmt.Sprintf("%s: %s\n", spelling, v)
					}
					issues, err := ValidateFormSpecSource(SpecInput{Format: format}, []byte(source))
					if err != nil {
						t.Fatal(err)
					}
					valid := spelling == field
					if hasValidationErrors(issues) == valid {
						t.Fatalf("%s %s=%s: %+v", format, spelling, v, issues)
					}
					if !valid {
						found := false
						for _, issue := range issues {
							found = found || issue.Field == "controls[0].observed."+spelling
						}
						if !found {
							t.Fatalf("missing exact spelling path: %+v", issues)
						}
					}
					var observed FormSpecObservedControl
					if format == "json" {
						err = json.Unmarshal([]byte(observedSource), &observed)
					} else {
						err = yaml.Unmarshal([]byte(observedSource), &observed)
					}
					if (err == nil) != valid {
						t.Fatalf("%s raw/DTO spelling disagreement %s=%s: %v", format, spelling, v, err)
					}
					if valid {
						doc, err := ParseFormSpec(SpecInput{Format: format}, []byte(source))
						if err != nil {
							t.Fatal(err)
						}
						if doc.Controls[0].Observed == nil {
							t.Fatal("canonical null/value lost")
						}
					}
				}
			}
		}
	}
}

func TestFollowupObservedProgIDContract(t *testing.T) {
	for _, field := range observedPracticalProperties {
		kind := "TextBox"
		value := "false"
		if field == "textAlign" {
			value = "1"
		}
		if field == "scrollBars" {
			value = "0"
		}
		if field == "showDropButtonWhen" {
			kind = "ComboBox"
			value = "0"
		}
		for _, prog := range []string{"Vendor.Custom.1", "Forms." + kind + ".1", ""} {
			for _, v := range []string{value, "null"} {
				source := fmt.Sprintf(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"c","name":"Control1","type":%q,"progId":%q,"observed":{%q:%s}}]}`, kind, prog, field, v)
				var doc FormSpec
				if err := json.Unmarshal([]byte(source), &doc); err != nil {
					t.Fatal(err)
				}
				for _, format := range []string{"json", "yaml"} {
					body := []byte(source)
					if format == "yaml" {
						var err error
						body, err = MarshalSnapshot(format, doc)
						if err != nil {
							t.Fatal(err)
						}
					}
					raw, err := ValidateFormSpecSource(SpecInput{Format: format}, body)
					if err != nil {
						t.Fatal(err)
					}
					// Legacy alignment is retained metadata, not a custom native override.
					wantError := prog == "Vendor.Custom.1" && v != "null" && field != "textAlign"
					for _, issues := range [][]ValidationIssue{raw, ValidateFormSpecStrict(doc)} {
						if hasValidationErrors(issues) != wantError {
							t.Fatalf("%s %s.%s prog=%s v=%s: %+v", format, kind, field, prog, v, issues)
						}
						if wantError {
							found := false
							for _, issue := range issues {
								found = found || issue.Field == "controls[0].observed."+field
							}
							if !found {
								t.Fatalf("exact observed field missing: %+v", issues)
							}
						}
					}
				}
			}
		}
	}
}
