package spec

import (
	"encoding/json"
	"fmt"
	"strings"
	"testing"

	"gopkg.in/yaml.v3"
)

func observedBoundarySource(kind, prog, fields string) []byte {
	return []byte(fmt.Sprintf(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"c","name":"Control1","type":%q,%s%s}]}`, kind, prog, fields))
}

func TestObservedBoundaryProgIDMatrix(t *testing.T) {
	for _, field := range observedPracticalProperties {
		kind, value := "TextBox", "false"
		switch field {
		case "textAlign":
			value = "2"
		case "scrollBars":
			value = "0"
		case "showDropButtonWhen":
			kind, value = "ComboBox", "0"
		}
		for _, prog := range []struct{ name, source string }{
			{"omitted", ""}, {"empty", `"progId":"",`}, {"space", `"progId":" ",`}, {"whitespace", `"progId":"\t\r\n",`}, {"null", `"progId":null,`},
			{"matching", fmt.Sprintf(`"progId":%q,`, "Forms."+kind+".1")}, {"padded-matching", fmt.Sprintf(`"progId":%q,`, " forms."+kind+".1 ")}, {"custom", `"progId":"Vendor.Custom.1",`},
		} {
			for _, v := range []string{value, "null"} {
				for _, format := range []string{"json", "yaml"} {
					body := observedBoundarySource(kind, prog.source, fmt.Sprintf(`"observed":{%q:%s}`, field, v))
					raw, err := ValidateFormSpecSource(SpecInput{Format: format}, body)
					if err != nil {
						t.Fatal(err)
					}
					var dto FormSpec
					if format == "json" {
						err = json.Unmarshal(body, &dto)
					} else {
						err = yaml.Unmarshal(body, &dto)
					}
					if err != nil {
						t.Fatal(err)
					}
					wantError := prog.name == "custom" && v != "null" && field != "textAlign"
					for _, issues := range [][]ValidationIssue{raw, ValidateFormSpecStrict(dto)} {
						if hasValidationErrors(issues) != wantError {
							t.Fatalf("%s %s %s %s: %+v", format, field, prog.name, v, issues)
						}
						if wantError {
							for _, issue := range issues {
								if issue.Severity == SeverityError && issue.Field != "controls[0].observed."+field {
									t.Fatalf("wrong path: %+v", issue)
								}
							}
						}
					}
					doc, err := ParseFormSpec(SpecInput{Format: format}, body)
					if (err != nil) != wantError {
						t.Fatalf("Parse contract disagreement: %v", err)
					}
					if wantError {
						continue
					}
					for _, outFormat := range []string{"json", "yaml"} {
						encoded, err := MarshalSnapshot(outFormat, doc)
						if err != nil {
							t.Fatal(err)
						}
						retained, err := ParseFormSpec(SpecInput{Format: outFormat}, encoded)
						if err != nil {
							t.Fatal(err)
						}
						encoded, err = json.Marshal(retained.Controls[0])
						if err != nil {
							t.Fatal(err)
						}
						var control map[string]json.RawMessage
						if err := json.Unmarshal(encoded, &control); err != nil {
							t.Fatal(err)
						}
						if _, promoted := control[field]; promoted {
							t.Fatal("snapshot became native intent")
						}
						var observed map[string]json.RawMessage
						if err := json.Unmarshal(control["observed"], &observed); err != nil {
							t.Fatal(err)
						}
						if string(observed[field]) != v {
							t.Fatalf("lost %s %s/%s value %s: %s", field, format, outFormat, v, encoded)
						}
					}
				}
			}
		}
	}
}

func TestObservedBoundaryCanonicalParentAndChild(t *testing.T) {
	for _, format := range []string{"json", "yaml"} {
		for _, parent := range []string{"Observed", "OBSERVED", " observed "} {
			for _, contents := range []string{"null", "42", `{"multiLine":false,"bogus":1}`, `{"MultiLine":null}`} {
				for _, canonical := range []string{"", `"observed":null,`, `"observed":{"multiLine":false},`} {
					body := observedBoundarySource("TextBox", "", canonical+fmt.Sprintf(`%q:%s`, parent, contents))
					issues, err := ValidateFormSpecSource(SpecInput{Format: format}, body)
					if err != nil {
						t.Fatal(err)
					}
					found := false
					for _, issue := range issues {
						if issue.Field == "controls[0]."+parent && issue.Code == "UFV001" && strings.Contains(issue.Suggestion, "canonical observed") {
							found = true
						}
					}
					if !found {
						t.Fatalf("%s parent=%q coexist=%s content=%s: %+v", format, parent, canonical, contents, issues)
					}
					if _, err := ParseFormSpec(SpecInput{Format: format}, body); err == nil {
						t.Fatal("noncanonical parent bypassed parsing")
					}
				}
			}
		}
		for _, field := range observedPracticalProperties {
			kind, value := "TextBox", "false"
			switch field {
			case "textAlign":
				value = "2"
			case "scrollBars":
				value = "0"
			case "showDropButtonWhen":
				kind, value = "ComboBox", "0"
			}
			for _, key := range []string{strings.ToUpper(field[:1]) + field[1:], " " + field + " "} {
				body := observedBoundarySource(kind, `"progId":"Vendor.Custom.1",`, fmt.Sprintf(`"observed":{%q:%s}`, key, value))
				issues, err := ValidateFormSpecSource(SpecInput{Format: format}, body)
				if err != nil {
					t.Fatal(err)
				}
				found := false
				for _, issue := range issues {
					if issue.Field == "controls[0].observed."+key {
						if issue.Code != "UFV001" || !strings.Contains(issue.Suggestion, "canonical") {
							t.Fatalf("spelling error reclassified: %+v", issue)
						}
						found = true
					}
				}
				if !found {
					t.Fatalf("spelling error lost: %+v", issues)
				}
			}
		}
		for _, test := range []struct {
			contents, path string
			valid          bool
		}{
			{"null", "", true}, {`{"multiLine":null}`, "", true}, {"42", "controls[0].observed", false}, {`{"multiLine":false,"bogus":1}`, "controls[0].observed.bogus", false}, {`{"42":false}`, "controls[0].observed.42", false},
		} {
			body := observedBoundarySource("TextBox", "", `"observed":`+test.contents)
			issues, err := ValidateFormSpecSource(SpecInput{Format: format}, body)
			if err != nil {
				t.Fatal(err)
			}
			if hasValidationErrors(issues) == test.valid {
				t.Fatalf("canonical parent control: %+v", issues)
			}
			if !test.valid {
				found := false
				for _, issue := range issues {
					found = found || issue.Field == test.path
				}
				if !found {
					t.Fatalf("wrong canonical path: %+v", issues)
				}
			}
		}
	}
}

func TestObservedBoundaryLegacyAlignmentIsNotAnOverride(t *testing.T) {
	for _, format := range []string{"json", "yaml"} {
		for _, test := range []struct {
			kind, fields, path string
			valid              bool
		}{
			{"TextBox", `"observed":{"textAlign":2}`, "", true},
			{"TextBox", `"observed":{"textAlign":2,"multiLine":false}`, "controls[0].observed.multiLine", false},
			{"TextBox", `"textAlign":2,"observed":{"textAlign":2}`, "controls[0].textAlign", false},
			{"TextBox", `"observed":{"textAlign":99}`, "controls[0].observed.textAlign", false},
			{"TextBox", `"observed":{"textAlign":false}`, "controls[0].observed.textAlign", false},
			{"CommandButton", `"observed":{"textAlign":2}`, "controls[0].observed.textAlign", false},
		} {
			body := observedBoundarySource(test.kind, `"progId":"Vendor.Custom.1",`, test.fields)
			issues, err := ValidateFormSpecSource(SpecInput{Format: format}, body)
			if err != nil {
				t.Fatal(err)
			}
			if hasValidationErrors(issues) == test.valid {
				t.Fatalf("%s %s: %+v", format, test.fields, issues)
			}
			for _, issue := range issues {
				if issue.Severity == SeverityError && issue.Field != test.path {
					t.Fatalf("legacy metadata wrongly gated: %+v", issue)
				}
			}
			_, err = ParseFormSpec(SpecInput{Format: format}, body)
			if (err == nil) != test.valid {
				t.Fatalf("Parse mismatch: %v", err)
			}
		}
	}
}

func TestObservedBoundaryKnownProgIDMismatchStillFails(t *testing.T) {
	body := observedBoundarySource("TextBox", `"progId":"Forms.ComboBox.1",`, `"observed":{"textAlign":2}`)
	for _, format := range []string{"json", "yaml"} {
		raw, err := ValidateFormSpecSource(SpecInput{Format: format}, body)
		if err != nil {
			t.Fatal(err)
		}
		var dto FormSpec
		if err := json.Unmarshal(body, &dto); err != nil {
			t.Fatal(err)
		}
		for _, issues := range [][]ValidationIssue{raw, ValidateFormSpecStrict(dto)} {
			found := false
			for _, issue := range issues {
				found = found || issue.Code == "UFV012" && issue.Field == "controls[0].progId"
			}
			if !found {
				t.Fatalf("known mismatched ProgID accepted: %+v", issues)
			}
		}
	}
}
