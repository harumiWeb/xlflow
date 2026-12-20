package spec

import (
	"encoding/json"
	"fmt"
	"reflect"
	"strings"
	"testing"
)

func TestReviewRawAndTypedCustomProgIDAgree(t *testing.T) {
	for _, test := range []struct{ kind, field, value string }{
		{"TextBox", "multiLine", "false"}, {"TextBox", "enterKeyBehavior", "true"}, {"TextBox", "wordWrap", "false"}, {"TextBox", "scrollBars", "0"}, {"ComboBox", "showDropButtonWhen", "0"},
		{"TextBox", "font", `{"bold":false}`}, {"TextBox", "foreColor", `{"kind":"rgb","value":"#000000"}`}, {"TextBox", "backColor", `{"kind":"rgb","value":"#FFFFFF"}`}, {"TextBox", "textAlign", "1"}, {"TextBox", "borderStyle", "0"},
	} {
		for _, prog := range []string{"Vendor.Custom.1", "Forms." + test.kind + ".1", ""} {
			source := fmt.Sprintf(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"c","name":"Control1","type":%q,"progId":%q,%q:%s}]}`, test.kind, prog, test.field, test.value)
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
				strict := ValidateFormSpecStrict(doc)
				wantError := prog == "Vendor.Custom.1"
				for _, issues := range [][]ValidationIssue{raw, strict} {
					if hasValidationErrors(issues) != wantError {
						t.Fatalf("%s %s.%s prog=%s: %+v", format, test.kind, test.field, prog, issues)
					}
					if wantError {
						found := false
						for _, issue := range issues {
							found = found || issue.Field == "controls[0]."+test.field
						}
						if !found {
							t.Fatalf("missing property path: %+v", issues)
						}
					}
				}
			}
		}
	}
}

func TestReviewObservedPracticalValuesSurviveWithoutPromotion(t *testing.T) {
	for _, test := range []struct{ kind, field, value string }{
		{"TextBox", "multiLine", "false"}, {"TextBox", "enterKeyBehavior", "false"}, {"TextBox", "scrollBars", "0"}, {"TextBox", "wordWrap", "false"}, {"ComboBox", "showDropButtonWhen", "0"}, {"TextBox", "textAlign", "1"},
	} {
		for _, value := range []string{test.value, "null"} {
			source := fmt.Sprintf(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"c","name":"Control1","type":%q,"observed":{%q:%s,"properties":{"Vendor":"keep"}}}]}`, test.kind, test.field, value)
			for _, format := range []string{"json", "yaml"} {
				body := []byte(source)
				for cycle := range 3 {
					inputFormat := format
					if cycle == 0 {
						inputFormat = "json"
					}
					doc, err := ParseFormSpec(SpecInput{Format: inputFormat}, body)
					if err != nil {
						t.Fatal(err)
					}
					encoded, err := json.Marshal(doc)
					if err != nil {
						t.Fatal(err)
					}
					var raw map[string]any
					if err := json.Unmarshal(encoded, &raw); err != nil {
						t.Fatal(err)
					}
					control := raw["controls"].([]any)[0].(map[string]any)
					observed, _ := control["observed"].(map[string]any)
					var want any
					if err := json.Unmarshal([]byte(value), &want); err != nil {
						t.Fatal(err)
					}
					got, present := observed[test.field]
					if !present || !reflect.DeepEqual(got, want) {
						t.Fatalf("%s cycle%d observed.%s=%s lost: %s", format, cycle, test.field, value, encoded)
					}
					if _, present := control[test.field]; present {
						t.Fatal("observation promoted into authoring")
					}
					if observed["properties"].(map[string]any)["Vendor"] != "keep" {
						t.Fatal("unrelated observation lost")
					}
					body, err = MarshalSnapshot(format, doc)
					if err != nil {
						t.Fatal(err)
					}
				}
			}
		}
	}
}

func TestReviewEnterDescriptionIncludesBothBooleanConditions(t *testing.T) {
	property, _ := LookupControlProperty("TextBox", "enterKeyBehavior")
	for _, text := range []string{"MultiLine is true", "EnterKeyBehavior is true", "otherwise Enter moves focus"} {
		if !strings.Contains(property.Description, text) {
			t.Fatalf("missing %q: %s", text, property.Description)
		}
	}
}

func TestReviewObservedNullOnlyAndAbsenceStayDistinct(t *testing.T) {
	for _, field := range observedPracticalProperties {
		kind := "TextBox"
		if field == "showDropButtonWhen" {
			kind = "ComboBox"
		}
		source := fmt.Sprintf(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"c","type":%q,"name":"Control1","observed":{%q:null}},{"id":"other","type":%q,"name":"Other"}]}`, kind, field, kind)
		for _, format := range []string{"json", "yaml"} {
			doc, err := ParseFormSpec(SpecInput{Format: "json"}, []byte(source))
			if err != nil {
				t.Fatal(err)
			}
			body, err := MarshalSnapshot(format, doc)
			if err != nil {
				t.Fatal(err)
			}
			doc, err = ParseFormSpec(SpecInput{Format: format}, body)
			if err != nil {
				t.Fatal(err)
			}
			if doc.Controls[0].Observed == nil || doc.Controls[1].Observed != nil {
				t.Fatalf("%s %s null/absent conflated: %s", format, field, body)
			}
		}
	}
}

func TestReviewObservedValidationDoesNotBypassTypedOrSourceContract(t *testing.T) {
	for _, test := range []struct{ kind, field, value string }{
		{"TextBox", "scrollBars", "4"}, {"ComboBox", "showDropButtonWhen", "3"}, {"TextBox", "textAlign", "0"}, {"ComboBox", "multiLine", "false"}, {"TextBox", "wordWrap", `"false"`}, {"TextBox", "unknownSetting", "0"},
	} {
		source := fmt.Sprintf(`{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"Main"},"controls":[{"id":"c","name":"Control1","type":%q,"observed":{%q:%s}}]}`, test.kind, test.field, test.value)
		issues, err := ValidateFormSpecSource(SpecInput{Format: "json"}, []byte(source))
		if err != nil {
			t.Fatal(err)
		}
		if !hasValidationErrors(issues) {
			t.Fatalf("accepted observed.%s=%s", test.field, test.value)
		}
		found := false
		for _, issue := range issues {
			found = found || issue.Field == "controls[0].observed."+test.field
		}
		if !found {
			t.Fatalf("exact observed path missing: %+v", issues)
		}
		if test.field != "unknownSetting" && test.value != `"false"` {
			var doc FormSpec
			if err := json.Unmarshal([]byte(source), &doc); err != nil {
				t.Fatal(err)
			}
			if !hasValidationErrors(ValidateFormSpecStrict(doc)) {
				t.Fatal("typed observed validation disagrees")
			}
		}
	}
}
