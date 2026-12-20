package spec

import (
	"bytes"
	"encoding/json"
	"fmt"
	"strings"

	"gopkg.in/yaml.v3"
)

// These snapshot fields retain null presence separately from the typed pointer.
// They never override authored settings or introduce property removal.
var observedPracticalProperties = []string{"textAlign", "multiLine", "enterKeyBehavior", "scrollBars", "wordWrap", "showDropButtonWhen"}

// Legacy textAlign observations were accepted independently of the authoring
// ProgID gate. Retain that metadata without allowing a native override. The
// five new observed properties keep their concrete-value ProgID requirement.
func observedPropertyRequiresProgID(name string) bool {
	return name != "textAlign"
}

func canonicalObservedPracticalKey(key string) string {
	for _, name := range observedPracticalProperties {
		if strings.EqualFold(strings.TrimSpace(key), name) {
			return name
		}
	}
	return ""
}

func checkObservedPracticalKey(key string) error {
	if name := canonicalObservedPracticalKey(key); name != "" && name != key {
		return fmt.Errorf("observed property %q must use canonical spelling %q", key, name)
	}
	return nil
}

func (control *FormSpecObservedControl) UnmarshalJSON(body []byte) error {
	type alias FormSpecObservedControl
	var decoded alias
	var properties map[string]json.RawMessage
	if err := json.Unmarshal(body, &properties); err != nil {
		return err
	}
	for key, value := range properties {
		if err := checkObservedPracticalKey(key); err != nil {
			return err
		}
		if bytes.Equal(bytes.TrimSpace(value), []byte("null")) {
			for _, name := range observedPracticalProperties {
				if strings.EqualFold(key, name) {
					if decoded.nullProperties == nil {
						decoded.nullProperties = map[string]bool{}
					}
					decoded.nullProperties[name] = true
				}
			}
		}
	}
	if err := json.Unmarshal(body, &decoded); err != nil {
		return err
	}
	*control = FormSpecObservedControl(decoded)
	return nil
}

func (control *FormSpecObservedControl) UnmarshalYAML(node *yaml.Node) error {
	type alias FormSpecObservedControl
	var decoded alias
	var properties map[string]any
	if err := node.Decode(&properties); err != nil {
		return err
	}
	for key, value := range properties {
		if err := checkObservedPracticalKey(key); err != nil {
			return err
		}
		if value != nil {
			continue
		}
		for _, name := range observedPracticalProperties {
			if key == name {
				if decoded.nullProperties == nil {
					decoded.nullProperties = map[string]bool{}
				}
				decoded.nullProperties[name] = true
			}
		}
	}
	if err := node.Decode(&decoded); err != nil {
		return err
	}
	*control = FormSpecObservedControl(decoded)
	return nil
}
