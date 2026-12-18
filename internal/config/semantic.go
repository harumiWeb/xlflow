package config

import (
	"fmt"
	"strings"
)

// Validate checks the existing authored-reference configuration contract.
// It does not attest reference enumeration or external namespace coverage.
func (cfg SemanticConfig) Validate() error {
	return validateSemanticReferences(cfg)
}

func validateSemanticReferences(cfg SemanticConfig) error {
	seen := make(map[string]bool, len(cfg.References))
	for i, ref := range cfg.References {
		id := strings.TrimSpace(ref.LibID)
		if len(id) == 38 && id[0] == '{' && id[len(id)-1] == '}' {
			id = id[1 : len(id)-1]
		}
		valid := len(id) == 36
		for j, c := range id {
			if j == 8 || j == 13 || j == 18 || j == 23 {
				valid = valid && c == '-'
				continue
			}
			valid = valid && (c >= '0' && c <= '9' || c >= 'a' && c <= 'f' || c >= 'A' && c <= 'F')
		}
		if strings.TrimSpace(ref.Name) == "" || !valid || ref.Major < 0 || ref.Minor < 0 || ref.LCID < 0 {
			return fmt.Errorf("semantic.references[%d] requires name, GUID libid and non-negative major/minor", i)
		}
		key := strings.ToLower(id)
		if seen[key] {
			return fmt.Errorf("duplicate semantic reference libid: %s", ref.LibID)
		}
		seen[key] = true
	}
	return nil
}

func renderSemanticConfig(cfg SemanticConfig) string {
	var text strings.Builder
	fmt.Fprintf(&text, "[semantic]\n# Completeness of the reference list, not of library namespaces.\nreferences_complete = %t\n", cfg.ReferencesComplete)
	for _, ref := range cfg.References {
		fmt.Fprintf(&text, "\n[[semantic.references]]\nname = %q\nlibid = %q\nmajor = %d\nminor = %d\nlcid = %d\nbroken = %t\n", ref.Name, ref.LibID, ref.Major, ref.Minor, ref.LCID, ref.Broken)
	}
	return text.String()
}
