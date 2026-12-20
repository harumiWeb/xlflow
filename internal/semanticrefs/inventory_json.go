package semanticrefs

import (
	"bytes"
	"encoding/json"
	"fmt"

	"github.com/harumiWeb/xlflow/internal/config"
)

// ConfigFromInventoryJSON converts a captured reference list for explicit
// application to project configuration. Production loaders do not automatically
// read this JSON. Unknown identities/locales cannot become exact references.
// Warnings explain every excluded entry; exclusion always disables absence.
// Captured major versions must be positive, including legacy capture shapes;
// explicitly authored TOML major zero remains a separate supported contract.
func ConfigFromInventoryJSON(body []byte) (config.SemanticConfig, []string, error) {
	var input struct {
		SchemaVersion json.RawMessage `json:"schema_version"`
		Complete      bool            `json:"complete"`
		References    []struct {
			Name              string `json:"name"`
			LibID             string `json:"libid"`
			Major             *int   `json:"major"`
			Minor             *int   `json:"minor"`
			LCID              *int   `json:"lcid"`
			Broken            bool   `json:"broken"`
			SourceUnavailable bool   `json:"source_unavailable"`
		} `json:"references"`
	}
	if len(bytes.TrimSpace(body)) == 0 || bytes.Equal(bytes.TrimSpace(body), []byte("null")) {
		return config.SemanticConfig{}, nil, fmt.Errorf("reference inventory must be a JSON object")
	}
	if err := json.Unmarshal(body, &input); err != nil {
		return config.SemanticConfig{}, nil, fmt.Errorf("decode reference inventory: %w", err)
	}
	if len(input.SchemaVersion) > 0 {
		var version int
		if err := json.Unmarshal(input.SchemaVersion, &version); err != nil || version != 1 {
			return config.SemanticConfig{}, nil, fmt.Errorf("unsupported reference inventory schema")
		}
	}
	cfg := config.SemanticConfig{ReferencesComplete: input.Complete}
	var warnings []string
	warn := func(index int, reason string) {
		cfg.ReferencesComplete = false
		warnings = append(warnings, fmt.Sprintf("reference inventory entry %d excluded: %s; reference coverage remains incomplete", index, reason))
	}
	for i, entry := range input.References {
		if entry.SourceUnavailable {
			warn(i, "source is unavailable; exact locale is not established")
			continue
		}
		if entry.Major == nil || entry.Minor == nil || entry.LCID == nil {
			warn(i, "identity version or LCID is null or missing")
			continue
		}
		if *entry.Major <= 0 {
			warn(i, "captured major version must be positive")
			continue
		}
		ref := config.SemanticReference{Name: entry.Name, LibID: entry.LibID, Major: *entry.Major, Minor: *entry.Minor, LCID: *entry.LCID, Broken: entry.Broken}
		if err := (config.SemanticConfig{References: []config.SemanticReference{ref}}).Validate(); err != nil {
			warn(i, "name/GUID/version/locale is invalid")
			continue
		}
		cfg.References = append(cfg.References, ref)
		if entry.Broken {
			cfg.ReferencesComplete = false
			warnings = append(warnings, fmt.Sprintf("reference inventory entry %d is broken; reference coverage remains incomplete", i))
		}
	}
	if len(cfg.References) == 0 {
		cfg.ReferencesComplete = false
		warnings = append(warnings, "reference inventory has no usable exact references; coverage remains incomplete")
	}
	if err := cfg.Validate(); err != nil {
		return config.SemanticConfig{}, warnings, fmt.Errorf("invalid captured reference inventory: %w", err)
	}
	if !input.Complete && len(warnings) == 0 {
		warnings = append(warnings, "captured reference list is incomplete; namespace absence is disabled")
	}
	// Preserve names and array order; matching belongs to typedb. Source
	// locators and source_error text never enter project configuration.
	return cfg, warnings, nil
}
