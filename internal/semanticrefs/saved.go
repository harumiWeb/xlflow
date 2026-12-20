package semanticrefs

import (
	"encoding/json"
	"fmt"
	"math"
	"strings"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
)

// ConfigFromSavedInventory selects only exact REGISTERED wire identities.
// Availability remains unknown, not broken. The incomplete list disables
// negative proofs; it does not assert successful installation or VBE binding.
func ConfigFromSavedInventory(input vbaproject.SavedReferenceInventory) (config.SemanticConfig, []string, error) {
	// Revalidate caller-owned projections against their retained raw bytes.
	body, err := json.Marshal(input)
	if err != nil {
		return config.SemanticConfig{}, nil, err
	}
	input, err = vbaproject.DecodeReviewedInventory(body)
	if err != nil {
		return config.SemanticConfig{}, nil, err
	}
	warnings := append([]string(nil), input.Warnings...)
	cfg := config.SemanticConfig{}
	for _, entry := range input.References {
		s := entry.Stored
		if entry.Kind != "REGISTERED" || s == nil || s.Major == nil || s.Minor == nil || s.LCID == nil || *s.Major == 0 || strings.TrimSpace(entry.Name) == "" || s.LibID == "{00000000-0000-0000-0000-000000000000}" || uint64(*s.LCID) > uint64(math.MaxInt) {
			warnings = append(warnings, fmt.Sprintf("saved reference %d (%s) excluded: unsupported kind or unknown/zero identity; coverage remains incomplete", entry.Order, entry.Kind))
			continue
		}
		cfg.References = append(cfg.References, config.SemanticReference{Name: entry.Name, LibID: s.LibID, Major: int(*s.Major), Minor: int(*s.Minor), LCID: int(*s.LCID)})
	}
	if err := cfg.Validate(); err != nil {
		return config.SemanticConfig{}, warnings, err
	}
	if len(cfg.References) == 0 {
		warnings = append(warnings, "saved inventory has no usable exact registered references; no semantic selection can be applied")
	}
	return cfg, warnings, nil
}
