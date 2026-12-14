package excel

import (
	"encoding/json"

	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
)

func appendCleanupWarnings(env *output.Envelope, warnings []map[string]any) {
	if env == nil || len(warnings) == 0 {
		return
	}
	var existing []any
	if body, err := json.Marshal(env.Warnings); err == nil {
		_ = json.Unmarshal(body, &existing)
	}
	for _, warning := range warnings {
		existing = append(existing, warning)
	}
	env.Warnings = existing
}

func releaseLeaseInto(lease *coordination.Lease, env *output.Envelope) {
	if lease == nil {
		return
	}
	_ = lease.Release()
	appendCleanupWarnings(env, lease.DrainCleanupWarnings())
}

func envelopeWarningMaps(warnings any) []map[string]any {
	var result []map[string]any
	if body, err := json.Marshal(warnings); err == nil {
		_ = json.Unmarshal(body, &result)
	}
	return result
}
