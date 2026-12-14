package coordination

import (
	"errors"
	"fmt"
)

// CleanupError is operational failure, not retryable contention. During retains
// the original acquisition failure without making it an errors.Is busy match.
type CleanupError struct {
	Marker string
	Cause  error
	During error
}

func (e *CleanupError) Error() string {
	if e.During != nil {
		return fmt.Sprintf("%v; coordination cleanup failed for %s: %v", e.During, e.Marker, e.Cause)
	}
	return fmt.Sprintf("coordination cleanup failed for %s: %v", e.Marker, e.Cause)
}
func (e *CleanupError) Unwrap() error { return e.Cause }

func (m *Manager) recordCleanup(err error) {
	if err == nil {
		return
	}
	var cleanup *CleanupError
	if !errors.As(err, &cleanup) {
		return
	}
	m.cleanupMu.Lock()
	m.cleanupErrors = append(m.cleanupErrors, cleanup)
	m.cleanupMu.Unlock()
}

func cleanupWarnings(failures []*CleanupError) []map[string]any {
	warnings := make([]map[string]any, 0, len(failures))
	for _, failure := range failures {
		warnings = append(warnings, map[string]any{"code": "coordination_cleanup_failed", "marker": failure.Marker, "message": failure.Error()})
	}
	return warnings
}

// CleanupWarnings exposes release failures even to direct library callers.
// The manager retains them until the owning result renderer drains them.
func (m *Manager) CleanupWarnings() []map[string]any {
	if m == nil {
		return nil
	}
	m.cleanupMu.Lock()
	defer m.cleanupMu.Unlock()
	return cleanupWarnings(m.cleanupErrors)
}

func (m *Manager) DrainCleanupWarnings() []map[string]any {
	if m == nil {
		return nil
	}
	m.cleanupMu.Lock()
	defer m.cleanupMu.Unlock()
	warnings := cleanupWarnings(m.cleanupErrors)
	m.cleanupErrors = nil
	return warnings
}

func (s *LeaseSet) Release() {
	if s != nil {
		for _, lease := range s.leases {
			_ = lease.Release()
		}
	}
}

func (l *Lease) DrainCleanupWarnings() []map[string]any {
	if l == nil {
		return nil
	}
	return l.manager.DrainCleanupWarnings()
}
