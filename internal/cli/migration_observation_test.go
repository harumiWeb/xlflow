package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
)

func TestMigrationConfigObservationRefusesUnverifiedState(t *testing.T) {
	for _, state := range []string{"path-before", "handle-before", "handle-after", "path-after-close", "unreadable"} {
		t.Run(state, func(t *testing.T) {
			path := filepath.Join(t.TempDir(), config.FileName)
			before := []byte("[userform]\ncode_source = \"frm\"\n")
			after := config.WithSidecarCodeSource(before)
			if err := os.WriteFile(path, before, 0o600); err != nil {
				t.Fatal(err)
			}
			if state == "unreadable" {
				// Own fixture path only; simulate inaccessible observation without
				// changing privileges, a user/parent ACL or another principal.
				if err := os.Remove(path); err != nil {
					t.Fatal(err)
				}
			}
			paths, handles := 0, 0
			got := observeMigrationConfig(path, before, after, after, func() bool {
				paths++
				if state == "path-before" && paths == 1 || state == "path-after-close" && paths == 2 {
					return false
				}
				return true
			}, func(migrationConfigFile) bool {
				handles++
				if state == "handle-before" && handles == 1 || state == "handle-after" && handles == 2 {
					return false
				}
				return true
			})
			if got != migrationUnknown {
				t.Fatal("unverified observation classified as known", got)
			}
			if state != "unreadable" {
				body, err := os.ReadFile(path)
				if err != nil || !bytes.Equal(body, before) {
					t.Fatal("observation changed configuration", err)
				}
			}
		})
	}
}
