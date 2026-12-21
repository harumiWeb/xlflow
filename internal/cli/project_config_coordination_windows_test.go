package cli

import (
	"bytes"
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
)

func TestPreparedSidecarsWindowsUnsupportedMappingHasNoLocalFallback(t *testing.T) {
	a, cfg, original, items := migrationFixture(t, "frm")
	t.Setenv("LOCALAPPDATA", t.TempDir())
	manager, err := coordination.NewDefaultManager()
	if err != nil {
		t.Fatal(err)
	}
	id, err := coordination.NewSourceTreeIdentity(a.cwd, a.cwd)
	if err != nil {
		t.Fatal(err)
	}
	// Exercise the real default manager's lexical UNC rejection directly,
	// without resolving or opening any UNC path, drive or shared namespace.
	id.CanonicalPath = `\\uncontacted-test-host\share\project`
	calls := 0
	_, _, _, err = a.commitPreparedSidecarsWithAcquire(migrationCommand(t), original, cfg, "", items, false, func(cmd *cobra.Command, root string, command coordination.CommandID) (func(), error) {
		calls++
		lease, acquireErr := manager.Acquire(cmd.Context(), coordination.AcquireRequest{Identity: id, Command: command, OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceSourceTree})
		if acquireErr != nil {
			return nil, acquireErr
		}
		return func() { _ = lease.Release() }, nil
	})
	if err == nil || !strings.Contains(err.Error(), "local Windows drive path") || errors.Is(err, coordination.ErrSourceTreeBusy) || calls != 1 {
		t.Fatalf("unsupported mapping was not refused once: %v calls=%d", err, calls)
	}
	entries, err := os.ReadDir(manager.StateDir())
	if err != nil || len(entries) != 0 {
		t.Fatal("fell back to local lease files", entries, err)
	}
	migrationNoOutputs(t, items)
	after, err := os.ReadFile(filepath.Join(a.cwd, config.FileName))
	if err != nil || !bytes.Equal(original, after) {
		t.Fatal("unsupported switch changed configuration", err)
	}
}
