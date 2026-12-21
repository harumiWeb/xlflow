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

func TestMigrationFormsRequestUnsupportedMappingHasNoLocalFallback(t *testing.T) {
	a, cfg, _, items := migrationFixture(t, "sidecar")
	t.Setenv("LOCALAPPDATA", t.TempDir())
	manager, err := coordination.NewDefaultManager()
	if err != nil {
		t.Fatal(err)
	}
	requests, err := migrationSourceRequests(a.cwd, cfg)
	if err != nil {
		t.Fatal(err)
	}
	forms, err := coordination.NewSourceTreeIdentity(a.cwd, cfg.Src.Forms)
	if err != nil {
		t.Fatal(err)
	}
	found := false
	for _, req := range requests {
		if req.Identity.LockID != forms.LockID {
			continue
		}
		found = true
		// Lexical rejection only: never resolve, contact or open this UNC name.
		req.Identity.CanonicalPath = `\\uncontacted-test-host\share\forms`
		lease, e := manager.Acquire(t.Context(), req)
		if e == nil {
			_ = lease.Release()
			t.Fatal("unsupported forms mapping admitted")
		}
		if !strings.Contains(e.Error(), "local Windows drive path") || errors.Is(e, coordination.ErrSourceTreeBusy) {
			t.Fatal(e)
		}
	}
	if !found {
		t.Fatal("forms request missing")
	}
	entries, err := os.ReadDir(manager.StateDir())
	if err != nil || len(entries) != 0 {
		t.Fatal("local fallback markers created", entries, err)
	}
	migrationNoOutputs(t, items)
}
