package cli

import (
	"bytes"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/vba/sourceencoding"
)

// Coordinate exactly the selected configuration's parent, not its workbook or
// forms directory. Production acquisition never falls back to a local manager.
func (a *app) acquireProjectConfigLease(cmd *cobra.Command, root string, command coordination.CommandID) (func(), error) {
	lease, err := a.projectConfigLease(cmd, root, command)
	if err != nil {
		return nil, err
	}
	return func() { _ = lease.Release() }, nil
}

func (a *app) projectConfigLease(cmd *cobra.Command, root string, command coordination.CommandID) (*coordination.Lease, error) {
	manager, err := a.coordinationManager()
	if err != nil {
		return nil, err
	}
	identity, err := coordination.NewSourceTreeIdentity(root, root)
	if err != nil {
		return nil, err
	}
	lease, err := manager.Acquire(cmd.Context(), coordination.AcquireRequest{Identity: identity, Command: command, OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceSourceTree, Wait: false})
	if err != nil {
		return nil, err
	}
	return lease, nil
}

// The callback must not render: it retains workbook exclusion through rollback.
// Admission failures use terminal cleanup to release the outer source grant
// before draining warnings. Designer receives only the inner workbook grants.
func (a *app) withMigrationAdmission(cmd *cobra.Command, cfg config.Config, run func()) error {
	const id = "form.migrate.sidecar"
	previous := a.activeLeases
	defer func() { a.activeLeases = previous }()
	if cfg.UserForm.CodeSource != "sidecar" {
		source, err := a.projectConfigLease(cmd, a.cwd, id)
		if err != nil {
			return a.writeFailure("form migrate sidecar", output.ExitEnvironment, "form_migrate_failed", err)
		}
		defer func() { _ = source.Release() }()
		a.activeLeases = coordination.NewLeaseSet(source)
	}
	return a.withWorkbookCoordination(cmd.Context(), id, []string{workbookArgPath(a.cwd, cfg.Excel.Path)}, func() error {
		run()
		return nil
	})
}

func (a *app) commitPreparedSidecarsLocked(cmd *cobra.Command, original []byte, cfg config.Config, target string, items []formMigrationFile, overwrite bool) ([]string, []string, []string, error) {
	ctx := cmd.Context()
	if err := ctx.Err(); err != nil {
		return nil, nil, nil, err
	}
	latest, err := os.ReadFile(filepath.Join(a.cwd, config.FileName))
	if err != nil {
		return nil, nil, nil, err
	}
	if !bytes.Equal(original, latest) {
		return nil, nil, nil, fmt.Errorf("%w: configuration changed during inspection; retry", errFormMigrateConflict)
	}
	current, err := config.Load(a.cwd)
	if err != nil && errors.Is(err, config.ErrInvalidExcelBridge) && a.hasValidBridgeOverride() {
		current, err = config.LoadAllowInvalidExcelBridge(a.cwd)
	}
	if err != nil {
		return nil, nil, nil, err
	}
	if current.UserForm.CodeSource != cfg.UserForm.CodeSource || current.Excel.Path != cfg.Excel.Path || current.Excel.Bridge != cfg.Excel.Bridge || current.Src.Forms != cfg.Src.Forms {
		return nil, nil, nil, fmt.Errorf("%w: migration configuration changed", errFormMigrateConflict)
	}
	cfg = current
	if _, err := sourceencoding.Check(ctx, sourceEncodingOptions(a.cwd, cfg, nil)); err != nil {
		return nil, nil, nil, fmt.Errorf("%w: source encoding preflight changed: %w", errFormMigrateConflict, err)
	}
	if err := a.rejectStaleSourceForFormMigration(cfg); err != nil {
		return nil, nil, nil, err
	}
	fresh, err := a.readSidecarCandidates(cfg, target, overwrite)
	if err != nil {
		return nil, nil, nil, err
	}
	if len(fresh) != len(items) {
		return nil, nil, nil, fmt.Errorf("%w: migration candidates changed", errFormMigrateConflict)
	}
	for i, v := range fresh {
		old := items[i]
		if v.Name != old.Name || v.FRMPath != old.FRMPath || v.FRXPath != old.FRXPath || v.CodePath != old.CodePath || v.SpecPath != old.SpecPath || v.Code != old.Code {
			return nil, nil, nil, fmt.Errorf("%w: migration source changed", errFormMigrateConflict)
		}
		name, err := userFormVBNameFromFRM(v.FRMPath)
		if err != nil || !strings.EqualFold(name, v.Name) {
			return nil, nil, nil, fmt.Errorf("%w: migration form identity changed for %s", errFormMigrateConflict, v.Name)
		}
	}
	return a.writeUserFormSidecarMigrationContext(ctx, cfg.UserForm.CodeSource, items, overwrite)
}
