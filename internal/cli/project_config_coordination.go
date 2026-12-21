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
	"github.com/harumiWeb/xlflow/internal/vba/sourceencoding"
)

type projectConfigLeaseAcquirer func(*cobra.Command, string, coordination.CommandID) (func(), error)

// Coordinate exactly the selected configuration's parent, not its workbook or
// forms directory. Production acquisition never falls back to a local manager.
func (a *app) acquireProjectConfigLease(cmd *cobra.Command, root string, command coordination.CommandID) (func(), error) {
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
	return func() { _ = lease.Release() }, nil
}

func (a *app) commitPreparedSidecars(cmd *cobra.Command, original []byte, cfg config.Config, target string, items []formMigrationFile, overwrite bool) ([]string, []string, []string, error) {
	return a.commitPreparedSidecarsWithAcquire(cmd, original, cfg, target, items, overwrite, a.acquireProjectConfigLease)
}

func (a *app) commitPreparedSidecarsWithAcquire(cmd *cobra.Command, original []byte, cfg config.Config, target string, items []formMigrationFile, overwrite bool, acquire projectConfigLeaseAcquirer) ([]string, []string, []string, error) {
	ctx := cmd.Context()
	if err := ctx.Err(); err != nil {
		return nil, nil, nil, err
	}
	// Designer inspection has finished. The CLI wrapper can still own a
	// workbook lease: end it before source admission to avoid reverse nesting
	// against file push's source-then-workbook publication order.
	a.activeLeases.Release()
	if cfg.UserForm.CodeSource != "sidecar" {
		release, err := acquire(cmd, a.cwd, "form.migrate.sidecar")
		if err != nil {
			return nil, nil, nil, err
		}
		defer release()
	}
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
