package cli

import (
	"bytes"
	"errors"
	"fmt"
	"maps"
	"os"
	"path/filepath"
	"slices"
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

// Build the complete hierarchy before admission: no upgrades or duplicate keys.
func migrationSourceRequests(root string, cfg config.Config) ([]coordination.AcquireRequest, error) {
	roots := []string{workbookArgPath(root, cfg.Src.Forms)}
	if cfg.UserForm.CodeSource != "sidecar" {
		roots = append(roots, root)
	}
	requests := map[string]coordination.AcquireRequest{}
	for _, path := range roots {
		identity, err := coordination.NewSourceTreeIdentity(root, path)
		if err != nil {
			return nil, err
		}
		for i, key := range coordination.SourceTreeLockHierarchy(identity) {
			if prior, ok := requests[key.LockID]; ok && !prior.Shared {
				continue
			}
			requests[key.LockID] = coordination.AcquireRequest{Identity: key, Command: "form.migrate.sidecar", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceSourceTree, Shared: i != 0, Wait: false}
		}
	}
	result := make([]coordination.AcquireRequest, 0, len(requests))
	for _, id := range slices.Sorted(maps.Keys(requests)) {
		result = append(result, requests[id])
	}
	return result, nil
}

func (a *app) releaseMigrationSources() {
	for i := len(a.migrationSources) - 1; i >= 0; i-- {
		_ = a.migrationSources[i].Release()
	}
	a.migrationSources = nil
}

// Keep ordered source grants separate from the workbook grants sent to Designer.
// Admission failure rendering also releases these before draining warnings.
func (a *app) withMigrationAdmission(cmd *cobra.Command, cfg config.Config, run func()) error {
	fail := func(err error) error {
		return a.writeFailure("form migrate sidecar", output.ExitEnvironment, "form_migrate_failed", err)
	}
	requests, err := migrationSourceRequests(a.cwd, cfg)
	if err != nil {
		return fail(err)
	}
	manager, err := a.coordinationManager()
	if err != nil {
		return fail(err)
	}
	defer a.releaseMigrationSources()
	for _, req := range requests {
		lease, err := manager.Acquire(cmd.Context(), req)
		if err != nil {
			return fail(fmt.Errorf("migration source admission for %s: %w", req.Identity.CanonicalPath, err))
		}
		a.migrationSources = append(a.migrationSources, lease)
	}
	return a.withWorkbookCoordination(cmd.Context(), "form.migrate.sidecar", []string{workbookArgPath(a.cwd, cfg.Excel.Path)}, func() error { run(); return nil })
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
	if cfg.UserForm.CodeSource != "sidecar" {
		if err := checkMigrationConfigPrerequisites(filepath.Join(a.cwd, config.FileName)); err != nil {
			return nil, nil, nil, err
		}
	}
	return a.writeUserFormSidecarMigrationContext(ctx, cfg.UserForm.CodeSource, items, overwrite)
}
