package cli

import (
	"context"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"

	"github.com/harumiWeb/xlflow/internal/agentskill"
	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/filepull"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/project"
	"github.com/harumiWeb/xlflow/internal/workbookformat"
)

func usesSavedWorkbookInit() bool {
	return runtime.GOOS == "linux" && !isWSL()
}

func setInitCapabilities(capabilities *coordination.Capabilities) {
	if usesSavedWorkbookInit() {
		init := capabilities.Commands["init"]
		init.RequiresExcel = false
		init.DefaultBackend = "file"
		capabilities.Commands["init"] = init
	}
}

func (a *app) initSavedWorkbook(ctx context.Context, workbook, codeSource string, withModule, withSkill bool, agent string, skipUpdateCheck bool) error {
	switch {
	case !strings.EqualFold(filepath.Ext(workbook), workbookformat.ExtXLSM):
		return a.writeFailure("init", output.ExitConfig, "init_excel_required", fmt.Errorf("native Linux init supports saved .xlsm workbooks. Use xlflow init on Windows with Excel for %q", workbook))
	case withModule:
		return a.writeFailure("init", output.ExitConfig, "init_excel_required", fmt.Errorf("--with-module requires Windows Excel. Omit it to initialize from the saved workbook"))
	}
	switch strings.TrimSpace(codeSource) {
	case "", "sidecar":
	case "frm":
		return a.writeFailure("init", output.ExitConfig, "init_excel_required", fmt.Errorf("--userform-code-source frm requires Windows Excel. Use --userform-code-source sidecar for supported saved UserForms"))
	default:
		return a.writeFailure("init", output.ExitConfig, "init_failed", fmt.Errorf("userform code source must be one of frm, sidecar"))
	}
	if bridge := strings.TrimSpace(a.bridge); bridge != "" && !strings.EqualFold(bridge, "auto") {
		return a.writeFailure("init", output.ExitConfig, "init_excel_required", fmt.Errorf("--bridge %s cannot be used with native Linux init. Omit --bridge to initialize from the saved workbook", bridge))
	}
	workbook = workbookArgPath(a.cwd, workbook)
	info, err := os.Stat(workbook)
	if err != nil {
		return a.writeFailure("init", output.ExitConfig, "init_failed", fmt.Errorf("cannot read workbook: %w", err))
	}
	if !info.Mode().IsRegular() {
		return a.writeFailure("init", output.ExitConfig, "init_failed", fmt.Errorf("workbook must be a regular saved .xlsm file: %s", workbook))
	}
	var skillOpts agentskill.InstallOptions
	if withSkill {
		var err error
		skillOpts, err = a.resolveSkillInstallOptions(agent, "", false)
		if err != nil {
			return a.writeFailure("init", output.ExitConfig, "skill_agent_required", err)
		}
	}
	if err := a.writeScaffoldWelcome("init", skipUpdateCheck); err != nil {
		return output.WithExitCode(output.ExitEnvironment, err)
	}

	stage, err := os.MkdirTemp(a.cwd, ".xlflow-init-")
	if err != nil {
		return a.writeFailure("init", output.ExitEnvironment, "init_failed", err)
	}
	defer func() { _ = os.RemoveAll(stage) }()
	result, err := project.Init(stage, workbook)
	if err != nil {
		return a.writeFailure("init", output.ExitConfig, "init_failed", err)
	}
	cfg, err := config.Load(stage)
	if err != nil {
		return a.writeFailure("init", output.ExitConfig, "config_error", err)
	}
	manager, err := a.coordinationManager()
	if err != nil {
		return a.writeFailure("init", output.ExitEnvironment, "coordination_init_failed", err)
	}
	pulled, err := filepull.PullContext(ctx, stage, cfg, workbookArgPath(stage, result.Workbook), filepull.PullOptions{
		Coordination: manager,
		Wait:         a.wait,
		WaitTimeout:  a.waitTimeout,
	})
	if err != nil {
		return a.writeFailure("init", filePullExitCode(err), filePullErrorCode(err), fmt.Errorf("%w. Use a saved .xlsm supported by xlflow pull --backend file or initialize with Windows Excel", err))
	}
	if err := config.UpdateBlankCodePage(filepath.Join(stage, result.ConfigPath), pulled.CodePage); err != nil {
		return a.writeFailure("init", output.ExitEnvironment, "scaffold_codepage_failed", err)
	}
	var skill agentskill.InstallResult
	if withSkill {
		skillOpts.RootDir = stage
		skill, err = agentskill.Install(skillOpts)
		if err != nil {
			return a.writeFailure("init", output.ExitConfig, "skill_install_failed", err)
		}
	}
	if err := a.publishSavedWorkbookInit(ctx, manager, stage, result, skill.Path); err != nil {
		if errors.Is(err, project.ErrScaffoldExists) {
			return a.writeFailure("init", output.ExitConfig, "init_failed", err)
		}
		if errors.Is(err, coordination.ErrSourceTreeBusy) || errors.Is(err, context.Canceled) || errors.Is(err, context.DeadlineExceeded) {
			return a.writeFailure("init", output.ExitEnvironment, filePullErrorCode(err), err)
		}
		return a.writeFailure("init", output.ExitEnvironment, "init_failed", err)
	}

	env := output.New("init")
	env.Workbook = result.Workbook
	env.Source = map[string]any{"created": displayPaths(stage, pulled.Written)}
	env.Pull = map[string]any{"backend": "file", "source": "saved_workbook", "code_page": pulled.CodePage}
	env.Logs = []string{
		"created " + result.ConfigPath,
		"copied workbook to " + result.Workbook,
		"extracted VBA from the saved workbook into source",
		"Type database: built-in DB ok",
	}
	if withSkill {
		env.Logs = append(env.Logs, "installed xlflow skill to "+skill.Path)
	}
	return a.write(env, output.ExitSuccess)
}

func (a *app) publishSavedWorkbookInit(ctx context.Context, manager *coordination.Manager, stage string, result project.InitResult, skillPath string) error {
	identity, err := coordination.NewSourceTreeIdentity(a.cwd, a.cwd)
	if err != nil {
		return err
	}
	if a.wait {
		var cancel context.CancelFunc
		ctx, cancel = context.WithTimeout(ctx, a.waitTimeout)
		defer cancel()
	}
	lease, err := manager.Acquire(ctx, coordination.AcquireRequest{
		Identity:      identity,
		Command:       "init",
		OperationKind: coordination.OperationMutate,
		ResourceScope: coordination.ResourceSourceTree,
		Wait:          a.wait,
	})
	if err != nil {
		return err
	}
	defer func() { _ = lease.Release() }()
	if err := ctx.Err(); err != nil {
		return err
	}
	return project.PublishStagedInit(a.cwd, stage, result, skillPath)
}
