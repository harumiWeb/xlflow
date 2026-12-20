package cli

import (
	"context"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/agentskill"
	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
	packpkg "github.com/harumiWeb/xlflow/internal/pack"
	"github.com/harumiWeb/xlflow/internal/pack/ovba"
	"github.com/harumiWeb/xlflow/internal/project"
	"github.com/harumiWeb/xlflow/internal/workbookformat"
)

func (a *app) newFileWorkbook(ctx context.Context, name string, codePage uint16, withSkill bool, agent string, skipUpdateCheck bool, plain bool) error {
	workbook, err := workbookformat.NormalizeProjectWorkbookName(name)
	if err != nil || !strings.EqualFold(filepath.Ext(workbook), workbookformat.ExtXLSM) {
		return a.writeFailure("new", output.ExitConfig, "new_unsupported_workbook_format", fmt.Errorf("local file-backend new creates .xlsm workbooks. Omit the extension or use .xlsm. Use xlflow new on Windows with Excel for add-ins or binary workbooks"))
	}
	if bridge := strings.TrimSpace(a.bridge); bridge != "" && !strings.EqualFold(bridge, "auto") {
		return a.writeFailure("new", output.ExitConfig, "new_excel_required", fmt.Errorf("--bridge %s cannot be used with local file-backend new. Omit --bridge to create the workbook with the file backend", bridge))
	}
	if _, err := ovba.EncodeMBCS("", codePage); err != nil {
		return a.writeFailure("new", output.ExitConfig, "new_unsupported_code_page", fmt.Errorf("unsupported VBA code page %d. Use --code-page 1252 or 932, or another code page supported by xlflow pack --blank", codePage))
	}

	var skillOpts agentskill.InstallOptions
	if withSkill {
		skillOpts, err = a.resolveSkillInstallOptions(agent, "", false)
		if err != nil {
			return a.writeFailure("new", output.ExitConfig, "skill_agent_required", err)
		}
	}
	if err := a.writeScaffoldWelcome("new", skipUpdateCheck); err != nil {
		return output.WithExitCode(output.ExitEnvironment, err)
	}
	stage, err := os.MkdirTemp(a.cwd, ".xlflow-new-")
	if err != nil {
		return a.writeFailure("new", output.ExitEnvironment, "new_failed", err)
	}
	defer func() { _ = os.RemoveAll(stage) }()

	result, err := project.StageNewSourcesWithOptions(stage, workbook, project.NewOptions{Plain: plain})
	if err != nil {
		return a.writeFailure("new", output.ExitEnvironment, "new_failed", err)
	}
	if err := config.UpdateBlankCodePage(filepath.Join(stage, result.ConfigPath), codePage); err != nil {
		return a.writeFailure("new", output.ExitEnvironment, "scaffold_codepage_failed", err)
	}
	cfg, err := config.Load(stage)
	if err != nil {
		return a.writeFailure("new", output.ExitEnvironment, "config_error", err)
	}
	sources, err := collectPackSourceModulesForMode(stage, cfg, true)
	if err != nil {
		return a.writeFailure("new", output.ExitEnvironment, "new_failed", err)
	}
	workbookBytes, _, err := packpkg.BuildBlankWorkbook(sources, packpkg.BlankOptions{CodePage: cfg.Pack.Blank.CodePage})
	if err != nil {
		return a.writeFailure("new", output.ExitEnvironment, "new_failed", err)
	}
	if err := os.WriteFile(workbookArgPath(stage, result.Workbook), workbookBytes, 0o644); err != nil {
		return a.writeFailure("new", output.ExitEnvironment, "new_failed", err)
	}
	var skill agentskill.InstallResult
	if withSkill {
		skillOpts.RootDir = stage
		skill, err = agentskill.Install(skillOpts)
		if err != nil {
			return a.writeFailure("new", output.ExitConfig, "skill_install_failed", err)
		}
	}
	manager, err := a.coordinationManager()
	if err != nil {
		return a.writeFailure("new", output.ExitEnvironment, "coordination_init_failed", err)
	}
	if err := a.publishFileScaffold(ctx, manager, "new", stage, result, skill.Path); err != nil {
		switch {
		case errors.Is(err, project.ErrScaffoldExists):
			return a.writeFailure("new", output.ExitConfig, "new_failed", err)
		case errors.Is(err, coordination.ErrSourceTreeBusy), errors.Is(err, context.Canceled), errors.Is(err, context.DeadlineExceeded):
			return a.writeFailure("new", output.ExitEnvironment, filePullErrorCode(err), err)
		default:
			return a.writeFailure("new", output.ExitEnvironment, "new_failed", err)
		}
	}

	env := output.New("new")
	env.Workbook = result.Workbook
	env.Output = map[string]any{
		"path":           result.Workbook,
		"format":         "xlsm",
		"backend":        "file",
		"code_page":      cfg.Pack.Blank.CodePage,
		"vbe_validation": "not_performed",
	}
	env.Logs = []string{
		"created " + result.ConfigPath,
		"created " + result.Workbook + " with the scaffolded VBA source",
		"VBE validation: not performed",
		"Type database: built-in DB ok",
		"Review saved references before configuring semantic scope: xlflow inspect references --path " + result.Workbook + " --out references.json",
	}
	if withSkill {
		env.Logs = append(env.Logs, "installed xlflow skill to "+skill.Path)
	}
	return a.write(env, output.ExitSuccess)
}
