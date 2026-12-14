package cli

import (
	"fmt"
	"strings"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
)

// rejectUnavailableExecution runs before command wrappers acquire leases or
// commands prepare source/workbook changes. Linux retains its established
// validation order; native macOS has no Windows delegation or Excel runtime.
func (a *app) rejectUnavailableExecution(cmd *cobra.Command) error {
	if hostOS() != "darwin" || isGeneratedCobraCommand(cmd) {
		return nil
	}
	d, err := coordination.LookupCLI(cmd.CommandPath())
	if err != nil {
		return nil // requireCoordinationPolicy owns this error.
	}
	requiresExcel := d.RequiresExcel
	switch d.ID {
	case "new", "init", "doctor":
		requiresExcel = false
	case "pull", "push":
		backend, _ := commandFlagString(cmd, "backend")
		requiresExcel = strings.EqualFold(backend, "excel") || (strings.EqualFold(backend, "auto") && boolFlag(cmd, "session"))
		// Keep portable backend argument conflicts ahead of host availability.
		if d.ID == "push" && boolFlag(cmd, "preserve-designer") {
			requiresExcel = false
		}
	case "inspect.workbook", "inspect.sheets", "inspect.range", "inspect.used-range", "inspect.cell":
		requiresExcel = boolFlag(cmd, "session")
	case "build":
		requiresExcel = !buildDryRun(cmd)
	case "module.install":
		requiresExcel = boolFlag(cmd, "push")
	}
	if !requiresExcel {
		return nil
	}
	return a.writeFailure(coordinationCommandName(cmd), output.ExitEnvironment, "environment",
		fmt.Errorf("this command requires native Windows Excel; macOS supports local file workflows only (Windows delegation is available only from WSL)"))
}

func boolFlag(cmd *cobra.Command, name string) bool {
	if cmd.Flags().Lookup(name) == nil {
		return false
	}
	value, _ := cmd.Flags().GetBool(name)
	return value
}
