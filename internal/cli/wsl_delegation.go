package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"os/signal"
	"runtime"
	"strings"
	"time"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/wsl"
)

var (
	isWSL                    = wsl.IsWSL
	wslDistroName            = wsl.DistroName
	resolveWindowsExecutable = wsl.ResolveWindowsExecutable
	translateWSLPath         = wsl.ToWindowsPath
	translateWSLArgs         = wsl.TranslateArgs
	newDelegatedCommand      = exec.CommandContext
	hostOS                   = func() string { return runtime.GOOS }
	checkWSLInterop          = wsl.CheckInterop
)

var delegatedTopLevelCommands = map[string]struct{}{
	"attach":       {},
	"check":        {},
	"doctor":       {},
	"edit":         {},
	"export-image": {},
	"form":         {},
	"init":         {},
	"list":         {},
	"macros":       {},
	"new":          {},
	"process":      {},
	"pull":         {},
	"push":         {},
	"recovery":     {},
	"rollback":     {},
	"run":          {},
	"runner":       {},
	"save":         {},
	"session":      {},
	"status":       {},
	"test":         {},
	"type":         {},
	"ui":           {},
}

var errWSLDelegated = errors.New("wsl delegated command completed")

func (a *app) delegateWSLCommand(cmd *cobra.Command) error {
	if topLevelCommandName(cmd) == "lsp" && boolFlag(cmd, "portable-only") {
		requested, err := delegationRequested(cmd)
		if err != nil {
			return a.writeFailure("lsp", output.ExitConfig, "lsp_args_invalid", err)
		}
		if requested {
			return a.writeFailure("lsp", output.ExitConfig, "lsp_args_invalid", fmt.Errorf("--portable-only cannot be combined with --wsl or XLFLOW_WSL=1; use --wsl=false for local execution"))
		}
		return nil
	}
	requested, err := delegationRequested(cmd)
	if err != nil {
		return a.writeFailure(topLevelCommandName(cmd), output.ExitConfig, "wsl_args_invalid", err)
	}
	if !requested || (hostOS() != "darwin" && strings.TrimSpace(os.Getenv(wsl.EnvDelegated)) != "") || isGeneratedCobraCommand(cmd) {
		return nil
	}
	topLevel := topLevelCommandName(cmd)
	if hostOS() != "linux" || !isWSL() {
		err := &wsl.Error{Code: "wsl_environment_unsupported", Message: "--wsl requires Linux running under WSL; use native Windows xlflow directly, or --wsl=false for local execution"}
		if topLevel == "doctor" {
			return a.writeWSLDoctorFailure(err, "", "", false)
		}
		return a.writeWSLFailure(topLevel, err)
	}
	if !shouldDelegateCommand(cmd, topLevel) {
		return nil
	}
	if len(a.rawArgs) == 0 {
		return a.writeWSLFailure(topLevel, &wsl.Error{Code: "windows_xlflow_execution_failed", Message: "delegation requires invocation arguments; invoke the xlflow CLI with --wsl"})
	}
	if err := checkWSLInterop(); err != nil {
		if topLevel == "doctor" {
			return a.writeWSLDoctorFailure(err, "", "", false)
		}
		return a.writeWSLFailure(topLevel, err)
	}

	ctx := cmd.Context()
	if ctx == nil {
		ctx = context.Background()
	}
	windowsCWD, err := translateWSLPath(ctx, a.cwd)
	if err != nil {
		if topLevel == "doctor" {
			return a.writeWSLDoctorFailure(err, "", "", false)
		}
		return a.writeWSLFailure(topLevel, err)
	}
	executable, windowsExecutable, err := resolveWindowsExecutable(ctx)
	if err != nil {
		if topLevel == "doctor" {
			return a.writeWSLDoctorFailure(err, windowsCWD, "", false)
		}
		return a.writeWSLFailure(topLevel, err)
	}
	args, err := translateWSLArgs(ctx, consumeWSLFlags(cmd, a.rawArgs))
	if err != nil {
		if topLevel == "doctor" {
			return a.writeWSLDoctorFailure(err, windowsCWD, windowsExecutable, true)
		}
		return a.writeWSLFailure(topLevel, err)
	}

	if topLevel == "doctor" {
		return a.runDelegatedDoctor(ctx, executable, windowsExecutable, windowsCWD, args)
	}
	return a.runDelegatedCommandWithEnvironment(ctx, topLevel, executable, args, delegatedEnvironment())
}

func shouldDelegateTopLevelCommand(name string) bool {
	_, ok := delegatedTopLevelCommands[name]
	return ok
}

func shouldDelegateCommand(cmd *cobra.Command, topLevel string) bool {
	if topLevel == "build" && buildDryRun(cmd) {
		return false
	}
	if cmd != nil {
		if descriptor, err := coordination.LookupCLI(cmd.CommandPath()); err == nil {
			// encoding.convert is source-only. It uses the configured workbook
			// identity for Windows transaction coordination, but must remain local
			// in WSL so paths under the Linux filesystem are not delegated.
			if descriptor.ID == "encoding.convert" || descriptor.ID == "type.db.apply-references" {
				return false
			}
			if descriptor.Policy.ResourceScope == coordination.ResourceWorkbook && !descriptor.Policy.ParallelSafe {
				return true
			}
		}
	}
	if topLevel == "test" && cmd != nil && cmd.Name() == "list" {
		return false
	}
	if topLevel == "form" && cmd != nil && cmd.Name() == "new" {
		return false
	}
	if topLevel == "inspect" {
		return shouldDelegateInspectCommand(cmd)
	}
	return shouldDelegateTopLevelCommand(topLevel)
}

func shouldDelegateInspectCommand(cmd *cobra.Command) bool {
	if cmd == nil {
		return false
	}
	switch cmd.Name() {
	case "form":
		return true
	case "workbook", "sheets", "range", "used-range", "cell":
		flag := cmd.Flags().Lookup("session")
		return flag != nil && flag.Value.String() == "true"
	default:
		return false
	}
}

func topLevelCommandName(cmd *cobra.Command) string {
	if cmd == nil {
		return ""
	}
	current := cmd
	for current.Parent() != nil && current.Parent().Parent() != nil {
		current = current.Parent()
	}
	return current.Name()
}

func (a *app) runDelegatedCommandWithEnvironment(ctx context.Context, commandName string, executable string, args []string, environment []string) error {
	ctx, stop := signal.NotifyContext(ctx, os.Interrupt)
	defer stop()
	child := newDelegatedCommand(ctx, executable, args...)
	child.WaitDelay = 5 * time.Second
	child.Dir = a.cwd
	child.Stdin = os.Stdin
	child.Stdout = a.stdoutWriter()
	child.Stderr = a.stderrWriter()
	child.Env = environment
	err := child.Run()
	if err == nil {
		return output.WithExitCode(output.ExitSuccess, errWSLDelegated)
	}
	var exitErr *exec.ExitError
	if errors.As(err, &exitErr) {
		return output.WithExitCode(exitErr.ExitCode(), err)
	}
	return a.writeFailure(commandName, output.ExitEnvironment, "windows_xlflow_execution_failed", fmt.Errorf("could not launch Windows xlflow: %w; check XLFLOW_WINDOWS_EXE and Windows interop, or use --wsl=false for local execution", err))
}

func (a *app) runDelegatedDoctor(ctx context.Context, executable string, windowsExecutable string, windowsCWD string, args []string) error {
	ctx, stop := signal.NotifyContext(ctx, os.Interrupt)
	defer stop()
	doctorArgs := ensureJSONFlag(args)
	var stdout bytes.Buffer
	child := newDelegatedCommand(ctx, executable, doctorArgs...)
	child.WaitDelay = 5 * time.Second
	child.Dir = a.cwd
	child.Stdin = os.Stdin
	child.Stdout = &stdout
	child.Stderr = a.stderrWriter()
	child.Env = delegatedEnvironment()
	runErr := child.Run()
	exitCode := output.ExitSuccess
	if runErr != nil {
		var exitErr *exec.ExitError
		if errors.As(runErr, &exitErr) {
			exitCode = exitErr.ExitCode()
		} else {
			return a.writeWSLDoctorFailure(
				&wsl.Error{Code: "windows_xlflow_execution_failed", Message: fmt.Sprintf("%v; check XLFLOW_WINDOWS_EXE and Windows interop, or use --wsl=false locally", runErr), Err: runErr},
				windowsCWD,
				windowsExecutable,
				true,
			)
		}
	}

	var env output.Envelope
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		return a.writeWSLDoctorFailure(
			&wsl.Error{
				Code:    "windows_xlflow_execution_failed",
				Message: fmt.Sprintf("Windows xlflow doctor returned invalid JSON: %v", err),
				Err:     err,
			},
			windowsCWD,
			windowsExecutable,
			true,
		)
	}
	diagnostics := mapValue(env.Diagnostics)
	diagnostics["execution"] = map[string]any{"target": "windows", "backend": "excel", "wsl_requested": true, "interop_probed": true, "interop_available": true, "unavailable_reason": nil}
	diagnostics["host"] = map[string]any{
		"os":      "linux",
		"is_wsl":  true,
		"distro":  wslDistroName(),
		"version": a.buildInfo.Version,
	}
	diagnostics["windows"] = map[string]any{
		"xlflow_found":    true,
		"xlflow_path":     windowsExecutable,
		"xlflow_version":  a.windowsVersion(ctx, executable),
		"bridge_found":    delegatedDoctorBridgeFound(env, diagnostics),
		"excel_available": delegatedDoctorExcelAvailable(env, diagnostics),
	}
	diagnostics["path_translation"] = map[string]any{
		"supported":    true,
		"wsl_path":     a.cwd,
		"windows_path": windowsCWD,
	}
	env.Diagnostics = diagnostics
	a.addDelegatedVersionWarning(&env, diagnostics)
	if err := a.write(env, exitCode); err != nil {
		return err
	}
	return output.WithExitCode(output.ExitSuccess, errWSLDelegated)
}

func (a *app) windowsVersion(ctx context.Context, executable string) string {
	var stdout bytes.Buffer
	child := newDelegatedCommand(ctx, executable, "--json", "version")
	child.Dir = a.cwd
	child.Stdout = &stdout
	child.Stderr = a.stderrWriter()
	child.Env = delegatedEnvironment()
	if err := child.Run(); err != nil {
		return ""
	}
	var env output.Envelope
	if err := json.Unmarshal(stdout.Bytes(), &env); err != nil {
		return ""
	}
	return stringValueFromMap(mapValue(env.Version), "version")
}

func (a *app) addDelegatedVersionWarning(env *output.Envelope, diagnostics map[string]any) {
	windows := mapValue(diagnostics["windows"])
	windowsVersion := stringValueFromMap(windows, "xlflow_version")
	localVersion := strings.TrimSpace(a.buildInfo.Version)
	if windowsVersion == "" || localVersion == "" || windowsVersion == "dev" || localVersion == "dev" || windowsVersion == localVersion {
		return
	}
	warnings := anySlice(env.Warnings)
	warnings = append(warnings, map[string]any{
		"code":    "wsl_windows_version_mismatch",
		"message": fmt.Sprintf("WSL xlflow version %s differs from Windows xlflow version %s.", localVersion, windowsVersion),
	})
	env.Warnings = warnings
}

func delegatedDoctorBridgeFound(env output.Envelope, diagnostics map[string]any) bool {
	if env.Bridge != nil || stringValueFromMap(diagnostics, "selected_bridge") != "" {
		return true
	}
	if env.Error == nil {
		return false
	}
	return env.Error.Code != "bridge_not_available" &&
		env.Error.Code != "dotnet_missing" &&
		env.Error.Code != "dotnet_runtime_missing"
}

func delegatedDoctorExcelAvailable(env output.Envelope, diagnostics map[string]any) bool {
	excel := mapValue(diagnostics["excel"])
	if value, ok := excel["com_activation"].(bool); ok {
		return value
	}
	if value, ok := diagnostics["excel_installed"].(bool); ok {
		return value
	}
	return false
}

func ensureJSONFlag(args []string) []string {
	for _, arg := range args {
		if arg == "--json" {
			return append([]string{}, args...)
		}
	}
	result := append([]string{}, args...)
	return append(result, "--json")
}

func delegatedEnvironment() []string {
	env := append([]string{}, os.Environ()...)
	// Forward a disabled public request even if the Windows parent environment
	// already contains an opt-in. The internal marker is an additional guard.
	env = setEnvironmentValue(env, "XLFLOW_WSL", "0")
	env = setEnvironmentValue(env, wsl.EnvDelegated, "1")
	forwarded := []string{
		"XLFLOW_WSL",
		wsl.EnvDelegated,
		"XLFLOW_EXCEL_BRIDGE",
		"XLFLOW_MODE",
		"XLFLOW_NO_UPDATE_CHECK",
	}
	env = setEnvironmentValue(env, "WSLENV", mergeWSLEnv(os.Getenv("WSLENV"), forwarded...))
	return env
}

// CLI Boolean flags use Cobra's parsing. The environment deliberately accepts
// only 1/0 (or unset), so misspelled persistent opt-ins fail deterministically.
func delegationRequested(cmd *cobra.Command) (bool, error) {
	if cmd != nil {
		if flag := cmd.Flags().Lookup("wsl"); flag != nil && flag.Changed {
			return cmd.Flags().GetBool("wsl")
		}
	}
	switch value := strings.TrimSpace(os.Getenv("XLFLOW_WSL")); value {
	case "", "0":
		return false, nil
	case "1":
		return true, nil
	default:
		return false, fmt.Errorf("XLFLOW_WSL must be 1 or 0, got %q; unset it or pass --wsl=false for local execution", value)
	}
}

// Respect value-taking flags and the positional delimiter: an argument whose
// value happens to be --wsl must reach Windows unchanged.
func consumeWSLFlags(cmd *cobra.Command, args []string) []string {
	result := make([]string, 0, len(args))
	for i := 0; i < len(args); i++ {
		arg := args[i]
		if arg == "--" {
			return append(result, args[i:]...)
		}
		if arg == "--wsl" || strings.HasPrefix(arg, "--wsl=") {
			continue
		}
		result = append(result, arg)
		if strings.HasPrefix(arg, "--") && !strings.Contains(arg, "=") && cmd != nil {
			flag := cmd.Flags().Lookup(strings.TrimPrefix(arg, "--"))
			if flag != nil && flag.NoOptDefVal == "" && i+1 < len(args) {
				i++
				result = append(result, args[i])
			}
		}
	}
	return result
}

func (a *app) localExecutionDiagnostics(cmd *cobra.Command) map[string]any {
	requested, _ := delegationRequested(cmd)
	backend := localDefaultBackend(hostOS())
	return map[string]any{
		"host": map[string]any{"os": hostOS(), "arch": runtime.GOARCH, "is_wsl": hostOS() == "linux" && isWSL(), "distro": wslDistroName(), "version": a.buildInfo.Version},
		"execution": map[string]any{"target": "local", "backend": backend, "wsl_requested": requested,
			"default_backend": backend, "native_excel_available": hostOS() == "windows",
			"available_backends": availableBackends(hostOS()), "windows_delegation_supported": hostOS() == "linux" && isWSL(),
			"interop_probed": false, "interop_available": nil, "unavailable_reason": delegationUnavailableReason(hostOS())},
	}
}

func availableBackends(goos string) []string {
	if goos == "windows" {
		return []string{"file", "excel"}
	}
	return []string{"file"}
}

func localDefaultBackend(goos string) string {
	if usesFileBackend(goos) {
		return "file"
	}
	return "excel"
}

func delegationUnavailableReason(goos string) any {
	if goos == "darwin" {
		return "windows_delegation_unsupported"
	}
	return nil
}

func mergeWSLEnv(current string, names ...string) string {
	entries := strings.Split(current, ":")
	indexByName := make(map[string]int, len(entries)+len(names))
	result := make([]string, 0, len(entries)+len(names))
	for _, entry := range entries {
		entry = strings.TrimSpace(entry)
		if entry == "" {
			continue
		}
		name, _ := splitWSLEnvEntry(entry)
		indexByName[name] = len(result)
		result = append(result, entry)
	}
	for _, name := range names {
		if index, ok := indexByName[name]; ok {
			result[index] = ensureWSLEnvFlag(result[index], "w")
			continue
		}
		indexByName[name] = len(result)
		result = append(result, name+"/w")
	}
	return strings.Join(result, ":")
}

func splitWSLEnvEntry(entry string) (string, string) {
	name, flags, ok := strings.Cut(entry, "/")
	if !ok {
		return entry, ""
	}
	return name, flags
}

func ensureWSLEnvFlag(entry string, flag string) string {
	name, flags := splitWSLEnvEntry(entry)
	if strings.Contains(flags, flag) {
		return entry
	}
	return name + "/" + flags + flag
}

func setEnvironmentValue(env []string, name string, value string) []string {
	prefix := name + "="
	for i, entry := range env {
		if strings.HasPrefix(entry, prefix) {
			env[i] = prefix + value
			return env
		}
	}
	return append(env, prefix+value)
}

func (a *app) writeWSLFailure(commandName string, err error) error {
	var wslErr *wsl.Error
	if errors.As(err, &wslErr) {
		return a.writeFailure(commandName, output.ExitEnvironment, wslErr.Code, wslErr)
	}
	return a.writeFailure(commandName, output.ExitEnvironment, "windows_xlflow_execution_failed", err)
}

func (a *app) writeWSLDoctorFailure(err error, windowsCWD string, windowsExecutable string, executableFound bool) error {
	code := "windows_xlflow_execution_failed"
	message := err.Error()
	var wslErr *wsl.Error
	if errors.As(err, &wslErr) {
		code = wslErr.Code
		message = wslErr.Message
	}
	env := output.Failure("doctor", output.Error{
		Code:    code,
		Message: message,
		Source:  "xlflow",
		Phase:   "wsl.delegate",
	})
	probed := code != "wsl_environment_unsupported"
	var available any
	if probed {
		available = code != "wsl_interop_unavailable"
	}
	env.Diagnostics = map[string]any{
		"execution": map[string]any{"target": "windows", "backend": "excel", "wsl_requested": true, "interop_probed": probed, "interop_available": available, "unavailable_reason": message,
			"default_backend": localDefaultBackend(hostOS()), "available_backends": availableBackends(hostOS()),
			"native_excel_available": hostOS() == "windows", "windows_delegation_supported": hostOS() == "linux" && isWSL()},
		"host": map[string]any{
			"os":      hostOS(),
			"arch":    runtime.GOARCH,
			"is_wsl":  hostOS() == "linux" && isWSL(),
			"distro":  wslDistroName(),
			"version": a.buildInfo.Version,
		},
		"windows": map[string]any{
			"xlflow_found":    executableFound,
			"xlflow_path":     windowsExecutable,
			"xlflow_version":  "",
			"bridge_found":    false,
			"excel_available": false,
		},
		"path_translation": map[string]any{
			"supported":    windowsCWD != "",
			"wsl_path":     a.cwd,
			"windows_path": windowsCWD,
		},
	}
	return a.write(env, output.ExitEnvironment)
}

func mapValue(value any) map[string]any {
	if value == nil {
		return map[string]any{}
	}
	if typed, ok := value.(map[string]any); ok {
		return typed
	}
	data, err := json.Marshal(value)
	if err != nil {
		return map[string]any{}
	}
	var result map[string]any
	if err := json.Unmarshal(data, &result); err != nil || result == nil {
		return map[string]any{}
	}
	return result
}

func stringValueFromMap(value map[string]any, key string) string {
	raw, ok := value[key]
	if !ok {
		return ""
	}
	text, _ := raw.(string)
	return strings.TrimSpace(text)
}

func anySlice(value any) []any {
	if value == nil {
		return nil
	}
	if typed, ok := value.([]any); ok {
		return typed
	}
	data, err := json.Marshal(value)
	if err != nil {
		return nil
	}
	var result []any
	if err := json.Unmarshal(data, &result); err != nil {
		return nil
	}
	return result
}
