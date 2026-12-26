package cli

import (
	"errors"
	"fmt"
	"strconv"
	"strings"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/output"
)

const jsonOnlyAnnotation = "xlflow-json-only"

// A leaf opts in explicitly; neither parents nor unrelated commands inherit
// this output policy. It must apply before parsing/Args/preflight can fail.
func commandJSONOnly(cmd *cobra.Command) bool {
	return cmd != nil && cmd.Annotations[jsonOnlyAnnotation] == "true"
}

func (a *app) configureInvocationErrors(cmd *cobra.Command) {
	if !cmd.HasParent() {
		cmd.SetFlagErrorFunc(func(cmd *cobra.Command, err error) error {
			jsonOutput := a.json
			if len(a.rawArgs) > 0 {
				jsonOutput = flagErrorRequestsJSON(cmd, a.rawArgs)
			}
			return a.writeArgumentFailure(cmd, err, jsonOutput || commandJSONOnly(cmd))
		})
	}
	if validate := cmd.Args; validate != nil {
		cmd.Args = func(cmd *cobra.Command, args []string) error {
			err := validate(cmd, args)
			if err == nil {
				return nil
			}
			// A validator can already have emitted a command-specific failure.
			if _, ok := errors.AsType[*output.ExitError](err); ok {
				return err
			}
			if _, ok := unknownCommandName(err); ok {
				return err
			}
			return a.writeArgumentFailure(cmd, err, a.json || commandJSONOnly(cmd))
		}
	}
	for _, child := range cmd.Commands() {
		a.configureInvocationErrors(child)
	}
}

// Flag parsing stops at the first error, which may occur before --json.
func flagErrorRequestsJSON(cmd *cobra.Command, args []string) bool {
	jsonOutput := false
	for i := 0; i < len(args); i++ {
		arg := args[i]
		if arg == "--" {
			break
		}
		flagArg, ok := strings.CutPrefix(arg, "--")
		if !ok {
			continue
		}
		name, value, hasValue := strings.Cut(flagArg, "=")
		if name == "json" {
			if !hasValue {
				jsonOutput = true
			} else if parsed, err := strconv.ParseBool(value); err == nil {
				jsonOutput = parsed
			}
			continue
		}
		if flag := cmd.Flags().Lookup(name); flag != nil && !hasValue && flag.NoOptDefVal == "" {
			i++
		}
	}
	return jsonOutput
}

func (a *app) writeArgumentFailure(cmd *cobra.Command, cause error, jsonOutput bool) error {
	nextCommand := cmd.CommandPath() + " --help"
	purpose := "for usage"
	if !cmd.HasParent() && cause.Error() == "unknown flag: --version" {
		nextCommand = cmd.CommandPath() + " version"
		purpose = "for build information"
	}
	if jsonOutput {
		command := strings.TrimPrefix(cmd.CommandPath(), cmd.Root().Name()+" ")
		env := output.Failure(command, output.Error{
			Code:        "cli_args_invalid",
			Message:     cause.Error(),
			Suggestions: []string{nextCommand},
		})
		opts := a.outputOptions()
		opts.JSON = true
		if err := output.WriteWithOptions(a.stdoutWriter(), env, opts); err != nil {
			return output.WithExitCode(output.ExitConfig, err)
		}
	} else if _, err := fmt.Fprintf(a.stderrWriter(), "Error: %s: %s\nRun %q %s.\n", cmd.CommandPath(), cause, nextCommand, purpose); err != nil {
		return output.WithExitCode(output.ExitConfig, err)
	}
	return output.WithExitCode(output.ExitConfig, cause)
}
