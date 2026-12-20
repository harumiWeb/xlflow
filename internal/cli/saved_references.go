package cli

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
)

const maxSavedReferenceReviewBytes = 192 << 20

func (a *app) inspectReferencesCommand(flags *inspectSharedFlags) *cobra.Command {
	var path, out string
	cmd := &cobra.Command{Use: "references", Short: "Review saved VBA references without Excel or library acquisition", Args: cobra.NoArgs,
		RunE: func(cmd *cobra.Command, args []string) error {
			format, err := validateInspectFormat(flags.format)
			if err != nil {
				return a.writeFailure("inspect references", output.ExitConfig, "inspect_args_invalid", err)
			}
			if format == "markdown" {
				return a.writeFailure("inspect references", output.ExitConfig, "inspect_args_invalid", fmt.Errorf("inspect references supports --format text or json"))
			}
			if strings.TrimSpace(path) == "" {
				cfg, err := a.loadConfig("inspect references")
				if err != nil {
					return err
				}
				path = cfg.Excel.Path
			}
			inventory, err := vbaproject.ReadWorkbookReferenceInventory(workbookArgPath(a.cwd, path))
			if err != nil {
				return a.writeFailure("inspect references", output.ExitValidation, "saved_references_invalid", err)
			}
			cfg, warnings, err := semanticrefs.ConfigFromSavedInventory(inventory)
			preview := ""
			if err != nil {
				warnings = append(warnings, "semantic preview unavailable: "+err.Error())
			} else {
				preview, err = config.RenderSemanticReferences(cfg)
				if err != nil {
					warnings = append(warnings, "semantic preview unavailable: "+err.Error())
				}
			}
			if out != "" {
				body, err := json.MarshalIndent(inventory, "", "  ")
				if err != nil {
					return err
				}
				if err := writeNewReviewFile(workbookArgPath(a.cwd, out), append(body, '\n')); err != nil {
					return a.writeFailure("inspect references", output.ExitEnvironment, "saved_references_output_failed", err)
				}
			}
			env := output.New("inspect references")
			env.Inspect = map[string]any{"target": "references", "source": "saved-workbook", "inventory": inventory, "semantic_toml": preview}
			env.Logs = []string{fmt.Sprintf("saved references: %d; project inventory incomplete", len(inventory.References))}
			for _, r := range inventory.References {
				identity, _ := json.Marshal(r)
				env.Logs = append(env.Logs, string(identity))
			}
			env.Logs = append(env.Logs, "Semantic TOML preview:\n"+preview)
			for _, warning := range warnings {
				env.Warnings = appendObjectMessages(env.Warnings, []map[string]any{{"code": "saved_references_incomplete", "message": warning}})
			}
			if out != "" {
				env.Logs = append(env.Logs, "review inventory written to "+quoteReferenceHintPath(out)+"; apply explicitly with xlflow type db apply-references --inventory "+quoteReferenceHintPath(out))
			}
			opts := a.outputOptions()
			opts.JSON = opts.JSON || format == "json"
			return a.writeWithOutputOptions(env, output.ExitSuccess, opts)
		},
	}
	cmd.Flags().StringVar(&path, "path", "", "saved OOXML workbook (defaults to configured workbook); only xl/vbaProject.bin is read")
	cmd.Flags().StringVar(&out, "out", "", "write reviewable inventory JSON to a new file; existing files are never overwritten")
	return cmd
}

func writeNewReviewFile(path string, body []byte) error {
	return writeNewReviewFileWithinLimit(path, body, maxSavedReferenceReviewBytes)
}

func writeNewReviewFileWithinLimit(path string, body []byte, limit int64) error {
	if int64(len(body)) > limit {
		return fmt.Errorf("inventory JSON exceeds %d-byte review limit", limit)
	}
	f, err := os.OpenFile(path, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return err
	}
	_, writeErr := f.Write(body)
	closeErr := f.Close()
	if writeErr != nil {
		_ = os.Remove(path)
		return writeErr
	}
	if closeErr != nil {
		_ = os.Remove(path)
		return closeErr
	}
	return nil
}

func (a *app) typeDBApplyReferencesCommand() *cobra.Command {
	var inventoryPath, configPath string
	var replace bool
	cmd := &cobra.Command{Use: "apply-references", Short: "Explicitly apply reviewed saved references to semantic TOML; no TypeLib import", Args: cobra.NoArgs,
		RunE: func(cmd *cobra.Command, args []string) error {
			fail := func(err error) error {
				return a.writeFailure("type db apply-references", output.ExitConfig, "saved_references_apply_failed", err)
			}
			if strings.TrimSpace(inventoryPath) == "" {
				return fail(fmt.Errorf("--inventory requires a reviewed inspect references --out JSON file"))
			}
			f, err := os.Open(workbookArgPath(a.cwd, inventoryPath))
			if err != nil {
				return fail(err)
			}
			body, err := readSavedReferenceReview(f, maxSavedReferenceReviewBytes)
			closeErr := f.Close()
			if err != nil {
				return fail(err)
			}
			if closeErr != nil {
				return fail(closeErr)
			}
			inventory, err := vbaproject.DecodeReviewedInventory(body)
			if err != nil {
				return fail(err)
			}
			cfg, warnings, err := semanticrefs.ConfigFromSavedInventory(inventory)
			if err != nil {
				return fail(err)
			}
			if len(cfg.References) == 0 {
				return fail(fmt.Errorf("no usable exact registered references; authored configuration is unchanged"))
			}
			target := workbookArgPath(a.cwd, configPath)
			if filepath.Base(target) != config.FileName {
				return fail(fmt.Errorf("--config must select an existing %s", config.FileName))
			}
			manager, err := a.coordinationManager()
			if err != nil {
				return fail(err)
			}
			root := filepath.Dir(target)
			identity, err := coordination.NewSourceTreeIdentity(root, root)
			if err != nil {
				return fail(err)
			}
			lease, err := manager.Acquire(cmd.Context(), coordination.AcquireRequest{Identity: identity, Command: "type.db.apply-references", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceSourceTree})
			if err != nil {
				return fail(err)
			}
			defer func() { _ = lease.Release() }()
			info, err := os.Lstat(target)
			if err != nil {
				return fail(err)
			}
			if !info.Mode().IsRegular() {
				return fail(fmt.Errorf("config must be a regular file, not a link"))
			}
			original, err := os.ReadFile(target)
			if err != nil {
				return fail(err)
			}
			if _, err := config.Load(root); err != nil {
				return fail(err)
			}
			updated, err := config.WithSemanticReferences(original, cfg, replace)
			if err != nil {
				return fail(err)
			}
			if err := publishReferenceConfig(cmd, target, original, updated, info); err != nil {
				return fail(err)
			}
			env := output.New("type db apply-references")
			env.Logs = []string{fmt.Sprintf("applied %d saved registered references to %s; references_complete=false; restart the language server after configuration changes", len(cfg.References), configPath)}
			for _, warning := range warnings {
				env.Warnings = appendObjectMessages(env.Warnings, []map[string]any{{"code": "saved_references_incomplete", "message": warning}})
			}
			return a.write(env, output.ExitSuccess)
		},
	}
	cmd.Flags().StringVar(&inventoryPath, "inventory", "", "reviewed JSON file produced by inspect references --out")
	cmd.Flags().StringVar(&configPath, "config", config.FileName, "existing xlflow.toml to update; unrelated authored settings are preserved")
	cmd.Flags().BoolVar(&replace, "replace-semantic", false, "explicitly replace existing semantic settings after reviewing inventory and TOML preview")
	return cmd
}

func publishReferenceConfig(cmd *cobra.Command, path string, original, updated []byte, info os.FileInfo) error {
	return publishReferenceConfigWithRead(cmd, path, original, updated, info, os.ReadFile)
}

func publishReferenceConfigWithRead(cmd *cobra.Command, path string, original, updated []byte, info os.FileInfo, readFinal func(string) ([]byte, error)) error {
	f, err := os.CreateTemp(filepath.Dir(path), ".xlflow-references-*.tmp")
	if err != nil {
		return err
	}
	defer func() { _ = os.Remove(f.Name()) }()
	if err := f.Chmod(info.Mode().Perm()); err != nil {
		_ = f.Close()
		return err
	}
	if _, err := f.Write(updated); err != nil {
		_ = f.Close()
		return err
	}
	if err := f.Sync(); err != nil {
		_ = f.Close()
		return err
	}
	if err := f.Close(); err != nil {
		return err
	}
	if err := cmd.Context().Err(); err != nil {
		return err
	}
	current, err := os.Lstat(path)
	if err != nil {
		return err
	}
	body, err := readFinal(path)
	if err != nil {
		return err
	}
	if !current.Mode().IsRegular() || !os.SameFile(info, current) || current.Mode() != info.Mode() || !bytes.Equal(body, original) {
		return fmt.Errorf("config changed during review/application; retry after reviewing current settings")
	}
	if err := cmd.Context().Err(); err != nil {
		return err
	}
	return os.Rename(f.Name(), path)
}

// Printed hints target PowerShell on Windows and POSIX shells elsewhere.
// Keep every supplied path in one literal argument without expansion.
func quoteReferenceHintPath(path string) string {
	if hostOS() == "windows" {
		path = strings.NewReplacer("'", "''", "\u2018", "\u2018\u2018", "\u2019", "\u2019\u2019").Replace(path)
	} else {
		path = strings.ReplaceAll(path, "'", "'\"'\"'")
	}
	return "'" + path + "'"
}

func savedReferencesInspectHint(workbook string) string {
	return "Review saved references before configuring semantic scope: xlflow inspect references --path " + quoteReferenceHintPath(workbook) + " --out 'references.json'"
}

func readSavedReferenceReview(reader io.Reader, limit int64) ([]byte, error) {
	body, err := io.ReadAll(io.LimitReader(reader, limit+1))
	if err != nil {
		return nil, err
	}
	if int64(len(body)) > limit {
		return nil, fmt.Errorf("inventory JSON exceeds %d-byte review limit", limit)
	}
	return body, nil
}
