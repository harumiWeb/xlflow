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

// Creation-time identity is retained for cleanup even if a later handle Stat
// fails. Its mode may precede permission restoration; publication stats again.
type referenceOwnedFile struct {
	*os.File
	owned os.FileInfo
}

func (a *app) inspectReferencesCommand(flags *inspectSharedFlags) *cobra.Command {
	var path, out string
	cmd := &cobra.Command{Use: "references", Short: "Review saved VBA references without Excel or library acquisition", Args: cobra.NoArgs,
		Long: "Review saved VBA references without Excel or library acquisition. On success, reference-summary text shows nonsensitive counts/status only. Failure diagnostics and other warnings may include filesystem paths; keep diagnostic captures private even without --json. Use --json or --format json to emit the full inventory, paths, raw bytes, warnings and semantic TOML preview to stdout; manage detailed output privately. --out writes the complete inventory separately without enabling detailed stdout.",
		RunE: func(cmd *cobra.Command, args []string) error {
			format, err := validateInspectFormat(flags.format)
			if err != nil {
				return a.writeFailure("inspect references", output.ExitConfig, "inspect_args_invalid", err)
			}
			if format == "markdown" {
				return a.writeFailure("inspect references", output.ExitConfig, "inspect_args_invalid", fmt.Errorf("inspect references supports --format text or json"))
			}
			if out != "" {
				if err := checkReferenceFileWrites(); err != nil {
					return a.writeFailure("inspect references", output.ExitEnvironment, "saved_references_output_unsupported", err)
				}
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
			opts := a.outputOptions()
			opts.JSON = opts.JSON || format == "json"
			env := output.New("inspect references")
			env.Logs = []string{fmt.Sprintf("saved references: %d; project inventory incomplete", len(inventory.References))}
			if opts.JSON {
				env.Inspect = map[string]any{"target": "references", "source": "saved-workbook", "inventory": inventory, "semantic_toml": preview}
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
			} else {
				// Names, paths, retained bytes and even warning/preview text can
				// carry private evidence. A protected --out is not stdout consent.
				env.Logs = append(env.Logs, "Use --json for full reference evidence and TOML preview; manage that sensitive output privately.")
				if out != "" {
					env.Logs = append(env.Logs, "review inventory written; apply the reviewed file explicitly with xlflow type db apply-references --inventory <review-file>")
				}
			}
			return a.writeWithOutputOptions(env, output.ExitSuccess, opts)
		},
	}
	cmd.Flags().StringVar(&path, "path", "", "saved OOXML workbook (defaults to configured workbook); only xl/vbaProject.bin is read")
	cmd.Flags().StringVar(&out, "out", "", "write complete inventory JSON to a new file without enabling detailed stdout; unsupported on Darwin (use --json stdout and manage privately); existing files are never overwritten")
	return cmd
}

func writeNewReviewFile(path string, body []byte) error {
	return writeNewReviewFileWithinLimit(path, body, maxSavedReferenceReviewBytes)
}

func writeNewReviewFileWithinLimit(path string, body []byte, limit int64) error {
	if int64(len(body)) > limit {
		return fmt.Errorf("inventory JSON exceeds %d-byte review limit", limit)
	}
	f, err := createPrivateReferenceReview(path)
	if err != nil {
		return err
	}
	info, err := f.Stat()
	if err != nil {
		_ = f.Close()
		return err
	}
	_, writeErr := f.Write(body)
	closeErr := f.Close()
	if writeErr != nil {
		removeOwnedReferenceFile(path, info)
		return writeErr
	}
	if closeErr != nil {
		removeOwnedReferenceFile(path, info)
		return closeErr
	}
	return nil
}

func (a *app) typeDBApplyReferencesCommand() *cobra.Command {
	return a.typeDBApplyReferencesCommandWithAcquire(a.acquireSavedReferenceLease)
}

func (a *app) acquireSavedReferenceLease(cmd *cobra.Command, root string) (func(), error) {
	manager, err := a.coordinationManager()
	if err != nil {
		return nil, err
	}
	identity, err := coordination.NewSourceTreeIdentity(root, root)
	if err != nil {
		return nil, err
	}
	lease, err := manager.Acquire(cmd.Context(), coordination.AcquireRequest{Identity: identity, Command: "type.db.apply-references", OperationKind: coordination.OperationMutate, ResourceScope: coordination.ResourceSourceTree})
	if err != nil {
		return nil, err
	}
	return func() { _ = lease.Release() }, nil
}

func (a *app) typeDBApplyReferencesCommandWithAcquire(acquire func(*cobra.Command, string) (func(), error)) *cobra.Command {
	var inventoryPath, configPath string
	var replace bool
	cmd := &cobra.Command{Use: "apply-references", Short: "Explicitly apply reviewed saved references to semantic TOML; no TypeLib import", Args: cobra.NoArgs,
		Long: "Explicitly apply reviewed saved references to semantic TOML without TypeLib import. On Darwin this operation is unsupported: review inspect references --json stdout privately and manually edit the existing configuration.",
		RunE: func(cmd *cobra.Command, args []string) error {
			fail := func(err error) error {
				return a.writeFailure("type db apply-references", output.ExitConfig, "saved_references_apply_failed", err)
			}
			if err := checkReferenceFileWrites(); err != nil {
				return a.writeFailure("type db apply-references", output.ExitEnvironment, "saved_references_apply_unsupported", err)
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
			root := filepath.Dir(target)
			// Reject unusable targets before reserving a shared source-tree key.
			info, err := os.Lstat(target)
			if err != nil {
				return fail(err)
			}
			if !info.Mode().IsRegular() {
				return fail(fmt.Errorf("config must be a regular file, not a link"))
			}
			original, security, err := readReferenceConfig(target, info, readReferenceFile)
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
			release, err := acquire(cmd, root)
			if err != nil {
				return fail(err)
			}
			// Finish lease cleanup before either terminal envelope drains warnings.
			// A cleanup warning does not undo an already completed rename.
			err = func() error {
				defer release()
				if err := cmd.Context().Err(); err != nil {
					return err
				}
				if err := verifyReferenceConfig(target, info, original, security, readReferenceFile); err != nil {
					return err
				}
				return publishReferenceConfigWithSecurity(cmd, target, original, updated, info, security, readReferenceFile)
			}()
			if err != nil {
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
	return publishReferenceConfigWithRead(cmd, path, original, updated, info, readReferenceFile)
}

func publishReferenceConfigWithRead(cmd *cobra.Command, path string, original, updated []byte, info os.FileInfo, readFinal func(*os.File) ([]byte, error)) error {
	body, security, err := readReferenceConfig(path, info, readReferenceFile)
	if err != nil {
		return err
	}
	if !bytes.Equal(body, original) {
		return fmt.Errorf("config changed before publication")
	}
	return publishReferenceConfigWithSecurity(cmd, path, original, updated, info, security, readFinal)
}

func publishReferenceConfigWithSecurity(cmd *cobra.Command, path string, original, updated []byte, info os.FileInfo, security referenceFileSecurity, readFinal func(*os.File) ([]byte, error)) error {
	return publishReferenceConfigWithPublicationStat(cmd, path, original, updated, info, security, readFinal, (*os.File).Stat)
}

func publishReferenceConfigWithPublicationStat(cmd *cobra.Command, path string, original, updated []byte, info os.FileInfo, security referenceFileSecurity, readFinal func(*os.File) ([]byte, error), stat func(*os.File) (os.FileInfo, error)) error {
	f, err := security.newSibling(path)
	if err != nil {
		return err
	}
	published := false
	defer func() {
		if !published {
			removeOwnedReferenceFile(f.Name(), f.owned)
		}
	}()
	tempInfo, err := stat(f.File)
	if err != nil {
		_ = f.Close()
		return err
	}
	if !os.SameFile(f.owned, tempInfo) {
		_ = f.Close()
		return fmt.Errorf("configuration sibling identity changed")
	}
	// Recheck original security before any confidential configuration is copied.
	if err := verifyReferenceConfig(path, info, original, security, readReferenceFile); err != nil {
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
	// An original shared ACL can permit another writer; validate sibling bytes
	// and security too, without repairing security after publication.
	if err := verifyReferenceConfig(f.Name(), tempInfo, updated, security, readReferenceFile); err != nil {
		return err
	}
	if err := verifyReferenceConfig(path, info, original, security, readFinal); err != nil {
		return err
	}
	if err := cmd.Context().Err(); err != nil {
		return err
	}
	err = os.Rename(f.Name(), path)
	published = err == nil
	return err
}

func readReferenceConfig(path string, expected os.FileInfo, read func(*os.File) ([]byte, error)) ([]byte, referenceFileSecurity, error) {
	var empty referenceFileSecurity
	f, err := os.Open(path)
	if err != nil {
		return nil, empty, err
	}
	defer func() { _ = f.Close() }()
	info, err := f.Stat()
	if err != nil {
		return nil, empty, err
	}
	if !info.Mode().IsRegular() || !os.SameFile(expected, info) || expected.Mode() != info.Mode() {
		return nil, empty, fmt.Errorf("config identity or mode changed")
	}
	security, err := captureReferenceSecurity(f)
	if err != nil {
		return nil, empty, err
	}
	body, err := read(f)
	if err != nil {
		return nil, empty, err
	}
	after, err := captureReferenceSecurity(f)
	if err != nil {
		return nil, empty, err
	}
	current, err := os.Lstat(path)
	if err != nil {
		return nil, empty, err
	}
	if !os.SameFile(info, current) || info.Mode() != current.Mode() || !security.equal(after) {
		return nil, empty, fmt.Errorf("config security or identity changed during read")
	}
	return body, security, nil
}

func readReferenceFile(file *os.File) ([]byte, error) { return io.ReadAll(file) }

func verifyReferenceConfig(path string, info os.FileInfo, expected []byte, security referenceFileSecurity, read func(*os.File) ([]byte, error)) error {
	body, current, err := readReferenceConfig(path, info, read)
	if err != nil {
		return err
	}
	if !bytes.Equal(body, expected) || !security.equal(current) {
		return fmt.Errorf("config contents or security changed; retry after review")
	}
	return nil
}

func removeOwnedReferenceFile(path string, info os.FileInfo) {
	if current, err := os.Lstat(path); err == nil && os.SameFile(info, current) {
		_ = os.Remove(path)
	}
}

// Printed hints target PowerShell on Windows and POSIX shells elsewhere.
// Keep every supplied path in one literal argument without expansion.
func quoteReferenceHintPath(path string) string {
	if hostOS() == "windows" {
		path = strings.NewReplacer("'", "''", "\u2018", "\u2018\u2018", "\u2019", "\u2019\u2019", "\u201A", "\u201A\u201A", "\u201B", "\u201B\u201B").Replace(path)
	} else {
		path = strings.ReplaceAll(path, "'", "'\"'\"'")
	}
	return "'" + path + "'"
}

func savedReferencesInspectHint(workbook string) string {
	hint := "Review saved references before configuring semantic scope: xlflow inspect references --path " + quoteReferenceHintPath(workbook)
	if hostOS() == "darwin" {
		return hint + " --json (stdout only; manage output privately and edit configuration manually)"
	}
	return hint + " --out 'references.json'"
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
