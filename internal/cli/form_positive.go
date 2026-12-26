package cli

import (
	"bytes"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"unicode/utf16"
	"unicode/utf8"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/output"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/harumiWeb/xlflow/internal/vba/sourceencoding"
	"github.com/harumiWeb/xlflow/internal/vba/symbols"
)

// This manifest asserts a relationship; eligibility and hashes cannot discover
// or prove ownership. There is deliberately no list, reload or shared cache.
type formPositiveManifest struct {
	SchemaVersion  int                     `json:"schemaVersion"`
	Component      string                  `json:"component"`
	Assertion      intel.FormPairAssertion `json:"assertion"`
	Code           string                  `json:"code"`
	Designer       string                  `json:"designer"`
	CodeSHA256     string                  `json:"codeSHA256"`
	DesignerSHA256 string                  `json:"designerSHA256"`
}

type formPositivePayload struct {
	Target        string                 `json:"target"`
	SchemaVersion int                    `json:"schemaVersion"`
	Query         string                 `json:"query"`
	Position      intel.Position         `json:"position"`
	Manifest      formPositiveManifest   `json:"manifest"`
	Revision      intel.FormPairRevision `json:"revision"`
	Hover         *intel.Hover           `json:"hover"`
	Completions   []intel.Completion     `json:"completions"`
}

func (a *app) inspectFormPositiveCommand(flags *inspectSharedFlags) *cobra.Command {
	var manifest, query, position string
	cmd := &cobra.Command{
		Use: "form-positive", Short: "Query an explicitly owned saved UserForm pair (JSON only)", Args: cobra.ExactArgs(0),
		Annotations: map[string]string{jsonOnlyAnnotation: "true"},
		Long:        "Read a version-1 explicit pair manifest and query A1 Me direct/literal-Controls positives. Always emits JSON; only --format json is accepted for this subcommand. Paths are relative to the current project root. --position is 1-based line:UTF-16-character; payload ranges are 0-based UTF-16. No Excel, discovery, generated TypeDB, diagnostics or LSP adapter is used. Unknown is not absence.",
		RunE: func(cmd *cobra.Command, args []string) error {
			a.json = true // This dedicated command always emits the JSON envelope.
			fail := func(err error) error {
				return a.writeFailure("inspect", output.ExitConfig, "form_positive_input_invalid", err)
			}
			if flags.format != "text" && flags.format != "json" || cmd.Flags().Changed("format") && flags.format != "json" {
				return fail(fmt.Errorf("form-positive supports only JSON output"))
			}
			if query != "hover" && query != "completion" {
				return fail(fmt.Errorf("--query must be hover or completion"))
			}
			pos, err := parseFormPositivePosition(position)
			if err != nil {
				return fail(err)
			}
			cfg, err := a.loadConfig("inspect")
			if err != nil {
				return err
			}
			input, supplied, err := loadFormPositivePair(a.cwd, cfg, manifest)
			if err != nil {
				return fail(err)
			}
			if err := validateFormPositivePosition(input.Code.Source, pos); err != nil {
				return fail(err)
			}
			view, err := intel.PrepareOwnedFormPositiveView(input)
			if err != nil {
				return fail(err)
			}
			db, err := typedb.LoadEmbedded()
			if err != nil {
				return a.writeFailure("inspect", output.ExitEnvironment, "form_positive_metadata_failed", err)
			}
			q, err := (intel.Analyzer{DB: db.DB, SourceOnly: true}).NewPositiveFormQueries(input, view)
			if err != nil {
				return fail(err)
			}
			defer q.Close()
			payload := formPositivePayload{Target: "form-positive", SchemaVersion: 1, Query: query, Position: pos, Manifest: supplied, Revision: input.Revision, Completions: []intel.Completion{}}
			if query == "hover" {
				payload.Hover, err = q.Hover(pos)
			} else {
				payload.Completions, err = q.Completions(pos)
				if payload.Completions == nil {
					payload.Completions = []intel.Completion{}
				}
			}
			if err != nil {
				return a.writeFailure("inspect", output.ExitEnvironment, "form_positive_query_failed", err)
			}
			env := output.New("inspect")
			env.Inspect = payload
			env.Warnings = db.Warnings
			return a.write(env, output.ExitSuccess)
		},
	}
	cmd.Flags().StringVar(&manifest, "manifest", "", "required version-1 JSON manifest selecting one pinned code/frm pair")
	cmd.Flags().StringVar(&query, "query", "", "required positive query: hover or completion")
	cmd.Flags().StringVar(&position, "position", "", "required 1-based line:UTF-16-character in the pinned code")
	return cmd
}

func parseFormPositivePosition(value string) (intel.Position, error) {
	parts := strings.Split(value, ":")
	if len(parts) == 2 {
		line, e1 := strconv.Atoi(parts[0])
		character, e2 := strconv.Atoi(parts[1])
		if e1 == nil && e2 == nil && line > 0 && character > 0 {
			return intel.Position{Line: line - 1, Character: character - 1}, nil
		}
	}
	return intel.Position{}, fmt.Errorf("--position must be a positive line:UTF-16-character pair")
}

func validateFormPositivePosition(source string, pos intel.Position) error {
	lines := strings.Split(strings.ReplaceAll(strings.ReplaceAll(source, "\r\n", "\n"), "\r", "\n"), "\n")
	if pos.Line >= len(lines) {
		return fmt.Errorf("--position is outside the pinned code")
	}
	units := utf16.Encode([]rune(lines[pos.Line]))
	if pos.Character > len(units) || pos.Character > 0 && pos.Character < len(units) && units[pos.Character] >= 0xdc00 && units[pos.Character] <= 0xdfff {
		return fmt.Errorf("--position is outside the line or splits a UTF-16 surrogate pair")
	}
	return nil
}

func decodeFormPositiveManifest(data []byte) (formPositiveManifest, error) {
	var manifest formPositiveManifest
	if !utf8.Valid(data) {
		return manifest, fmt.Errorf("manifest must be valid UTF-8")
	}
	allowed := map[string]bool{"schemaVersion": true, "component": true, "assertion": true, "code": true, "designer": true, "codeSHA256": true, "designerSHA256": true}
	decoder := json.NewDecoder(bytes.NewReader(data))
	first, err := decoder.Token()
	if err != nil || first != json.Delim('{') {
		return manifest, fmt.Errorf("manifest must be one JSON object")
	}
	fields := map[string]json.RawMessage{}
	for decoder.More() {
		token, err := decoder.Token()
		if err != nil {
			return manifest, err
		}
		key, ok := token.(string)
		if !ok || !allowed[key] {
			return manifest, fmt.Errorf("unknown manifest field %v", token)
		}
		if _, exists := fields[key]; exists {
			return manifest, fmt.Errorf("duplicate manifest field %s", key)
		}
		var raw json.RawMessage
		if err := decoder.Decode(&raw); err != nil {
			return manifest, err
		}
		fields[key] = raw
	}
	if _, err := decoder.Token(); err != nil {
		return manifest, err
	}
	if _, err := decoder.Token(); err != io.EOF {
		return manifest, fmt.Errorf("manifest has trailing JSON")
	}
	if len(fields) != len(allowed) {
		return manifest, fmt.Errorf("manifest requires all seven fields")
	}
	canonical, err := json.Marshal(fields)
	if err != nil {
		return manifest, err
	}
	if err := json.Unmarshal(canonical, &manifest); err != nil {
		return manifest, err
	}
	if manifest.SchemaVersion != 1 || manifest.Assertion != intel.ExplicitOwnedFormPair {
		return manifest, fmt.Errorf("manifest requires schemaVersion 1 and explicit-owned-pair assertion")
	}
	for _, pin := range []string{manifest.CodeSHA256, manifest.DesignerSHA256} {
		decoded, err := hex.DecodeString(pin)
		if err != nil || len(decoded) != sha256.Size {
			return manifest, fmt.Errorf("manifest requires exact SHA256 pins")
		}
	}
	return manifest, nil
}

// Read each explicitly named file once. Pins bind those exact copies to the
// manifest cohort, even if disk changes later; no prior request can be reused.
func loadFormPositivePair(root string, cfg config.Config, manifestPath string) (intel.OwnedFormPairInput, formPositiveManifest, error) {
	return loadFormPositivePairWithOpenRoot(root, cfg, manifestPath, os.OpenRoot)
}

func loadFormPositivePairWithOpenRoot(root string, cfg config.Config, manifestPath string, openRoot func(string) (*os.Root, error)) (input intel.OwnedFormPairInput, supplied formPositiveManifest, err error) {
	if !formPositiveRootSupported {
		return input, supplied, fmt.Errorf("form-positive rooted input reading is unsupported on %s", runtime.GOOS)
	}
	root, err = filepath.Abs(root)
	if err != nil {
		return input, supplied, err
	}
	root, err = filepath.EvalSymlinks(root)
	if err != nil {
		return input, supplied, err
	}
	files, err := openRoot(root)
	if err != nil {
		return input, supplied, err
	}
	defer func() {
		if closeErr := files.Close(); err == nil {
			err = closeErr
		}
	}()
	manifestFile, err := formPositivePath(root, manifestPath)
	if err != nil {
		return input, supplied, err
	}
	data, manifestInfo, err := readFormPositiveFile(files, manifestPath)
	if err != nil {
		return input, supplied, err
	}
	supplied, err = decodeFormPositiveManifest(data)
	if err != nil {
		return input, supplied, err
	}
	code, err := formPositivePath(root, supplied.Code)
	if err != nil {
		return input, supplied, err
	}
	designer, err := formPositivePath(root, supplied.Designer)
	if err != nil {
		return input, supplied, err
	}
	if strings.EqualFold(code, designer) {
		return input, supplied, fmt.Errorf("pair paths collide")
	}
	file, eligible, err := symbols.SourceFileForPath(root, cfg, code)
	if err != nil || !eligible || file.ModuleKind != "form" || !strings.EqualFold(filepath.Ext(code), ".bas") || !strings.EqualFold(filepath.Ext(designer), ".frm") {
		return input, supplied, fmt.Errorf("pair requires configured form code (.bas) and raw Designer (.frm)")
	}
	formsRoot, err := filepath.Abs(filepath.Join(root, cfg.Src.Forms))
	if err != nil {
		return input, supplied, err
	}
	rel, err := filepath.Rel(formsRoot, designer)
	if err != nil || rel == ".." || strings.HasPrefix(rel, ".."+string(filepath.Separator)) {
		return input, supplied, fmt.Errorf("designer must be inside the configured forms root")
	}
	codeData, codeInfo, err := readFormPositiveFile(files, supplied.Code)
	if err != nil {
		return input, supplied, err
	}
	designerData, designerInfo, err := readFormPositiveFile(files, supplied.Designer)
	if err != nil {
		return input, supplied, err
	}
	if os.SameFile(codeInfo, designerInfo) || os.SameFile(codeInfo, manifestInfo) || os.SameFile(designerInfo, manifestInfo) {
		return input, supplied, fmt.Errorf("input file identities collide")
	}
	for index, source := range [][]byte{codeData, designerData} {
		if err := sourceencoding.Validate([]string{code, designer}[index], source); err != nil {
			return input, supplied, err
		}
	}
	manifestHash := sha256.Sum256(data)
	input = intel.OwnedFormPairInput{
		Code:      intel.Document{Path: filepath.ToSlash(code), ModuleKind: "form", Source: string(codeData)},
		Designer:  intel.Document{Path: filepath.ToSlash(designer), ModuleKind: "form", Source: string(designerData)},
		Component: supplied.Component, Assertion: supplied.Assertion, CodeSHA256: supplied.CodeSHA256, DesignerSHA256: supplied.DesignerSHA256,
		Revision: intel.FormPairRevision{Owner: "one-shot:" + filepath.ToSlash(manifestFile) + ":" + hex.EncodeToString(manifestHash[:]), Lifecycle: 1, Generation: 1},
	}
	return input, supplied, nil
}

func formPositivePath(root, value string) (string, error) {
	// Use one portable path spelling on both platforms. Case aliases and file
	// identity aliases are rejected separately rather than treated as authority.
	if value == "" || strings.ContainsAny(value, "\\:\x00") || filepath.IsAbs(value) || filepath.ToSlash(filepath.Clean(value)) != value || value == "." || value == ".." || strings.HasPrefix(value, "../") {
		return "", fmt.Errorf("manifest paths must be canonical project-relative slash paths")
	}
	full := filepath.Join(root, filepath.FromSlash(value))
	resolved, err := filepath.EvalSymlinks(full)
	if err != nil {
		return "", err
	}
	if resolved != full {
		return "", fmt.Errorf("manifest paths must not traverse symlinks or aliases")
	}
	return full, nil
}

func readFormPositiveFile(root *os.Root, path string) (data []byte, info os.FileInfo, err error) {
	return readFormPositiveFileWithOpen(root, path, func(path string) (*os.File, error) {
		return openFormPositiveFile(root, path)
	})
}

// The opener is request-local so descriptor replacement races can be tested
// without mutable process-wide hooks. All eligibility checks remain here.
func readFormPositiveFileWithOpen(root *os.Root, path string, open func(string) (*os.File, error)) (data []byte, info os.FileInfo, err error) {
	before, err := root.Lstat(path)
	if err != nil {
		return nil, nil, err
	}
	if !before.Mode().IsRegular() {
		return nil, nil, fmt.Errorf("input must be a regular file")
	}
	file, err := open(path)
	if err != nil {
		return nil, nil, err
	}
	defer func() {
		if closeErr := file.Close(); err == nil {
			err = closeErr
		}
	}()
	info, err = file.Stat()
	if err != nil {
		return nil, nil, err
	}
	if !info.Mode().IsRegular() || !os.SameFile(before, info) {
		return nil, nil, fmt.Errorf("input must remain the selected regular file")
	}
	data, err = io.ReadAll(file)
	return data, info, err
}
