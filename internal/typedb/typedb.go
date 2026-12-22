package typedb

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"sort"
	"strings"
	"time"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

const (
	GeneratorName         = "xlflow"
	EnvDir                = "XLFLOW_TYPE_DB_DIR"
	TypeDBCatalogRevision = 6
)

type Manifest struct {
	SchemaVersion      int                `json:"schema_version"`
	Generator          string             `json:"generator"`
	GeneratorVersion   string             `json:"generator_version"`
	CatalogRevision    int                `json:"catalog_revision"`
	GeneratedAt        string             `json:"generated_at"`
	Platform           string             `json:"platform"`
	Arch               string             `json:"arch"`
	Libraries          []ManifestLibrary  `json:"libraries"`
	Publication        string             `json:"publication,omitempty"`
	Generation         string             `json:"generation,omitempty"`
	ReferenceInventory *ManifestInventory `json:"reference_inventory,omitempty"`
}

type ManifestLibrary struct {
	Name   string `json:"name"`
	LibID  string `json:"libid"`
	Major  int    `json:"major"`
	Minor  int    `json:"minor"`
	LCID   int    `json:"lcid"`
	Source string `json:"source"`
	Output string `json:"output"`
	// NamespaceCoverage is opt-in evidence, never inferred from a successful import.
	NamespaceCoverage *NamespaceCoverage `json:"namespace_coverage,omitempty"`
}

type LibraryStatus struct {
	ManifestLibrary
	OutputPath string `json:"output_path"`
	Exists     bool   `json:"exists"`
	Stale      bool   `json:"stale"`
	Reason     string `json:"reason,omitempty"`
}

type Status struct {
	SchemaVersion    int             `json:"schema_version"`
	Generator        string          `json:"generator"`
	GeneratorVersion string          `json:"generator_version"`
	CatalogRevision  int             `json:"catalog_revision"`
	Dir              string          `json:"dir"`
	ManifestPath     string          `json:"manifest_path"`
	ManifestExists   bool            `json:"manifest_exists"`
	GeneratedAt      string          `json:"generated_at,omitempty"`
	Platform         string          `json:"platform"`
	Arch             string          `json:"arch"`
	GeneratedFiles   []string        `json:"generated_files"`
	Libraries        []LibraryStatus `json:"libraries"`
	Stale            bool            `json:"stale"`
	Reason           string          `json:"reason,omitempty"`
	SearchOrder      []string        `json:"search_order"`
}

type Options struct {
	Dir string
}

type LoadResult struct {
	DB             *vbadb.DB
	GeneratedDir   string
	GeneratedFiles []string
	Generated      bool
	Complete       bool
	Warnings       []string
	// Symbols is populated by LoadForProject. Legacy loading has no reference inventory.
	Symbols *SymbolResolver
}

func DefaultDir() (string, error) {
	if dir := strings.TrimSpace(os.Getenv(EnvDir)); dir != "" {
		return filepath.Clean(dir), nil
	}
	home, err := os.UserHomeDir()
	if err != nil {
		return "", err
	}
	return filepath.Join(home, ".xlflow", "typelib"), nil
}

func ResolveDir(dir string) (string, error) {
	if strings.TrimSpace(dir) != "" {
		return filepath.Clean(dir), nil
	}
	return DefaultDir()
}

func ManifestPath(dir string) string {
	return filepath.Join(dir, "manifest.json")
}

func ReadManifest(dir string) (Manifest, error) {
	body, err := os.ReadFile(ManifestPath(dir))
	if err != nil {
		return Manifest{}, err
	}
	var manifest Manifest
	if err := json.Unmarshal(body, &manifest); err != nil {
		return Manifest{}, err
	}
	return manifest, nil
}

// inventoryPublicationFile excludes only publisher inventory identities. Other
// similarly named JSON files remain eligible as manual declarations.
func inventoryPublicationFile(name string) bool {
	name = strings.ToLower(name)
	if name == "reference-inventory.json" {
		return true
	}
	const prefix, suffix = "reference-inventory.", ".json"
	return strings.HasPrefix(name, prefix) && strings.HasSuffix(name, suffix) &&
		validGeneration(strings.TrimSuffix(strings.TrimPrefix(name, prefix), suffix))
}

func WriteManifest(dir string, manifest Manifest) error {
	manifest.SchemaVersion = vbadb.SchemaVersion
	if manifest.Generator == "" {
		manifest.Generator = GeneratorName
	}
	if manifest.CatalogRevision == 0 {
		manifest.CatalogRevision = TypeDBCatalogRevision
	}
	if manifest.GeneratedAt == "" {
		manifest.GeneratedAt = time.Now().UTC().Format(time.RFC3339)
	}
	if manifest.Platform == "" {
		manifest.Platform = runtime.GOOS
	}
	if manifest.Arch == "" {
		manifest.Arch = runtime.GOARCH
	}
	if err := os.MkdirAll(dir, 0o755); err != nil {
		return err
	}
	body, err := json.MarshalIndent(manifest, "", "  ")
	if err != nil {
		return err
	}
	body = append(body, '\n')
	return os.WriteFile(ManifestPath(dir), body, 0o644)
}

func StatusFor(opts Options) (Status, error) {
	dir, err := ResolveDir(opts.Dir)
	if err != nil {
		return Status{}, err
	}
	status := Status{
		SchemaVersion: vbadb.SchemaVersion,
		Generator:     GeneratorName,
		Dir:           dir,
		ManifestPath:  ManifestPath(dir),
		Platform:      runtime.GOOS,
		Arch:          runtime.GOARCH,
		SearchOrder: []string{
			"embedded built-in core DB",
			"global generated TypeLib DB",
			"xlflow curated overlay",
			"project-local type DB / user override",
		},
	}
	status.GeneratedFiles = generatedFiles(dir)
	manifest, err := ReadManifest(dir)
	if err != nil {
		if errors.Is(err, os.ErrNotExist) {
			status.Stale = true
			status.Reason = "manifest_missing"
			return status, nil
		}
		return Status{}, err
	}
	status.ManifestExists = true
	status.GeneratedAt = manifest.GeneratedAt
	status.Platform = manifest.Platform
	status.Arch = manifest.Arch
	status.Generator = firstNonEmpty(manifest.Generator, status.Generator)
	status.GeneratorVersion = manifest.GeneratorVersion
	status.CatalogRevision = manifest.CatalogRevision
	if manifest.SchemaVersion != vbadb.SchemaVersion {
		status.Stale = true
		status.Reason = "schema_version_changed"
	}
	if strings.TrimSpace(manifest.Generator) != GeneratorName {
		status.Stale = true
		if status.Reason == "" {
			status.Reason = "generator_changed"
		}
	}
	if manifest.CatalogRevision != TypeDBCatalogRevision {
		status.Stale = true
		if status.Reason == "" {
			status.Reason = "catalog_revision_changed"
		}
	}
	for _, library := range manifest.Libraries {
		libStatus := LibraryStatus{
			ManifestLibrary: library,
			OutputPath:      filepath.Join(dir, library.Output),
		}
		if strings.TrimSpace(library.Output) == "" {
			libStatus.Stale = true
			libStatus.Reason = "output_missing"
		} else if _, err := os.Stat(libStatus.OutputPath); err == nil {
			libStatus.Exists = true
			if library.NamespaceCoverage != nil && library.NamespaceCoverage.SHA256 != "" || manifest.Publication == "generation-v1" {
				body, readErr := os.ReadFile(libStatus.OutputPath)
				if readErr != nil {
					libStatus.Stale, libStatus.Reason = true, "output_unreadable"
				} else if validateOutputDigest(manifest, library, body) != nil {
					libStatus.Stale, libStatus.Reason = true, "output_digest_invalid"
				}
			}
		} else if errors.Is(err, os.ErrNotExist) {
			libStatus.Stale = true
			libStatus.Reason = "output_file_missing"
		} else {
			return Status{}, err
		}
		if libStatus.Stale {
			status.Stale = true
			if status.Reason == "" {
				status.Reason = libStatus.Reason
			}
		}
		status.Libraries = append(status.Libraries, libStatus)
	}
	if len(status.Libraries) == 0 {
		status.Stale = true
		if status.Reason == "" {
			status.Reason = "no_libraries"
		}
	}
	return status, nil
}

func Clean(dir string) (string, error) {
	return CleanContext(context.Background(), dir)
}

func LoadGenerated(dir string) (*vbadb.DB, error) {
	resolved, err := ResolveDir(dir)
	if err != nil {
		return nil, err
	}
	if _, err := os.Stat(resolved); err != nil {
		return vbadb.New(), nil
	}
	manifest, manifestErr := ReadManifest(resolved)
	files, missing, err := runtimeGeneratedFiles(resolved, manifest, manifestErr)
	if err != nil {
		return nil, err
	}
	if len(missing) > 0 {
		return nil, fmt.Errorf("generated outputs are unavailable: %v", missing)
	}
	db := vbadb.New()
	for _, path := range files {
		body, err := os.ReadFile(path)
		if err != nil {
			return nil, err
		}
		if err := validateSelectedOutput(manifest, resolved, path, body); err != nil {
			return nil, err
		}
		if err := db.MergeJSON(body); err != nil {
			return nil, err
		}
	}
	return db, nil
}

func LoadForRuntime(dir string) (LoadResult, error) {
	return loadForRuntime(dir)
}

// LoadEmbedded retains compatibility positives without consulting local caches.
// Without an explicit reference inventory, misses cannot prove absence.
func LoadEmbedded() (LoadResult, error) {
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		return LoadResult{}, err
	}
	return LoadResult{DB: db, Warnings: []string{"portable-only: generated metadata is disabled; embedded metadata is partial and unresolved names cannot prove absence"}}, nil
}

func loadForRuntime(dir string) (LoadResult, error) {
	return loadForRuntimeWithManifestReader(dir, ReadManifest)
}

func loadForRuntimeWithManifestReader(dir string, readManifest func(string) (Manifest, error)) (LoadResult, error) {
	resolved, err := ResolveDir(dir)
	if err != nil {
		return LoadResult{}, err
	}
	result := LoadResult{GeneratedDir: resolved, Complete: true}
	// File selection and completeness must describe the same observation, even
	// if publication finishes while a missing-manifest fallback is being loaded.
	manifest, readManifestErr := readManifest(resolved)
	files, missing, manifestErr := runtimeGeneratedFiles(resolved, manifest, readManifestErr)
	result.GeneratedFiles = files
	if errors.Is(readManifestErr, os.ErrNotExist) {
		result.Complete = false
		result.Warnings = append(result.Warnings, "generated TypeLib manifest is missing; unresolved type-name diagnostics are disabled")
	} else if readManifestErr == nil {
		if manifest.ReferenceInventory != nil {
			result.Complete = false
			result.Warnings = append(result.Warnings, "captured TypeLib metadata requires matching project context; unresolved type-name diagnostics are disabled")
		}
		if len(manifest.Libraries) == 0 {
			result.Complete = false
			result.Warnings = append(result.Warnings, "generated TypeLib manifest contains no libraries; unresolved type-name diagnostics are disabled")
		}
		for _, warning := range manifestCompatibilityWarnings(manifest) {
			result.Complete = false
			result.Warnings = append(result.Warnings, warning)
		}
	}
	if manifestErr != nil {
		result.Complete = false
		result.Warnings = append(result.Warnings, "generated TypeLib manifest could not be loaded: "+manifestErr.Error())
	}
	for _, path := range missing {
		result.Complete = false
		result.Warnings = append(result.Warnings, "generated TypeLib output is missing: "+path)
	}
	db := vbadb.New()
	if len(files) > 0 {
		generated := vbadb.New()
		var err error
		for _, path := range files {
			var body []byte
			body, err = os.ReadFile(path)
			if err != nil {
				break
			}
			err = validateSelectedOutput(manifest, resolved, path, body)
			if err != nil {
				break
			}
			if err = generated.MergeJSON(body); err != nil {
				break
			}
		}
		if err != nil {
			result.Complete = false
			result.Warnings = append(result.Warnings, "generated type database could not be loaded: "+err.Error())
		} else {
			db = generated
			result.Generated = true
		}
	}
	if err := vbadb.LoadBuiltinInto(db); err != nil {
		return LoadResult{}, err
	}
	result.DB = db
	return result, nil
}

func manifestCompatibilityWarnings(manifest Manifest) []string {
	const suffix = "; unresolved type-name diagnostics are disabled"
	var warnings []string
	if manifest.SchemaVersion != vbadb.SchemaVersion {
		warnings = append(warnings, fmt.Sprintf("generated TypeLib manifest schema version %d is incompatible with schema version %d%s", manifest.SchemaVersion, vbadb.SchemaVersion, suffix))
	}
	if strings.TrimSpace(manifest.Generator) != GeneratorName {
		warnings = append(warnings, fmt.Sprintf("generated TypeLib manifest generator %q is incompatible with %q%s", strings.TrimSpace(manifest.Generator), GeneratorName, suffix))
	}
	if manifest.CatalogRevision != TypeDBCatalogRevision {
		warnings = append(warnings, fmt.Sprintf("generated TypeLib manifest catalog revision %d is stale; expected %d%s", manifest.CatalogRevision, TypeDBCatalogRevision, suffix))
	}
	return warnings
}

func generatedFiles(dir string) []string {
	entries, err := os.ReadDir(dir)
	if err != nil {
		return nil
	}
	var files []string
	for _, entry := range entries {
		if entry.IsDir() {
			continue
		}
		name := entry.Name()
		if strings.EqualFold(name, "manifest.json") || inventoryPublicationFile(name) || !strings.EqualFold(filepath.Ext(name), ".json") {
			continue
		}
		files = append(files, filepath.Join(dir, name))
	}
	sort.Strings(files)
	return files
}

func runtimeGeneratedFiles(dir string, manifest Manifest, err error) ([]string, []string, error) {
	if err != nil {
		if errors.Is(err, os.ErrNotExist) {
			var legacy []string
			for _, path := range generatedFiles(dir) {
				// Generation outputs are unpublished until a manifest names them.
				if !isGenerationOutput(path) {
					legacy = append(legacy, path)
				}
			}
			return legacy, nil, nil
		}
		return nil, nil, err
	}
	var files []string
	var missing []string
	for _, library := range manifest.Libraries {
		output := strings.TrimSpace(library.Output)
		if output == "" {
			missing = append(missing, library.Name)
			continue
		}
		path := runtimeOutputPath(dir, output)
		if _, err := os.Stat(path); err == nil {
			files = append(files, path)
		} else {
			missing = append(missing, path)
		}
	}
	sort.Strings(files)
	sort.Strings(missing)
	return files, missing, nil
}

func unsafeCleanTarget(path string) bool {
	cleaned := filepath.Clean(path)
	if strings.TrimSpace(cleaned) == "" || cleaned == "." {
		return true
	}
	abs, err := filepath.Abs(cleaned)
	if err != nil {
		abs = cleaned
	}
	abs = filepath.Clean(abs)
	if abs == filepath.Clean(string(os.PathSeparator)) {
		return true
	}
	if volume := filepath.VolumeName(abs); volume != "" {
		volumeRoot := filepath.Clean(volume + string(os.PathSeparator))
		if strings.EqualFold(abs, volumeRoot) {
			return true
		}
	}
	if home, err := os.UserHomeDir(); err == nil && strings.EqualFold(abs, filepath.Clean(home)) {
		return true
	}
	if cwd, err := os.Getwd(); err == nil && strings.EqualFold(abs, filepath.Clean(cwd)) {
		return true
	}
	return false
}

func validateCleanTarget(dir string) error {
	entries, err := os.ReadDir(dir)
	if errors.Is(err, os.ErrNotExist) {
		return nil
	}
	if err != nil {
		return err
	}
	if len(entries) == 0 {
		return nil
	}
	hasManifest := false
	if _, err := os.Stat(ManifestPath(dir)); err == nil {
		hasManifest = true
	} else if err != nil && !errors.Is(err, os.ErrNotExist) {
		return err
	}
	for _, entry := range entries {
		if entry.IsDir() || entry.Type()&os.ModeSymlink != 0 || (!hasManifest && !ownedPublicationFile(entry.Name())) {
			return fmt.Errorf("refusing to clean %q: does not look like a type DB directory", dir)
		}
	}
	return nil
}

func firstNonEmpty(values ...string) string {
	for _, value := range values {
		if strings.TrimSpace(value) != "" {
			return value
		}
	}
	return ""
}
