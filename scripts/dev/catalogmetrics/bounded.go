package main

import (
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"os"
	"path"
	"path/filepath"
	"runtime"
	"sort"
	"strings"

	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/staticanalysis/corpus"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

type selectedDocument struct {
	project    corpus.Project
	path, kind string
	body       []byte
}

// Reject aliases instead of rewriting the pinned selection before hashing.
// Exact directory-entry spelling also rejects case aliases on Windows.
func requireCanonicalSelectedFile(root, file string) error {
	if file == "." || file == ".." || strings.HasPrefix(file, "../") || path.IsAbs(file) ||
		strings.ContainsAny(file, "\\:") || path.Clean(file) != file {
		return fmt.Errorf("selected file must use canonical slash-relative spelling: %s", file)
	}
	for _, part := range strings.Split(file, "/") {
		entries, err := os.ReadDir(root)
		if err != nil {
			return err
		}
		found := false
		for _, entry := range entries {
			if entry.Name() == part {
				found = true
				break
			}
		}
		if !found {
			return fmt.Errorf("selected file must match canonical directory spelling: %s", file)
		}
		root = filepath.Join(root, part)
	}
	return nil
}

// Preflight all selected inputs and hard budgets before the first parser call.
// Unselected files are never parsed, discovered as a project, or materialized.
func preselect(corpusRoot string, manifest corpus.Manifest, sites []goldSite) ([]selectedDocument, error) {
	return preselectWithFixture(corpusRoot, manifest, sites, "")
}

func preselectWithFixture(corpusRoot string, manifest corpus.Manifest, sites []goldSite, fixtureProject string) ([]selectedDocument, error) {
	if len(sites) == 0 || len(sites) > 32 {
		return nil, fmt.Errorf("bounded selection requires 1..32 pinned sites")
	}
	if fixtureProject != "" && fixtureProject != corpus.OwnedQueryP01ProjectID {
		return nil, fmt.Errorf("unknown explicit fixture project %q", fixtureProject)
	}
	projects := map[string]corpus.Project{}
	for _, p := range manifest.Projects {
		if p.Enabled || (fixtureProject == p.ID && p.Source.Origin == corpus.OriginOwnedFixture) {
			projects[p.ID] = p
		}
	}
	if fixtureProject != "" {
		if _, ok := projects[fixtureProject]; !ok {
			return nil, fmt.Errorf("explicit fixture project is not registered: %s", fixtureProject)
		}
	}
	files := map[string]selectedDocument{}
	anchors := map[string]bool{}
	bytes := 0
	for _, site := range sites {
		if fixtureProject != "" && site.Project != fixtureProject {
			return nil, fmt.Errorf("fixture opt-in cannot be mixed with another project: %s", site.ID)
		}
		p, ok := projects[site.Project]
		if !ok {
			return nil, fmt.Errorf("selected site targets disabled/unknown project: %s", site.ID)
		}
		if err := requireCanonicalSelectedFile(filepath.Join(corpusRoot, p.Path), site.File); err != nil {
			return nil, err
		}
		key := site.Project + "/" + site.File
		anchor := fmt.Sprintf("%s|%v", key, site.SourceRange)
		if anchors[anchor] {
			return nil, fmt.Errorf("duplicate selected source anchor: %s", site.ID)
		}
		anchors[anchor] = true
		if _, ok := files[key]; ok {
			continue
		}
		body, err := os.ReadFile(filepath.Join(corpusRoot, p.Path, site.File))
		if err != nil {
			return nil, err
		}
		if digest(body) != site.SourceSHA256 {
			return nil, fmt.Errorf("selected source digest changed: %s", site.ID)
		}
		kind := map[string]string{".bas": "standard", ".cls": "class", ".frm": "form"}[strings.ToLower(filepath.Ext(site.File))]
		for _, c := range p.Classifications {
			if strings.EqualFold(c.Path, site.File) {
				kind = c.Kind
			}
		}
		if kind == "" {
			return nil, fmt.Errorf("unsupported selected source: %s", key)
		}
		bytes += len(body)
		files[key] = selectedDocument{p, site.File, kind, body}
		if len(files) > 8 || bytes > 256*1024 {
			return nil, fmt.Errorf("bounded input budget exceeded (8 files / 256 KiB)")
		}
	}
	keys := make([]string, 0, len(files))
	for key := range files {
		keys = append(keys, key)
	}
	sort.Strings(keys)
	result := make([]selectedDocument, 0, len(keys))
	for _, key := range keys {
		result = append(result, files[key])
	}
	return result, nil
}

func validateFixtureProfile(fixtureProject, savedManifest string) error {
	if fixtureProject != "" && savedManifest == "" {
		return fmt.Errorf("--fixture-project requires --saved-profile-manifest; fixture rows are only collected under contract 3")
	}
	return nil
}

func boundedRows(inputs []selectedDocument, sites []goldSite, metadata, cacheMode string, build func(procedureir.BuildOptions, []byte) (procedureir.DocumentIR, error)) ([]row, error) {
	return boundedRowsWithProfiles(inputs, sites, metadata, cacheMode, build, profiles())
}

func boundedRowsWithProfiles(inputs []selectedDocument, sites []goldSite, metadata, cacheMode string, build func(procedureir.BuildOptions, []byte) (procedureir.DocumentIR, error), chosen []profile) ([]row, error) {
	docs := map[string][]procedureir.DocumentIR{}
	for _, input := range inputs {
		doc, err := build(procedureir.BuildOptions{Path: input.path, ModuleKind: input.kind}, input.body)
		if err != nil {
			return nil, err
		}
		docs[input.project.ID] = append(docs[input.project.ID], doc)
	}
	projects := make([]string, 0, len(docs))
	for p := range docs {
		projects = append(projects, p)
	}
	sort.Strings(projects)
	result := []row{}
	for _, mode := range chosen {
		loaded, err := typedb.LoadForProject(metadata, mode.Inventory)
		if err != nil {
			return nil, err
		}
		for _, project := range projects {
			// Omitted project files cannot certify project-wide completeness.
			resolver := semanticrefs.Resolver(procedureir.BuildProjectResolver(docs[project], nil, false), loaded.Symbols)
			gather := func() ([]row, error) {
				rows := []row{}
				seen := map[string]bool{}
				for _, doc := range docs[project] {
					base := row{Project: project, File: doc.Path, SourceKind: doc.ModuleKind, Profile: mode.Name, Library: "unknown", DemandLibrary: "unknown", ReferenceListComplete: mode.Inventory.Complete, NamespaceComplete: loaded.Complete}
					emit := func(r row) error {
						for _, site := range sites {
							if site.Project == project && site.File == doc.Path && site.SourceRange == (span{r.Range.StartLine, r.Range.StartColumn, r.Range.EndLine, r.Range.EndColumn}) {
								seen[site.ID] = true
								r.DemandLibrary = site.Library
								r.Kind = site.Kind
								rows = append(rows, r)
							}
						}
						return nil
					}
					reason := ""
					if doc.Parse.HasError || doc.Parse.HasMissing {
						reason = "conditional-or-recovered-syntax"
					}
					if err := collectContext(doc, base, resolver, loaded, emit, reason); err != nil {
						return nil, err
					}
				}
				for _, site := range sites {
					if site.Project == project && !seen[site.ID] {
						return nil, fmt.Errorf("selected site has no exact canonical fact: %s (retain unresolved selection; do not discard)", site.ID)
					}
				}
				return rows, nil
			}
			if cacheMode == "warm" {
				if _, err := gather(); err != nil {
					return nil, err
				}
			}
			rows, err := gather()
			if err != nil {
				return nil, err
			}
			result = append(result, rows...)
		}
	}
	return result, nil
}

func runBounded(args []string) (resultErr error) {
	flags := flag.NewFlagSet("bounded", flag.ContinueOnError)
	root := flags.String("root", ".", "repository root")
	out := flags.String("out", "", "new output directory")
	source := flags.String("source-sha", "", "exact runtime SHA")
	selection := flags.String("sites", "", "subset of existing gold-site JSONL schema")
	cache := flags.String("cache-mode", "cold", "cold or warm resolver reuse; not a performance result")
	fixtureProject := flags.String("fixture-project", "", "explicit registered developer-only fixture project")
	savedManifest := flags.String("saved-profile-manifest", "", "explicit single-cohort synthetic saved-inventory measurement manifest")
	python := pythonFlag(flags)
	if err := flags.Parse(args); err != nil {
		return err
	}
	if flags.NArg() != 0 {
		return fmt.Errorf("unexpected bounded arguments")
	}
	if *out == "" || *source == "" || *selection == "" || (*cache != "cold" && *cache != "warm") {
		return fmt.Errorf("require --out --source-sha --sites and cold/warm cache mode")
	}
	if err := validateFixtureProfile(*fixtureProject, *savedManifest); err != nil {
		return err
	}
	if err := python.prepare(); err != nil {
		return err
	}
	abs, err := filepath.Abs(*root)
	if err != nil {
		return err
	}
	*root = abs
	sha, err := git(*root, "rev-parse", *source+"^{commit}")
	if err != nil {
		return err
	}
	delta, err := git(*root, "diff", "--name-only", sha, "--", "internal", "cmd", "go.mod", "go.sum", "testdata/static-analysis-corpus")
	if err != nil {
		return err
	}
	if delta != "" {
		return fmt.Errorf("runtime/corpus differs from --source-sha: %s", delta)
	}
	compiled, err := compiledRevision(*root, sha)
	if err != nil {
		return err
	}
	ledger, err := os.ReadFile(*selection)
	if err != nil {
		return err
	}
	sites, err := loadGold(*root, ledger)
	if err != nil {
		return err
	}
	manifestPath := filepath.Join(*root, "testdata/static-analysis-corpus/manifest.json")
	manifest, corpusRoot, err := corpus.LoadManifest(manifestPath)
	if err != nil {
		return err
	}
	inventory, err := corpus.ValidateInventory(corpusRoot, manifest)
	if err != nil {
		return err
	}
	inputs, err := preselectWithFixture(corpusRoot, manifest, sites, *fixtureProject)
	if err != nil {
		return err
	}
	chosen := profiles()
	var saved *savedProfileEvidence
	savedProvided := false
	flags.Visit(func(f *flag.Flag) {
		if f.Name == "saved-profile-manifest" {
			savedProvided = true
		}
	})
	if savedProvided {
		mode, evidence, err := loadSavedProfile(*root, *savedManifest, ledger, inputs)
		if err != nil {
			return err
		}
		chosen, saved = []profile{mode}, &evidence
	}
	work, err := os.MkdirTemp("", "metrics-bounded-")
	if err != nil {
		return err
	}
	defer func() { resultErr = errors.Join(resultErr, os.RemoveAll(work)) }()
	metadata := filepath.Join(work, "empty-generated")
	if err := os.Mkdir(metadata, 0o755); err != nil {
		return err
	}
	rows, err := boundedRowsWithProfiles(inputs, sites, metadata, *cache, procedureir.BuildSource, chosen)
	if err != nil {
		return err
	}
	if err := os.Mkdir(*out, 0o755); err != nil {
		return err
	}
	if err := lexical(*root, *out, metadata); err != nil {
		return err
	}
	if err := writeJSON(filepath.Join(*out, "gold-results.json"), []goldResult{}); err != nil {
		return err
	}
	if err := writeJSON(filepath.Join(*out, "inventory.json"), inventory); err != nil {
		return err
	}
	raw := []byte{}
	for _, r := range rows {
		b, err := json.Marshal(r)
		if err != nil {
			return err
		}
		raw = append(raw, b...)
		raw = append(raw, '\n')
	}
	if err := os.WriteFile(filepath.Join(*out, "sites.jsonl"), raw, 0o644); err != nil {
		return err
	}
	head, err := git(*root, "rev-parse", "HEAD")
	if err != nil {
		return err
	}
	parser, err := parserIdentity()
	if err != nil {
		return err
	}
	pythonVersion, err := python.version(false)
	if err != nil {
		return err
	}
	seal := map[string]any{
		"evidence_contract": 2, "source_sha": sha, "compiled_revision": compiled, "collector_head_sha": head,
		"collection_mode": "bounded-canonical-selected-files", "cache_mode": *cache,
		"selection_sha256": digest(ledger), "gold_ledger_sha256": digest(ledger), "gold_sites": 0,
		"site_rows": len(rows), "raw_sha256": digest(raw), "parser": parser,
		"go_version": runtime.Version(), "goos": runtime.GOOS, "goarch": runtime.GOARCH,
		"python_version": pythonVersion, "profiles": profiles(),
		"selected_documents": len(inputs), "project_binding_complete": false,
		"oracle": "not executed; unbound", "generated_cache": "invocation-owned empty directory; never ambient",
		"interpretation": "Selected-file canonical research; gold diagnostics not evaluated; not corpus accuracy or performance evidence",
	}
	if *fixtureProject != "" {
		seal["fixture_project_opt_in"] = *fixtureProject
		seal["fixture_project_origin"] = corpus.OriginOwnedFixture
		seal["measurement_scope"] = "registered-synthetic-fixture-only"
		seal["real_project_accuracy_included"] = false
	}
	refs, _ := json.Marshal(profiles())
	selectedHashes := map[string]string{}
	for _, input := range inputs {
		selectedHashes[input.project.ID+"/"+input.path] = digest(input.body)
	}
	seal["selected_source_sha256"] = selectedHashes
	seal["cache_scope"] = "resolver reuse only; OS filesystem cache uncontrolled; no performance evidence"
	seal["reference_profiles_sha256"] = digest(refs)
	for field, path := range map[string]string{"manifest_sha256": manifestPath, "lexical_results_sha256": filepath.Join(*out, "lexical-results.json"), "gold_results_sha256": filepath.Join(*out, "gold-results.json")} {
		b, err := os.ReadFile(path)
		if err != nil {
			return err
		}
		seal[field] = digest(b)
	}
	for field, path := range map[string]string{"metadata_tree_sha256": filepath.Join(*root, "internal/vbadb/builtin"), "corpus_tree_sha256": corpusRoot, "collector_tree_sha256": filepath.Join(*root, "scripts/dev/catalogmetrics")} {
		h, err := treeDigest(path)
		if err != nil {
			return err
		}
		seal[field] = h
	}
	seal["binding_implementation_sha256"], err = treeDigestExcept(filepath.Join(*root, "internal"), "vbadb/builtin")
	if err != nil {
		return err
	}
	if saved != nil {
		if err := writeJSON(filepath.Join(*out, "saved-profile.json"), saved); err != nil {
			return err
		}
		body, err := os.ReadFile(filepath.Join(*out, "saved-profile.json"))
		if err != nil {
			return err
		}
		seal["evidence_contract"], seal["collection_mode"] = 3, savedProfileMode
		seal["reference_profiles_sha256"], seal["saved_profile_sha256"] = digest(body), digest(body)
		seal["profiles"] = []map[string]any{{"name": saved.Name, "evidence": saved.Role, "inventory": map[string]any{"complete": false}}}
		seal["saved_profile_manifest_sha256"], seal["saved_inventory_sha256"], seal["saved_provenance_sha256"] = saved.ManifestSHA256, saved.InventorySHA256, saved.ProvenanceSHA256
		seal["cohort_revision"], seal["source_role"] = saved.CohortRevision, saved.Role
		seal["reference_list_complete"], seal["authoritative_corpus_reference_profiles"] = false, 0
		seal["lexical_profile"] = "legacy-unscoped-catalog-presence"
	}
	return writeJSON(filepath.Join(*out, "seal.json"), seal)
}
