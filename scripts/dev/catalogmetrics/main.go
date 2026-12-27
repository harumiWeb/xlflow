// Command catalogmetrics is developer-only evidence collection for issue #1044.
// It does not participate in production analysis or assert reference inventories.
package main

import (
	"bufio"
	"context"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"runtime/debug"
	"sort"
	"strings"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/lspserver"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/staticanalysis/corpus"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/symbols"
)

type profile struct {
	Name      string                    `json:"name"`
	Evidence  string                    `json:"evidence"`
	Inventory typedb.ReferenceInventory `json:"inventory"`
}

// Unknown is deliberately a first-class category, never an excluded denominator.
type row struct {
	ID                     string                       `json:"id"`
	Project                string                       `json:"project"`
	File                   string                       `json:"file"`
	SourceKind             string                       `json:"source_kind"`
	Profile                string                       `json:"profile"`
	Fact                   string                       `json:"fact"`
	Kind                   string                       `json:"kind"`
	BoundKind              string                       `json:"bound_kind,omitempty"`
	Name                   string                       `json:"name"`
	Library                string                       `json:"library"`
	DemandLibrary          string                       `json:"demand_library"`
	Measurement            string                       `json:"measurement"`
	Range                  ast.Range                    `json:"range"`
	State                  typedb.ResolutionState       `json:"state"`
	Reason                 string                       `json:"reason"`
	Binding                procedureir.ResolutionStatus `json:"canonical_binding"`
	Scope                  procedureir.SymbolScope      `json:"scope,omitempty"`
	ReferenceListComplete  bool                         `json:"reference_list_complete"`
	ProjectBindingComplete bool                         `json:"project_binding_complete"`
	NamespaceComplete      bool                         `json:"namespace_complete"`
	// External lookup is a separate observation, not a replacement binder.
	CatalogState  typedb.ResolutionState `json:"catalog_state,omitempty"`
	CatalogReason string                 `json:"catalog_reason,omitempty"`
}

type projectRecord struct {
	Project           string `json:"project"`
	HostProfile       string `json:"host_profile"`
	Files             int    `json:"files"`
	BindingComplete   bool   `json:"binding_complete"`
	ReferenceEvidence string `json:"reference_evidence"`
}

func profiles() []profile {
	refs := typedb.PortableReferences()
	copyRefs := func() []typedb.Reference { return append([]typedb.Reference(nil), refs...) }
	portable := typedb.ReferenceInventory{References: copyRefs(), Complete: true}
	reordered := typedb.ReferenceInventory{References: copyRefs(), Complete: true}
	for i, j := 0, len(reordered.References)-1; i < j; i, j = i+1, j-1 {
		reordered.References[i], reordered.References[j] = reordered.References[j], reordered.References[i]
	}
	broken := typedb.ReferenceInventory{References: copyRefs(), Complete: true}
	broken.References[0].Broken = true
	unknown := typedb.ReferenceInventory{References: copyRefs(), Complete: true}
	unknown.References[0].LibID = ""
	wrong := typedb.ReferenceInventory{References: copyRefs(), Complete: true}
	wrong.References[0].Major++
	return []profile{
		{"no-reference", "No saved inventory in licensed corpus; host profile does not supply references.", typedb.ReferenceInventory{}},
		{"portable-only", "Counterfactual bounded PortableReferences profile, NOT authoritative corpus references.", portable},
		{"reordered", "Counterfactual reversed PortableReferences order.", reordered},
		{"broken", "Counterfactual VBA reference marked broken.", broken},
		{"unknown-identity", "Counterfactual VBA reference without LIBID.", unknown},
		{"wrong-version", "Counterfactual incompatible VBA major version.", wrong},
	}
}

func main() {
	if len(os.Args) > 1 && os.Args[1] == "query-owned-form" {
		if err := runOwnedFormQuery(os.Args[2:]); err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
		return
	}
	if len(os.Args) > 1 && os.Args[1] == "bounded" {
		if err := runBounded(os.Args[2:]); err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
		return
	}
	// Internal subprocess entry point for the real stdio LSP measurement. It is
	// not installed as an xlflow command and performs no TypeLib preparation.
	if len(os.Args) == 4 && os.Args[1] == "serve" {
		cfg, err := config.Load(os.Args[2])
		if err == nil {
			err = lspserver.RunStdio(lspserver.Options{RootDir: os.Args[2], Config: cfg, TypeDBDir: os.Args[3], PerformanceLog: true})
		}
		if err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
		return
	}
	if err := run(); err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}

func run() (resultErr error) {
	root := flag.String("root", ".", "repository root")
	out := flag.String("out", "", "new output directory (must not exist)")
	sourceSHA := flag.String("source-sha", "", "exact baseline/target runtime revision")
	selected := flag.String("profiles", "no-reference,portable-only,reordered,broken,unknown-identity,wrong-version", "comma-separated profile names")
	goldPath := flag.String("gold", "", "optional pinned ledger; also collect lint/analyze/real LSP diagnostics")
	python := pythonFlag(flag.CommandLine)
	flag.Parse()
	if *out == "" || *sourceSHA == "" {
		return fmt.Errorf("--out and --source-sha are required")
	}
	if err := python.prepare(); err != nil {
		return err
	}
	var err error
	*root, err = filepath.Abs(*root)
	if err != nil {
		return err
	}
	sha, err := git(*root, "rev-parse", *sourceSHA+"^{commit}")
	if err != nil {
		return err
	}
	// Prevent a run at another runtime/catalog revision being mislabeled baseline.
	delta, err := git(*root, "diff", "--name-only", sha, "--", "internal", "cmd", "go.mod", "go.sum", "testdata/static-analysis-corpus")
	if err != nil {
		return err
	}
	if delta != "" {
		return fmt.Errorf("runtime/corpus differs from --source-sha: %s", delta)
	}
	compiledSHA, err := compiledRevision(*root, sha)
	if err != nil {
		return err
	}
	chosen := []profile{}
	seenProfiles := map[string]bool{}
	for _, name := range strings.Split(*selected, ",") {
		if seenProfiles[name] {
			return fmt.Errorf("duplicate profile %q", name)
		}
		seenProfiles[name] = true
		found := false
		for _, p := range profiles() {
			if p.Name == name {
				chosen = append(chosen, p)
				found = true
				break
			}
		}
		if !found {
			return fmt.Errorf("unknown profile %q", name)
		}
	}
	if err := os.Mkdir(*out, 0o755); err != nil {
		return err
	}
	var goldInput []byte
	goldIdentity := "no-ledger"
	if *goldPath != "" {
		goldInput, err = os.ReadFile(*goldPath)
		if err != nil {
			return err
		}
		goldIdentity = digest(goldInput)
	}
	gold, err := loadGold(*root, goldInput)
	if err != nil {
		return err
	}
	goldResults := []goldResult{}
	work, err := os.MkdirTemp("", "xlflow-catalogmetrics-")
	if err != nil {
		return err
	}
	defer func() { resultErr = errors.Join(resultErr, os.RemoveAll(work)) }()
	metadata := filepath.Join(work, "empty-generated")
	if err := os.Mkdir(metadata, 0o755); err != nil {
		return err
	}
	if err := lexical(*root, *out, metadata); err != nil {
		return err
	}
	// All production adapters, including lint, must see the invocation-owned cache.
	if err := os.Setenv(typedb.EnvDir, metadata); err != nil {
		return err
	}
	manifestPath := filepath.Join(*root, "testdata/static-analysis-corpus/manifest.json")
	m, corpusRoot, err := corpus.LoadManifest(manifestPath)
	if err != nil {
		return err
	}
	for _, s := range gold {
		found := false
		for _, p := range m.Projects {
			found = found || p.Enabled && s.Project == p.ID
		}
		if !found {
			return fmt.Errorf("gold site %s targets unknown or disabled project", s.ID)
		}
	}
	inventory, err := corpus.ValidateInventory(corpusRoot, m)
	if err != nil {
		return err
	}
	if err := writeJSON(filepath.Join(*out, "inventory.json"), inventory); err != nil {
		return err
	}
	f, err := os.Create(filepath.Join(*out, "sites.jsonl"))
	if err != nil {
		return err
	}
	fileClosed := false
	defer func() {
		if !fileClosed {
			resultErr = errors.Join(resultErr, f.Close())
		}
	}()
	hash := sha256.New()
	buffer := bufio.NewWriter(io.MultiWriter(f, hash))
	encoder := json.NewEncoder(buffer)
	encoder.SetEscapeHTML(false)
	count := 0
	emit := func(r row) error { count++; return encoder.Encode(r) }
	records := []projectRecord{}
	for _, p := range m.Projects {
		if !p.Enabled {
			continue
		}
		ws, err := corpus.MaterializeThirdPartyProject(corpusRoot, p, corpus.MaterializeOptions{TempRoot: work})
		if err != nil {
			return err
		}
		docs, complete, err := documents(ws.Root)
		if err != nil {
			return errors.Join(err, ws.Close())
		}
		records = append(records, projectRecord{p.ID, p.Profile, len(docs), complete, "unknown: no exact inventory was demonstrated; host profile is not evidence"})
		for _, mode := range chosen {
			loaded, err := typedb.LoadForProject(metadata, mode.Inventory)
			if err != nil {
				return errors.Join(err, ws.Close())
			}
			project := procedureir.BuildProjectResolver(docs, nil, complete)
			resolver := semanticrefs.Resolver(project, loaded.Symbols)
			for _, doc := range docs {
				logical, ok := ws.Mappings[doc.Path]
				if !ok {
					return errors.Join(fmt.Errorf("missing source mapping: %s", doc.Path), ws.Close())
				}
				base := row{Project: p.ID, File: logical, SourceKind: doc.ModuleKind, Profile: mode.Name, Library: "unknown", DemandLibrary: "unknown", ReferenceListComplete: mode.Inventory.Complete, ProjectBindingComplete: complete, NamespaceComplete: loaded.Complete}
				annotatedEmit := func(r row) error {
					for _, s := range gold {
						if s.Project == r.Project && s.File == r.File && s.SourceRange == (span{r.Range.StartLine, r.Range.StartColumn, r.Range.EndLine, r.Range.EndColumn}) {
							r.DemandLibrary = s.Library
							r.Kind = s.Kind
							break
						}
					}
					return emit(r)
				}
				if err := collect(doc, base, resolver, loaded, annotatedEmit); err != nil {
					return errors.Join(err, ws.Close())
				}
			}
			if mode.Name == "no-reference" || mode.Name == "portable-only" {
				results, err := evaluateGold(*root, ws, mode, metadata, gold, python)
				if err != nil {
					return errors.Join(err, ws.Close())
				}
				goldResults = append(goldResults, results...)
			}
		}
		if err := ws.Close(); err != nil {
			return err
		}
		fmt.Fprintln(os.Stderr, "collected", p.ID)
	}
	if err := buffer.Flush(); err != nil {
		return err
	}
	err = f.Close()
	fileClosed = true
	if err != nil {
		return err
	}
	goldProfiles := 0
	for _, p := range chosen {
		if p.Name == "no-reference" || p.Name == "portable-only" {
			goldProfiles++
		}
	}
	if len(goldResults) != len(gold)*3*goldProfiles {
		return fmt.Errorf("gold evaluation denominator changed")
	}
	if err := writeJSON(filepath.Join(*out, "gold-results.json"), goldResults); err != nil {
		return err
	}
	metadataDigest, err := treeDigest(filepath.Join(*root, "internal/vbadb/builtin"))
	if err != nil {
		return err
	}
	bindingDigest, err := treeDigestExcept(filepath.Join(*root, "internal"), "vbadb/builtin")
	if err != nil {
		return err
	}
	corpusDigest, err := treeDigest(corpusRoot)
	if err != nil {
		return err
	}
	collectorDigest, err := treeDigest(filepath.Join(*root, "scripts/dev/catalogmetrics"))
	if err != nil {
		return err
	}
	manifestBody, err := os.ReadFile(manifestPath)
	if err != nil {
		return err
	}
	head, err := git(*root, "rev-parse", "HEAD")
	if err != nil {
		return err
	}
	build, err := parserIdentity()
	if err != nil {
		return err
	}
	pythonVersion, err := python.version(true)
	if err != nil {
		return err
	}
	goldBody, err := os.ReadFile(filepath.Join(*out, "gold-results.json"))
	if err != nil {
		return err
	}
	lexicalBody, err := os.ReadFile(filepath.Join(*out, "lexical-results.json"))
	if err != nil {
		return err
	}
	seal := map[string]any{
		"evidence_contract": 1, "gold_ledger_sha256": goldIdentity, "lexical_results_sha256": digest(lexicalBody),
		"source_sha": sha, "collector_head_sha": head, "collector_tree_sha256": collectorDigest,
		"compiled_revision": compiledSHA,
		"go_version":        runtime.Version(), "goos": runtime.GOOS, "goarch": runtime.GOARCH, "parser": build,
		"python_version":  pythonVersion,
		"manifest_sha256": digest(manifestBody), "corpus_tree_sha256": corpusDigest, "metadata_tree_sha256": metadataDigest,
		"binding_implementation_sha256": bindingDigest,
		"generated_cache":               "invocation-owned empty directory; never ambient", "profiles": chosen, "projects": records,
		"site_rows": count, "raw_sha256": hex.EncodeToString(hash.Sum(nil)),
		"gold_results_sha256": digest(goldBody), "gold_sites": len(gold),
		"interpretation": "IR facts; counterfactual profile results are not authoritative corpus semantic coverage. Unknown and unsupported rows remain in denominators.",
		"oracle":         "not executed; pending cases remain inconclusive",
	}
	return writeJSON(filepath.Join(*out, "seal.json"), seal)
}

func documents(root string) ([]procedureir.DocumentIR, bool, error) {
	cfg, err := config.Load(root)
	if err != nil {
		return nil, false, err
	}
	files, err := symbols.DiscoverProjectSourceFilesContext(context.Background(), root, cfg)
	if err != nil {
		return nil, false, err
	}
	docs := make([]procedureir.DocumentIR, 0, len(files))
	complete := true
	for _, file := range files {
		rel, err := filepath.Rel(root, file.Path)
		if err != nil {
			return nil, false, err
		}
		body, err := os.ReadFile(file.Path)
		if err != nil {
			return nil, false, err
		}
		doc, err := procedureir.BuildSource(procedureir.BuildOptions{RootDir: root, Path: filepath.ToSlash(rel), ModuleKind: file.ModuleKind}, body)
		if err != nil {
			return nil, false, err
		}
		complete = complete && !doc.Parse.HasError && !doc.Parse.HasMissing
		for _, d := range doc.Declarations {
			complete = complete && !d.Recovered && len(d.ConditionalBranches) == 0
		}
		for _, p := range doc.Procedures {
			complete = complete && !p.Symbol.Recovered && len(p.Symbol.ConditionalBranches) == 0
		}
		docs = append(docs, doc)
	}
	sort.Slice(docs, func(i, j int) bool { return docs[i].Path < docs[j].Path })
	return docs, complete, nil
}

func collect(doc procedureir.DocumentIR, base row, resolver procedureir.Resolver, loaded typedb.LoadResult, emit func(row) error) error {
	return collectContext(doc, base, resolver, loaded, emit, "conditional-or-recovered-syntax")
}

// Empty incompleteReason preserves resolver reasons for deliberately partial
// bounded project context, rather than describing omitted files as bad syntax.
func collectContext(doc procedureir.DocumentIR, base row, resolver procedureir.Resolver, loaded typedb.LoadResult, emit func(row) error, incompleteReason string) error {
	view := procedureir.ResolveView(doc, resolver)
	output := func(r row, ordinal string) error {
		r.ID = fmt.Sprintf("%s|%s|%s|%s|%d:%d:%d:%d|%s", r.Profile, r.Project, r.File, r.Fact, r.Range.StartLine, r.Range.StartColumn, r.Range.EndLine, r.Range.EndColumn, ordinal)
		if !base.ProjectBindingComplete && r.State != typedb.Resolved {
			if r.State == typedb.Absent {
				r.Reason = "bounded-project-context"
			}
			r.State = typedb.Incomplete
			if incompleteReason != "" {
				r.Reason = incompleteReason
			}
		}
		return emit(r)
	}
	for ti, t := range doc.TypeReferences {
		r := base
		r.Fact = "type-reference"
		r.Measurement = "external-type-query-only"
		r.Kind = "type"
		r.Name = t.Target
		r.Range = t.Range
		result := loaded.Symbols.Resolve(t.Target, typedb.SymbolType)
		external(&r, result)
		// This is the external type query only, not a project type-name binder.
		r.Binding = procedureir.ResolutionNotAttempted
		if result.State != typedb.Resolved {
			r.Reason = reason(base.Profile, "type", result.Reason)
		}
		if err := output(r, fmt.Sprint(ti)); err != nil {
			return err
		}
	}
	for pi, p := range doc.Procedures {
		for ai, a := range p.Accesses {
			resolved, ok := view.ResolvedAccess(pi, a.ID)
			if !ok {
				return fmt.Errorf("missing canonical access %s/%d/%d", doc.Path, pi, ai)
			}
			r := base
			r.Fact = "value-" + string(a.Mode)
			r.Measurement = "canonical-value-binding"
			r.Kind = "value-unknown"
			r.Name = a.Name
			r.Range = a.Range
			r.Binding = resolved.Resolution.Status
			r.Scope = resolved.Scope
			r.State, r.Reason = state(resolved.Resolution.Status, resolved.Scope)
			if resolved.Resolution.Status == procedureir.ResolutionExternal {
				result := loaded.Symbols.Resolve(a.Name, typedb.SymbolValue)
				if result.State != typedb.Resolved {
					result = loaded.Symbols.Resolve(a.Name, typedb.SymbolAny)
				}
				external(&r, result)
			} else if r.State == typedb.Resolved {
				r.Library = "project"
				r.BoundKind = "project-value"
			}
			if r.State == typedb.Incomplete {
				r.Reason = reason(base.Profile, "value", r.Reason)
			}
			if err := output(r, fmt.Sprintf("%d/%d", pi, ai)); err != nil {
				return err
			}
		}
		for ci, c := range p.Calls {
			resolved, ok := view.ResolvedCall(pi, c.ID)
			if !ok {
				continue
			}
			r := base
			r.Fact = "call"
			r.Measurement = "canonical-call-binding"
			r.Kind = "method-or-property"
			r.Name = c.Callee.Text
			r.Range = c.Range
			r.Binding = resolved.Resolution.Status
			r.State, r.Reason = state(r.Binding, procedureir.ScopeUnresolved)
			if r.Binding == procedureir.ResolutionMatched {
				r.Library = "project"
			} else {
				r.Reason = reason(base.Profile, "call", r.Reason)
			}
			if err := output(r, fmt.Sprintf("%d/%d", pi, ci)); err != nil {
				return err
			}
		}
		for ei, e := range p.Expressions {
			if e.Kind != procedureir.ExpressionMember {
				continue
			}
			r := base
			r.Fact = "member-expression"
			r.Measurement = "unsupported-member-binding"
			r.Kind = "method-or-property"
			r.Name = e.Text
			r.Range = e.Range
			r.State = typedb.Incomplete
			r.Binding = procedureir.ResolutionNotAttempted
			r.Reason = "unsupported-implicit-default-binding"
			if strings.HasPrefix(strings.TrimSpace(e.Text), ".") || strings.HasPrefix(strings.TrimSpace(e.Text), "!") {
				r.Reason = "unsupported-With-receiver"
			}
			if doc.ModuleKind == "form" || doc.ModuleKind == "document" {
				r.Reason = "unavailable-host-metadata"
			}
			if err := output(r, fmt.Sprintf("%d/%d", pi, ei)); err != nil {
				return err
			}
		}
	}
	return nil
}

func external(r *row, result typedb.Resolution) {
	r.CatalogState = result.State
	r.CatalogReason = result.Reason
	r.State = result.State
	if result.Library != "" {
		r.Library = result.Library
	}
	if result.Constant != nil {
		r.BoundKind = "constant-or-enum"
	} else if result.Global != nil {
		r.BoundKind = "global-function-or-property"
	}
	if result.State == typedb.Resolved {
		r.Reason = "external-symbol-query-positive"
	}
}

func state(status procedureir.ResolutionStatus, scope procedureir.SymbolScope) (typedb.ResolutionState, string) {
	// Ambiguous/incomplete project candidates can still carry ScopeProject.
	// A scope label alone must never promote them to a successful binding.
	if status == "" && scope != "" && scope != procedureir.ScopeUnresolved {
		return typedb.Resolved, "project-binding"
	}
	switch status {
	case procedureir.ResolutionMatched:
		return typedb.Resolved, "project-binding"
	case procedureir.ResolutionExternal:
		// Canonical call resolution also uses External for unchecked external,
		// host and Me receivers. Only the value path's explicit catalog query
		// can turn this placeholder into a verified external positive.
		return typedb.Incomplete, "unverified-external-or-host-binding"
	case procedureir.ResolutionUndeclared:
		return typedb.Absent, "confirmed-undeclared"
	case procedureir.ResolutionAmbiguous:
		return typedb.Incomplete, "ambiguity"
	case procedureir.ResolutionDynamic:
		return typedb.Incomplete, "late-binding"
	case procedureir.ResolutionBuiltinLike:
		return typedb.Incomplete, "builtin-like-is-not-library-binding"
	case procedureir.ResolutionMemberCall:
		return typedb.Incomplete, "unsupported-implicit-default-binding"
	default:
		return typedb.Incomplete, "partial-namespace-or-unsupported-project-binding"
	}
}

func reason(profileName, kind, detail string) string {
	if detail == "ambiguity" || detail == "late-binding" || detail == "unverified-external-or-host-binding" || strings.HasPrefix(detail, "unsupported") || strings.HasPrefix(detail, "builtin-like") {
		return detail
	}
	switch profileName {
	case "no-reference":
		return "missing-reference-inventory"
	case "broken":
		return "broken-reference-or-partial-namespace"
	case "unknown-identity":
		return "missing-library-identity-or-partial-namespace"
	case "wrong-version":
		return "incompatible-version-or-partial-namespace"
	}
	if kind == "call" {
		return "unsupported-implicit-default-binding"
	}
	return "partial-namespace-or-unreferenced-library"
}

func digest(b []byte) string                 { s := sha256.Sum256(b); return hex.EncodeToString(s[:]) }
func treeDigest(root string) (string, error) { return treeDigestExcept(root) }
func treeDigestExcept(root string, exclude ...string) (string, error) {
	h := sha256.New()
	err := filepath.WalkDir(root, func(path string, d os.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if d.IsDir() {
			if d.Name() == "__pycache__" {
				return filepath.SkipDir
			}
			rel, err := filepath.Rel(root, path)
			if err != nil {
				return err
			}
			for _, skip := range exclude {
				if filepath.ToSlash(rel) == skip {
					return filepath.SkipDir
				}
			}
			return nil
		}
		if d.Type()&os.ModeSymlink != 0 {
			return fmt.Errorf("symlink in evidence tree: %s", path)
		}
		rel, err := filepath.Rel(root, path)
		if err != nil {
			return err
		}
		b, err := os.ReadFile(path)
		if err != nil {
			return err
		}
		_, err = fmt.Fprintf(h, "%s\x00%s\n", filepath.ToSlash(rel), digest(b))
		return err
	})
	if err != nil {
		return "", err
	}
	return hex.EncodeToString(h.Sum(nil)), nil
}
func git(root string, args ...string) (string, error) {
	cmd := exec.Command("git", append([]string{"-C", root}, args...)...)
	b, err := cmd.CombinedOutput()
	if err != nil {
		return "", fmt.Errorf("git %v: %w: %s", args, err, b)
	}
	return strings.TrimSpace(string(b)), nil
}
func writeJSON(path string, value any) error {
	b, err := json.MarshalIndent(value, "", "  ")
	if err != nil {
		return err
	}
	return os.WriteFile(path, append(b, '\n'), 0o644)
}

func parserIdentity() (map[string]map[string]string, error) {
	cache, err := exec.Command("go", "env", "GOMODCACHE").Output()
	if err != nil {
		return nil, err
	}
	result := map[string]map[string]string{}
	if info, ok := debug.ReadBuildInfo(); ok {
		for _, dep := range info.Deps {
			if strings.Contains(dep.Path, "tree-sitter") {
				escaped := ""
				for _, c := range dep.Path {
					if c >= 'A' && c <= 'Z' {
						escaped += "!" + strings.ToLower(string(c))
					} else {
						escaped += string(c)
					}
				}
				body, err := os.ReadFile(filepath.Join(strings.TrimSpace(string(cache)), "cache/download", escaped, "@v", dep.Version+".info"))
				if err != nil {
					return nil, err
				}
				var info struct {
					Origin struct {
						Hash string
						Ref  string
					}
				}
				if err := json.Unmarshal(body, &info); err != nil {
					return nil, err
				}
				result[dep.Path] = map[string]string{"version": dep.Version, "module_sum": dep.Sum, "source_sha": info.Origin.Hash, "ref": info.Origin.Ref}
			}
		}
	}
	return result, nil
}

// The source worktree alone cannot identify compiled embedded catalogs. Refuse
// an old executable even if its --root was switched to the requested target.
func compiledRevision(root, claimed string) (string, error) {
	info, ok := debug.ReadBuildInfo()
	if !ok {
		return "", fmt.Errorf("compiled build provenance unavailable")
	}
	revision := ""
	modified := true
	for _, s := range info.Settings {
		switch s.Key {
		case "vcs.revision":
			revision = s.Value
		case "vcs.modified":
			modified = s.Value != "false"
		}
	}
	if err := verifyCompiledRevision(root, claimed, revision, modified); err != nil {
		return "", err
	}
	return revision, nil
}

func verifyCompiledRevision(root, claimed, compiled string, modified bool) error {
	if compiled == "" || modified {
		return fmt.Errorf("collector must be built from a clean pinned Git revision with VCS build information")
	}
	delta, err := git(root, "diff", "--name-only", compiled, claimed, "--", "internal", "cmd", "go.mod", "go.sum", "testdata/static-analysis-corpus")
	if err != nil {
		return err
	}
	if delta != "" {
		return fmt.Errorf("executable runtime/catalog differs from --source-sha; rebuild at the requested revision: %s", delta)
	}
	delta, err = git(root, "diff", "--name-only", compiled, "--", "scripts/dev/catalogmetrics")
	if err != nil {
		return err
	}
	if delta != "" {
		return fmt.Errorf("collector source differs from executable: %s", delta)
	}
	return nil
}
