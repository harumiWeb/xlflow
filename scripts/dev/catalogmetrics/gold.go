package main

import (
	"bufio"
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"unicode/utf16"

	"github.com/harumiWeb/xlflow/internal/analyze"
	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/lint"
	"github.com/harumiWeb/xlflow/internal/staticanalysis/corpus"
	"github.com/harumiWeb/xlflow/internal/staticanalysis/rules"
)

// Source ranges and CLI diagnostic ranges are one-based UTF-8 byte columns;
// LSP ranges are zero-based UTF-16 code units. Neither is inferred from snapshots.
type span struct {
	StartLine   int `json:"start_line"`
	StartColumn int `json:"start_column"`
	EndLine     int `json:"end_line"`
	EndColumn   int `json:"end_column"`
}
type expectation struct {
	Verdict  string `json:"verdict"` // valid, invalid, inconclusive
	Code     string `json:"code"`
	Severity string `json:"severity"`
	Count    int    `json:"count"`
	Range    span   `json:"range"`
}
type goldSite struct {
	ID               string                 `json:"id"`
	Project          string                 `json:"project"`
	File             string                 `json:"file"`
	SourceSHA256     string                 `json:"source_sha256"`
	SourceRange      span                   `json:"source_range"`
	Token            string                 `json:"token"`
	Kind             string                 `json:"kind"`
	Library          string                 `json:"declaring_library"`
	ReferenceProfile string                 `json:"reference_profile"`
	ExpectedBinding  string                 `json:"expected_binding"`
	Evidence         []string               `json:"evidence"`
	Stratum          string                 `json:"stratum"`
	Oracle           string                 `json:"oracle"`
	Diagnostics      map[string]expectation `json:"diagnostics"`
}
type observedDiagnostic struct {
	Surface  string `json:"surface"`
	File     string `json:"file"`
	Code     string `json:"code"`
	Severity string `json:"severity"`
	Range    span   `json:"range"`
}
type goldResult struct {
	ID                          string               `json:"id"`
	Profile                     string               `json:"profile"`
	Surface                     string               `json:"surface"`
	ConfigSHA256                string               `json:"config_sha256"`
	Verdict                     string               `json:"verdict"`
	Expected                    expectation          `json:"expected"`
	Observed                    []observedDiagnostic `json:"observed"`
	TP                          int                  `json:"tp"`
	FP                          int                  `json:"fp"`
	FN                          int                  `json:"fn"`
	Inconclusive                int                  `json:"inconclusive"`
	RangeOrMultiplicityMismatch bool                 `json:"range_or_multiplicity_mismatch"`
}

func loadGold(root, path string) (sites []goldSite, resultErr error) {
	if path == "" {
		return nil, nil
	}
	f, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	defer func() { resultErr = errors.Join(resultErr, f.Close()) }()
	seen := map[string]bool{}
	scanner := bufio.NewScanner(f)
	for scanner.Scan() {
		var s goldSite
		d := json.NewDecoder(bytes.NewReader(scanner.Bytes()))
		d.DisallowUnknownFields()
		if err := d.Decode(&s); err != nil {
			return nil, err
		}
		if s.ID == "" || seen[s.ID] || s.Token == "" || s.Library == "" || len(s.Evidence) == 0 || s.ReferenceProfile == "" || s.ExpectedBinding == "" || s.Oracle == "" {
			return nil, fmt.Errorf("invalid or duplicate gold identity %s", s.ID)
		}
		seen[s.ID] = true
		clean := filepath.ToSlash(filepath.Clean(s.File))
		if filepath.IsAbs(s.File) || strings.HasPrefix(clean, "../") || strings.Contains(clean, ":") || s.Project == "" || strings.ContainsAny(s.Project, "/\\:") {
			return nil, fmt.Errorf("invalid gold path %s", s.ID)
		}
		body, err := os.ReadFile(filepath.Join(root, "testdata/static-analysis-corpus/projects/third_party", s.Project, s.File))
		if err != nil {
			return nil, err
		}
		if digest(body) != s.SourceSHA256 {
			return nil, fmt.Errorf("gold source digest changed: %s", s.ID)
		}
		lines := strings.Split(strings.ReplaceAll(string(body), "\r\n", "\n"), "\n")
		r := s.SourceRange
		if r.StartLine < 1 || r.StartLine > len(lines) || r.EndLine != r.StartLine || r.StartColumn < 1 || r.EndColumn <= r.StartColumn || r.EndColumn > len(lines[r.StartLine-1])+1 || lines[r.StartLine-1][r.StartColumn-1:r.EndColumn-1] != s.Token {
			return nil, fmt.Errorf("gold source range drift: %s", s.ID)
		}
		for _, surface := range []string{"lint", "analyze", "lsp"} {
			e, ok := s.Diagnostics[surface]
			if !ok || (e.Verdict != "valid" && e.Verdict != "invalid" && e.Verdict != "inconclusive") || e.Code == "" || e.Count < 0 || (e.Verdict == "invalid" && e.Count == 0) {
				return nil, fmt.Errorf("invalid gold expectation %s/%s", s.ID, surface)
			}
		}
		sites = append(sites, s)
	}
	return sites, scanner.Err()
}

func evaluateGold(repo string, ws corpus.MaterializedWorkspace, mode profile, metadata string, gold []goldSite) ([]goldResult, error) {
	sites := []goldSite{}
	wanted := map[string]bool{}
	for _, s := range gold {
		if s.Project == strings.TrimPrefix(ws.ProjectID, "third_party/") {
			sites = append(sites, s)
			wanted[s.File] = true
		}
	}
	if len(sites) == 0 {
		return nil, nil
	}
	cfg, err := config.Load(ws.Root)
	if err != nil {
		return nil, err
	}
	// This ledger evaluates VB029 only. Preserve host/source policy while
	// disabling unrelated configurable advisory rules in all three surfaces.
	// The ordinary full corpus workflow remains a separate read-only check.
	for _, r := range rules.All() {
		if r.ID != "VB029" && r.Configurable {
			if r.Family == rules.FamilyLint {
				config.SetLintRuleEnabled(&cfg.Lint, r.ID, false)
			} else {
				config.SetAnalyzeRuleEnabled(&cfg.Analyze, r.ID, false)
			}
		}
	}
	cfg.Semantic = config.SemanticConfig{ReferencesComplete: mode.Inventory.Complete}
	for _, r := range mode.Inventory.References {
		cfg.Semantic.References = append(cfg.Semantic.References, config.SemanticReference{Name: r.Name, LibID: r.LibID, Major: r.Major, Minor: r.Minor, LCID: r.LCID, Broken: r.Broken})
	}
	// config.Write is create-only. This config belongs to the isolated adapter.
	configPath := filepath.Join(ws.Root, config.FileName)
	if err := os.Remove(configPath); err != nil {
		return nil, err
	}
	if err := config.Write(configPath, cfg); err != nil {
		return nil, err
	}
	configBody, err := os.ReadFile(configPath)
	if err != nil {
		return nil, err
	}
	configDigest := digest(configBody)
	observed := []observedDiagnostic{}
	// Bind the whole project before selecting ledger sites. A PathFilter can
	// remove declaring modules or deliberately make project binding incomplete.
	linter := lint.Linter{RootDir: ws.Root, Config: cfg}
	lr, err := linter.RunResult()
	if err != nil {
		return nil, err
	}
	mapFile := func(file string) (string, error) {
		if filepath.IsAbs(file) {
			rel, err := filepath.Rel(ws.Root, file)
			if err != nil {
				return "", err
			}
			file = rel
		}
		logical, ok := ws.Mappings[filepath.ToSlash(file)]
		if !ok {
			return "", fmt.Errorf("diagnostic mapping missing: %s", file)
		}
		return logical, nil
	}
	for _, d := range lr.Issues {
		file, err := mapFile(d.File)
		if err != nil {
			return nil, err
		}
		observed = append(observed, observedDiagnostic{"lint", file, d.Code, d.Severity, cliSpan(d.Line, d.Column, d.EndLine, d.EndColumn)})
	}
	ar, err := (analyze.Analyzer{RootDir: ws.Root, Config: cfg}).RunResult()
	if err != nil {
		return nil, err
	}
	if ar.AnalyzedFiles == 0 {
		return nil, fmt.Errorf("gold analyzer discovered no selected source files")
	}
	for _, d := range ar.Findings {
		file, err := mapFile(d.File)
		if err != nil {
			return nil, err
		}
		observed = append(observed, observedDiagnostic{"analyze", file, d.Code, d.Severity, cliSpan(d.Line, d.Column, d.EndLine, d.EndColumn)})
	}
	// The Python probe waits for an accepted Full publication, then uses a
	// protocol response barrier before reading the last publication. It measures
	// a ranged comment append in an unsaved overlay and a separate fresh server.
	executable, err := os.Executable()
	if err != nil {
		return nil, err
	}
	request := map[string]any{"workspace": ws.Root, "metadata": metadata, "mappings": ws.Mappings, "files": wanted, "server": executable}
	requestPath := filepath.Join(ws.Root, "metrics-lsp-request.json")
	if err := writeJSON(requestPath, request); err != nil {
		return nil, err
	}
	cmd := exec.Command("python3", filepath.Join(repo, "scripts/dev/catalogmetrics/lsp_probe.py"), requestPath)
	var stderr bytes.Buffer
	cmd.Stderr = &stderr
	body, err := cmd.Output()
	if err != nil {
		return nil, fmt.Errorf("LSP probe: %w: %s", err, stderr.String())
	}
	var lsp []observedDiagnostic
	if err := json.Unmarshal(body, &lsp); err != nil {
		return nil, err
	}
	observed = append(observed, lsp...)
	results := []goldResult{}
	for _, s := range sites {
		for _, surface := range []string{"lint", "analyze", "lsp"} {
			e := s.Diagnostics[surface]
			r := goldResult{ID: s.ID, Profile: mode.Name, Surface: surface, ConfigSHA256: configDigest, Verdict: e.Verdict, Expected: e, Observed: []observedDiagnostic{}}
			area := s.SourceRange
			if surface == "lsp" {
				body, err := os.ReadFile(filepath.Join(repo, "testdata/static-analysis-corpus/projects/third_party", s.Project, s.File))
				if err != nil {
					return nil, err
				}
				line := strings.Split(strings.ReplaceAll(string(body), "\r\n", "\n"), "\n")[area.StartLine-1]
				area = span{area.StartLine - 1, len(utf16.Encode([]rune(line[:area.StartColumn-1]))), area.EndLine - 1, len(utf16.Encode([]rune(line[:area.EndColumn-1])))}
			}
			for _, d := range observed {
				if d.Surface != surface || d.File != s.File || d.Code != e.Code {
					continue
				}
				if d.Range.StartLine == area.StartLine && d.Range.StartColumn >= area.StartColumn && d.Range.StartColumn < area.EndColumn {
					r.Observed = append(r.Observed, d)
				}
			}
			switch e.Verdict {
			case "inconclusive":
				r.Inconclusive = 1
			case "valid":
				r.FP = len(r.Observed)
			default:
				matched := 0
				for _, d := range r.Observed {
					if d.Range == e.Range && d.Severity == e.Severity {
						matched++
					}
				}
				r.TP = min(matched, e.Count)
				r.FN = max(0, e.Count-matched)
				r.RangeOrMultiplicityMismatch = matched != e.Count || len(r.Observed) != e.Count
			}
			results = append(results, r)
		}
	}
	return results, nil
}

// Match the corpus contract's deterministic missing-end fallback. A point
// diagnostic is preserved as a point, never extended to the source token.
func cliSpan(line, column, endLine, endColumn int) span {
	if endLine == 0 {
		endLine = line
	}
	if endColumn == 0 && endLine == line {
		endColumn = column
	}
	return span{line, column, endLine, endColumn}
}
