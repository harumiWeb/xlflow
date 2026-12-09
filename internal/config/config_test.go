package config

import (
	"errors"
	"os"
	"path/filepath"
	"reflect"
	"strconv"
	"strings"
	"testing"

	staticrules "github.com/harumiWeb/xlflow/internal/staticanalysis/rules"
)

func TestConditionalConstantsLoadWriteAndValidation(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	path := filepath.Join(dir, FileName)
	cfg := Default()
	cfg.VBA.ConditionalConstants = map[string]string{
		"FeatureFlag": "False",
		"Win64":       "True",
	}
	if err := Write(path, cfg); err != nil {
		t.Fatalf("Write failed: %v", err)
	}
	body, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(string(body), `conditional_constants = { "FeatureFlag" = "False", "Win64" = "True" }`) {
		t.Fatalf("conditional constants were not written as an inline table:\n%s", body)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatalf("Load failed: %v", err)
	}
	if !reflect.DeepEqual(loaded.VBA.ConditionalConstants, cfg.VBA.ConditionalConstants) {
		t.Fatalf("conditional constants = %#v, want %#v", loaded.VBA.ConditionalConstants, cfg.VBA.ConditionalConstants)
	}

	invalid := []byte(`[vba]
conditional_constants = { FeatureFlag = "OtherFlag" }
`)
	if err := os.WriteFile(path, invalid, 0o644); err != nil {
		t.Fatal(err)
	}
	if _, err := Load(dir); err == nil || !strings.Contains(err.Error(), "vba.conditional_constants") {
		t.Fatalf("Load error = %v, want invalid conditional constant error", err)
	}
}

func TestConditionalConstantsRejectReservedNamesOnLoad(t *testing.T) {
	for _, name := range []string{"If", "aNd", "DEBUG"} {
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			body := []byte("[vba]\nconditional_constants = { " + name + " = \"True\" }\n")
			if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
				t.Fatal(err)
			}
			if _, err := Load(dir); err == nil || !strings.Contains(err.Error(), "invalid conditional constant name") {
				t.Fatalf("Load reserved name %q: %v", name, err)
			}
		})
	}
}

func TestConfigRuleAdaptersMatchRegistry(t *testing.T) {
	for _, rule := range staticrules.All() {
		switch rule.Family {
		case staticrules.FamilyLint:
			_, hasAdapter := lintRuleAdapters[rule.ID]
			if hasAdapter != rule.Configurable {
				t.Errorf("lint adapter for %s = %v, configurable = %v", rule.ID, hasAdapter, rule.Configurable)
			}
		case staticrules.FamilyAnalyze:
			_, hasAdapter := analyzeRuleAdapters[rule.ID]
			if hasAdapter != rule.Configurable {
				t.Errorf("analyze adapter for %s = %v, configurable = %v", rule.ID, hasAdapter, rule.Configurable)
			}
		}
	}
}

func TestConfigRuleDefaultsComeFromRegistry(t *testing.T) {
	cfg := Default()
	for _, rule := range configurableLintRules {
		if got := rule.Get(cfg.Lint); got != rule.Default {
			t.Errorf("lint default %s = %v, want %v", rule.ID, got, rule.Default)
		}
		metadata, _ := staticrules.Lookup(rule.ID)
		if rule.Default != metadata.DefaultEnabled || rule.Key != metadata.ConfigurationKey {
			t.Errorf("lint binding %s is inconsistent with registry", rule.ID)
		}
	}
	for _, rule := range configurableAnalyzeRules {
		if got := rule.Get(cfg.Analyze); got != rule.Default {
			t.Errorf("analyze default %s = %v, want %v", rule.ID, got, rule.Default)
		}
		metadata, _ := staticrules.Lookup(rule.ID)
		if rule.Default != metadata.DefaultEnabled || rule.Key != metadata.ConfigurationKey {
			t.Errorf("analyze binding %s is inconsistent with registry", rule.ID)
		}
	}
}

func TestMaintainabilityRuleConfiguration(t *testing.T) {
	cfg := Default()
	for id := 67; id <= 92; id++ {
		code := "VB" + strconv.Itoa(id)
		if id < 100 {
			code = "VB0" + strconv.Itoa(id)
		}
		rule, ok := lintRuleByID[code]
		if enabled := rule.Get(cfg.Lint); !ok || enabled {
			t.Fatalf("%s default = %v, known = %v; want disabled", code, enabled, ok)
		}
	}
	cfg.Lint.DetectOnLocalError = true
	dir := t.TempDir()
	if err := Write(filepath.Join(dir, FileName), cfg); err != nil {
		t.Fatal(err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	rule, ok := lintRuleByID["VB092"]
	if enabled := rule.Get(loaded.Lint); !ok || !enabled {
		t.Fatalf("VB092 round trip = %v, known = %v", enabled, ok)
	}
	cfg.Lint.DetectRedundantStepOne = true
	cfg.Lint.RequireExplicitStep = true
	if err := validate(cfg); err == nil {
		t.Fatal("opposing Step policies were accepted")
	}
}

func TestDefaultBuildExcludesAreScaffoldOnly(t *testing.T) {
	if got := Default().Build.Exclude; len(got) != 0 {
		t.Fatalf("config defaults must not impose scaffold build exclusions: %#v", got)
	}
}

func TestBlankPackCodePageDefaultsAndRoundTrip(t *testing.T) {
	cfg := Default()
	if cfg.Pack.Blank.CodePage != 1252 {
		t.Fatalf("blank defaults = %+v", cfg.Pack.Blank)
	}
	cfg.Pack.Blank.CodePage = 932
	dir := t.TempDir()
	path := filepath.Join(dir, FileName)
	if err := Write(path, cfg); err != nil {
		t.Fatal(err)
	}
	written, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if strings.Contains(string(written), "lcid") {
		t.Fatalf("generated config retained removed blank LCID:\n%s", written)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if loaded.Pack.Blank != cfg.Pack.Blank {
		t.Fatalf("blank config = %+v, want %+v", loaded.Pack.Blank, cfg.Pack.Blank)
	}
}

func TestUpdateBlankCodePagePreservesGeneratedGuidance(t *testing.T) {
	for _, newline := range []string{"\n", "\r\n"} {
		t.Run(strconv.Quote(newline), func(t *testing.T) {
			dir := t.TempDir()
			path := filepath.Join(dir, FileName)
			if err := Write(path, Default()); err != nil {
				t.Fatal(err)
			}
			body, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}
			original := "# user's project notes\n" + strings.Replace(strings.TrimRight(string(body), "\n")+"\n", "[pack.blank]\n", "[pack.blank]\n# keep this encoding note\n", 1)
			original = strings.ReplaceAll(original, "\n", newline)
			if err := os.WriteFile(path, []byte(original), 0o644); err != nil {
				t.Fatal(err)
			}
			for _, codePage := range []uint16{1252, 932, 1252} {
				if err := UpdateBlankCodePage(path, codePage); err != nil {
					t.Fatal(err)
				}
				updated, err := os.ReadFile(path)
				if err != nil {
					t.Fatal(err)
				}
				want := strings.Replace(original, "code_page = 1252", "code_page = "+strconv.Itoa(int(codePage)), 1)
				if string(updated) != want {
					t.Fatalf("code-page update changed other config text:\n%s", updated)
				}
				loaded, err := Load(dir)
				if err != nil {
					t.Fatal(err)
				}
				if loaded.Pack.Blank.CodePage != codePage {
					t.Fatalf("code page = %d, want %d", loaded.Pack.Blank.CodePage, codePage)
				}
			}
		})
	}
}

func TestPackUserFormTopologyDefaultsAndRoundTrip(t *testing.T) {
	cfg := Default()
	if cfg.Pack.UserFormTopology != "template" {
		t.Fatalf("pack userform topology default = %q, want template", cfg.Pack.UserFormTopology)
	}
	cfg.Pack.UserFormTopology = "source"
	dir := t.TempDir()
	if err := Write(filepath.Join(dir, FileName), cfg); err != nil {
		t.Fatal(err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if loaded.Pack.UserFormTopology != "source" {
		t.Fatalf("pack userform topology = %q, want source", loaded.Pack.UserFormTopology)
	}
}

func TestLoadRejectsInvalidPackUserFormTopology(t *testing.T) {
	for _, value := range []string{"invalid", ""} {
		t.Run(value, func(t *testing.T) {
			dir := t.TempDir()
			body := "[pack]\nuserform_topology = " + strconv.Quote(value) + "\n"
			if err := os.WriteFile(filepath.Join(dir, FileName), []byte(body), 0o644); err != nil {
				t.Fatal(err)
			}
			if _, err := Load(dir); err == nil || err.Error() != "pack.userform_topology must be one of template, source" {
				t.Fatalf("invalid topology error = %v", err)
			}
		})
	}
}

func TestLoadRejectsUnknownPackConfigurationKeys(t *testing.T) {
	tests := map[string]struct {
		body string
		want string
	}{
		"removed LCID":      {body: "[pack.blank]\ncode_page = 932\nlcid = 1041\n", want: "unknown pack configuration key: pack.blank.lcid"},
		"unknown blank key": {body: "[pack.blank]\nunknown = true\n", want: "unknown pack configuration key: pack.blank.unknown"},
		"unknown pack key":  {body: "[pack]\nunknown = true\n", want: "unknown pack configuration key: pack.unknown"},
	}
	for name, tt := range tests {
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			if err := os.WriteFile(filepath.Join(dir, FileName), []byte(tt.body), 0o644); err != nil {
				t.Fatal(err)
			}
			_, err := Load(dir)
			if err == nil || err.Error() != tt.want {
				t.Fatalf("unknown pack key error = %v", err)
			}
		})
	}
}

func TestDictionaryCollectionMisuseRulesDefaultEnabled(t *testing.T) {
	cfg := Default()
	for _, id := range []string{"VBA230", "VBA231", "VBA232", "VBA233", "VBA234", "VBA235"} {
		enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, id)
		if !ok || !enabled {
			t.Errorf("%s enabled = %v, known = %v; want enabled configurable rule", id, enabled, ok)
		}
	}
}

func TestErrorSuppressionPropagationDefaultsEnabled(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA237"); !ok || !enabled || !cfg.Analyze.DetectErrorSuppressionPropagation {
		t.Fatalf("VBA237 enabled = %v, known = %v, config = %v; want enabled configurable rule", enabled, ok, cfg.Analyze.DetectErrorSuppressionPropagation)
	}
}

func TestInvalidIsMissingUsageDefaultsOnAndDisabledRoundTrips(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA283"); !ok || !enabled || !cfg.Analyze.DetectInvalidIsMissingUsage {
		t.Fatalf("VBA283 enabled = %v, known = %v, config = %v; want known and enabled", enabled, ok, cfg.Analyze.DetectInvalidIsMissingUsage)
	}
	cfg.Analyze.DetectInvalidIsMissingUsage = false
	dir := t.TempDir()
	path := filepath.Join(dir, FileName)
	if err := Write(path, cfg); err != nil {
		t.Fatal(err)
	}
	text, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(string(text), `"VBA283"`) {
		t.Fatalf("generated config should disable VBA283 through disabled_rules:\n%s", text)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(loaded.Analyze, "VBA283"); !ok || enabled || loaded.Analyze.DetectInvalidIsMissingUsage {
		t.Fatalf("loaded VBA283 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, loaded.Analyze.DetectInvalidIsMissingUsage)
	}
}

func TestLoopInvariantExcelObjectResolutionDefaultsEnabled(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA238"); !ok || !enabled || !cfg.Analyze.DetectLoopInvariantExcelObjectResolution {
		t.Fatalf("VBA238 enabled = %v, known = %v, config = %v; want enabled configurable rule", enabled, ok, cfg.Analyze.DetectLoopInvariantExcelObjectResolution)
	}
}

func TestUnsafeSQLConstructionDefaultsEnabled(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA239"); !ok || !enabled || !cfg.Analyze.DetectUnsafeSQLConstruction {
		t.Fatalf("VBA239 enabled = %v, known = %v, config = %v; want enabled configurable rule", enabled, ok, cfg.Analyze.DetectUnsafeSQLConstruction)
	}
}

func TestHTTPAnalysisRulesDefaultEnabled(t *testing.T) {
	t.Parallel()
	cfg := Default()
	for _, tc := range []struct {
		id      string
		enabled bool
	}{
		{id: "VBA246", enabled: cfg.Analyze.DetectUnsafeHTTPConfiguration},
		{id: "VBA247", enabled: cfg.Analyze.DetectMissingHTTPTimeout},
	} {
		got, ok := AnalyzeRuleEnabled(cfg.Analyze, tc.id)
		if !ok || !got || !tc.enabled {
			t.Errorf("%s enabled = %v, known = %v, config = %v; want enabled configurable rule", tc.id, got, ok, tc.enabled)
		}
	}
}

func TestLoadSupportsHTTPRuleCompatibilityKeysAndDisabledRules(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_unsafe_http_configuration = false
detect_missing_http_timeout = true
disabled_rules = ["vba247"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Analyze.DetectUnsafeHTTPConfiguration || cfg.Analyze.DetectMissingHTTPTimeout {
		t.Fatalf("HTTP rule config = unsafe:%v timeout:%v, want both disabled", cfg.Analyze.DetectUnsafeHTTPConfiguration, cfg.Analyze.DetectMissingHTTPTimeout)
	}
	if got := strings.Join(cfg.Analyze.DisabledRules, ","); got != "VBA247" {
		t.Fatalf("disabled rules = %q, want VBA247", got)
	}
	for _, id := range []string{"VBA246", "VBA247"} {
		if !hasConfigWarning(cfg.Warnings, "deprecated_analyze_rule_config", id) {
			t.Errorf("missing deprecated compatibility-key warning for %s: %+v", id, cfg.Warnings)
		}
	}
	if !hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA247") {
		t.Fatalf("missing disabled_rules precedence warning for VBA247: %+v", cfg.Warnings)
	}
}

func TestLoadNormalizesDevelopmentHTTPOrigins(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
development_http_origins = ["http://EXAMPLE.test:80", "http://[2001:0DB8::1]:8080", "http://example.test"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	want := []string{"http://[2001:db8::1]:8080", "http://example.test"}
	if !reflect.DeepEqual(cfg.Analyze.DevelopmentHTTPOrigins, want) {
		t.Fatalf("development_http_origins = %#v, want %#v", cfg.Analyze.DevelopmentHTTPOrigins, want)
	}
}

func TestNormalizeDevelopmentHTTPOrigin(t *testing.T) {
	t.Parallel()
	for _, tc := range []struct {
		input string
		want  string
	}{
		{"http://LOCALHOST:80", "http://localhost"},
		{"http://LOCALHOST:080", "http://localhost"},
		{"HTTP://Dev.Example:8080", "http://dev.example:8080"},
		{"http://127.0.0.1", "http://127.0.0.1"},
		{"http://[::1]", "http://[::1]"},
		{"http://[2001:0DB8:0:0:0:0:0:1]:80", "http://[2001:db8::1]"},
	} {
		got, err := NormalizeDevelopmentHTTPOrigin(tc.input)
		if err != nil || got != tc.want {
			t.Errorf("NormalizeDevelopmentHTTPOrigin(%q) = %q, %v; want %q", tc.input, got, err, tc.want)
		}
	}
}

func TestLoadRejectsInvalidDevelopmentHTTPOrigins(t *testing.T) {
	t.Parallel()
	for _, origin := range []string{
		"", " https://dev.example", "https://dev.example", "http://user:secret@dev.example",
		"http://dev.example/", "http://dev.example/path", "http://dev.example?debug=1",
		"http://dev.example#fragment", "http://dev.example#", "http://*.example", "http://dev.example:0",
		"http://dev.example:65536", "http://",
	} {
		origin := origin
		t.Run(origin, func(t *testing.T) {
			dir := t.TempDir()
			body := []byte("[project]\nentry = \"Main.Run\"\n\n[excel]\npath = \"build/Book.xlsm\"\n\n[analyze]\ndevelopment_http_origins = [" + strconv.Quote(origin) + "]\n")
			if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
				t.Fatal(err)
			}
			if _, err := Load(dir); err == nil || !strings.Contains(err.Error(), "analyze.development_http_origins") {
				t.Fatalf("Load() error = %v, want development_http_origins validation error", err)
			}
		})
	}
}

func TestWriteRejectsInvalidDevelopmentHTTPOriginBeforeCreatingFile(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	path := filepath.Join(dir, FileName)
	cfg := Default()
	cfg.Analyze.DevelopmentHTTPOrigins = []string{"https://dev.example"}
	if err := Write(path, cfg); err == nil || !strings.Contains(err.Error(), "analyze.development_http_origins") {
		t.Fatalf("Write() error = %v, want development_http_origins validation error", err)
	}
	if _, err := os.Stat(path); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("invalid Write created %s: %v", path, err)
	}
}

func TestRedimPreserveLoopDefaultsEnabled(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA241"); !ok || !enabled || !cfg.Analyze.DetectRedimPreserveInLoops {
		t.Fatalf("VBA241 enabled = %v, known = %v, config = %v; want enabled configurable rule", enabled, ok, cfg.Analyze.DetectRedimPreserveInLoops)
	}
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_redim_preserve_in_loops = false
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(loaded.Analyze, "VBA241"); !ok || enabled || loaded.Analyze.DetectRedimPreserveInLoops {
		t.Fatalf("loaded VBA241 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, loaded.Analyze.DetectRedimPreserveInLoops)
	}
	if !hasConfigWarning(loaded.Warnings, "deprecated_analyze_rule_config", "VBA241") {
		t.Fatalf("expected legacy compatibility-key warning for VBA241: %+v", loaded.Warnings)
	}
}

func TestExpensiveFullRangeOperationsDefaultsDisabledAndIsConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA242"); !ok || enabled || cfg.Analyze.DetectExpensiveFullRangeOperations {
		t.Fatalf("VBA242 enabled = %v, known = %v, config = %v; want disabled configurable rule", enabled, ok, cfg.Analyze.DetectExpensiveFullRangeOperations)
	}

	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_expensive_full_range_operations = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(loaded.Analyze, "VBA242"); !ok || !enabled || !loaded.Analyze.DetectExpensiveFullRangeOperations {
		t.Fatalf("loaded VBA242 enabled = %v, known = %v, config = %v; want enabled", enabled, ok, loaded.Analyze.DetectExpensiveFullRangeOperations)
	}
	if !hasConfigWarning(loaded.Warnings, "deprecated_analyze_rule_config", "VBA242") {
		t.Fatalf("expected legacy compatibility-key warning for VBA242: %+v", loaded.Warnings)
	}
}

func TestExpensiveFullRangeOperationsDisabledRulesTakePrecedence(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_expensive_full_range_operations = true
disabled_rules = ["VBA242"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA242"); !ok || enabled || cfg.Analyze.DetectExpensiveFullRangeOperations {
		t.Fatalf("VBA242 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, cfg.Analyze.DetectExpensiveFullRangeOperations)
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA242") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA242") {
		t.Fatalf("expected disabled_rules precedence warnings for VBA242, got %+v", cfg.Warnings)
	}
}

func TestValue2PerformanceOpportunitiesDefaultsDisabledAndIsConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA243"); !ok || enabled || cfg.Analyze.DetectValue2PerformanceOpportunities {
		t.Fatalf("VBA243 enabled = %v, known = %v, config = %v; want disabled configurable rule", enabled, ok, cfg.Analyze.DetectValue2PerformanceOpportunities)
	}

	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_value2_performance_opportunities = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(loaded.Analyze, "VBA243"); !ok || !enabled || !loaded.Analyze.DetectValue2PerformanceOpportunities {
		t.Fatalf("loaded VBA243 enabled = %v, known = %v, config = %v; want enabled", enabled, ok, loaded.Analyze.DetectValue2PerformanceOpportunities)
	}
	if !hasConfigWarning(loaded.Warnings, "deprecated_analyze_rule_config", "VBA243") {
		t.Fatalf("expected legacy compatibility-key warning for VBA243: %+v", loaded.Warnings)
	}
}

func TestValue2PerformanceOpportunitiesDisabledRulesTakePrecedence(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_value2_performance_opportunities = true
disabled_rules = ["VBA243"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA243"); !ok || enabled || cfg.Analyze.DetectValue2PerformanceOpportunities {
		t.Fatalf("VBA243 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, cfg.Analyze.DetectValue2PerformanceOpportunities)
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA243") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA243") {
		t.Fatalf("expected disabled_rules precedence warnings for VBA243, got %+v", cfg.Warnings)
	}
}

func TestOpaqueBooleanArgumentsDefaultsDisabledAndIsConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA248"); !ok || enabled || cfg.Analyze.DetectOpaqueBooleanArguments {
		t.Fatalf("VBA248 enabled = %v, known = %v, config = %v; want disabled configurable rule", enabled, ok, cfg.Analyze.DetectOpaqueBooleanArguments)
	}

	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_opaque_boolean_arguments = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(loaded.Analyze, "VBA248"); !ok || !enabled || !loaded.Analyze.DetectOpaqueBooleanArguments {
		t.Fatalf("loaded VBA248 enabled = %v, known = %v, config = %v; want enabled", enabled, ok, loaded.Analyze.DetectOpaqueBooleanArguments)
	}
	if !hasConfigWarning(loaded.Warnings, "deprecated_analyze_rule_config", "VBA248") {
		t.Fatalf("expected legacy compatibility-key warning for VBA248: %+v", loaded.Warnings)
	}
}

func TestOpaqueBooleanArgumentsDisabledRulesTakePrecedence(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_opaque_boolean_arguments = true
disabled_rules = ["VBA248"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA248"); !ok || enabled || cfg.Analyze.DetectOpaqueBooleanArguments {
		t.Fatalf("VBA248 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, cfg.Analyze.DetectOpaqueBooleanArguments)
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA248") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA248") {
		t.Fatalf("expected disabled_rules precedence warnings for VBA248, got %+v", cfg.Warnings)
	}
}

func TestDeterministicRuntimeErrorsDefaultEnabledAndConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA249"); !ok || !enabled || !cfg.Analyze.DetectDeterministicRuntimeErrors {
		t.Fatalf("VBA249 enabled = %v, known = %v, config = %v; want enabled configurable rule", enabled, ok, cfg.Analyze.DetectDeterministicRuntimeErrors)
	}
	cfg.Analyze.DetectDeterministicRuntimeErrors = false
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA249"); !ok || enabled {
		t.Fatalf("disabled VBA249 enabled = %v, known = %v", enabled, ok)
	}
}

func TestDeterministicRuntimeErrorsDisabledRulesTakePrecedence(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_deterministic_runtime_errors = true
disabled_rules = ["VBA249"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA249"); !ok || enabled || cfg.Analyze.DetectDeterministicRuntimeErrors {
		t.Fatalf("VBA249 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, cfg.Analyze.DetectDeterministicRuntimeErrors)
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA249") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA249") {
		t.Fatalf("expected disabled_rules precedence warnings for VBA249, got %+v", cfg.Warnings)
	}
}

func TestUnsafeSelectOperationsDefaultEnabledAndConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA250"); !ok || !enabled || !cfg.Analyze.DetectUnsafeSelectOperations {
		t.Fatalf("VBA250 enabled = %v, known = %v, config = %v; want enabled configurable rule", enabled, ok, cfg.Analyze.DetectUnsafeSelectOperations)
	}
	cfg.Analyze.DetectUnsafeSelectOperations = false
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA250"); !ok || enabled {
		t.Fatalf("disabled VBA250 enabled = %v, known = %v", enabled, ok)
	}
}

func TestUnsafeSelectOperationsDisabledRulesTakePrecedence(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_unsafe_select_operations = true
disabled_rules = ["VBA250"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA250"); !ok || enabled || cfg.Analyze.DetectUnsafeSelectOperations {
		t.Fatalf("VBA250 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, cfg.Analyze.DetectUnsafeSelectOperations)
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA250") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA250") {
		t.Fatalf("expected disabled_rules precedence warnings for VBA250, got %+v", cfg.Warnings)
	}
}

func TestImplicitApproximateLookupsDefaultEnabledAndConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA251"); !ok || !enabled || !cfg.Analyze.DetectImplicitApproximateLookups {
		t.Fatalf("VBA251 enabled = %v, known = %v, config = %v; want enabled configurable rule", enabled, ok, cfg.Analyze.DetectImplicitApproximateLookups)
	}
	cfg.Analyze.DetectImplicitApproximateLookups = false
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA251"); !ok || enabled {
		t.Fatalf("disabled VBA251 enabled = %v, known = %v", enabled, ok)
	}
}

func TestImplicitApproximateLookupsDisabledRulesTakePrecedence(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_implicit_approximate_lookups = true
disabled_rules = ["VBA251"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA251"); !ok || enabled || cfg.Analyze.DetectImplicitApproximateLookups {
		t.Fatalf("VBA251 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, cfg.Analyze.DetectImplicitApproximateLookups)
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA251") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA251") {
		t.Fatalf("expected disabled_rules precedence warnings for VBA251, got %+v", cfg.Warnings)
	}
}

func TestUnavailableWorksheetFunctionMembersDefaultEnabledAndConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA252"); !ok || !enabled || !cfg.Analyze.DetectUnavailableWorksheetFunctionMembers {
		t.Fatalf("VBA252 enabled = %v, known = %v, config = %v; want enabled configurable rule", enabled, ok, cfg.Analyze.DetectUnavailableWorksheetFunctionMembers)
	}
	cfg.Analyze.DetectUnavailableWorksheetFunctionMembers = false
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA252"); !ok || enabled {
		t.Fatalf("disabled VBA252 enabled = %v, known = %v", enabled, ok)
	}
}

func TestUnavailableWorksheetFunctionMembersDisabledRulesTakePrecedence(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_unavailable_worksheet_function_members = true
disabled_rules = ["VBA252"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA252"); !ok || enabled || cfg.Analyze.DetectUnavailableWorksheetFunctionMembers {
		t.Fatalf("VBA252 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, cfg.Analyze.DetectUnavailableWorksheetFunctionMembers)
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA252") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA252") {
		t.Fatalf("expected disabled_rules precedence warnings for VBA252, got %+v", cfg.Warnings)
	}
}

func TestDefaultMemberRulesDefaultsAndConfig(t *testing.T) {
	t.Parallel()
	cfg := Default()
	tests := []struct {
		id           string
		name         string
		defaultValue bool
		get          func(AnalyzeConfig) bool
		set          func(*AnalyzeConfig, bool)
	}{
		{id: "VBA253", name: "implicit default-member access", defaultValue: false, get: func(c AnalyzeConfig) bool { return c.DetectImplicitDefaultMemberAccess }, set: func(c *AnalyzeConfig, v bool) { c.DetectImplicitDefaultMemberAccess = v }},
		{id: "VBA254", name: "unbound default-member access", defaultValue: false, get: func(c AnalyzeConfig) bool { return c.DetectUnboundDefaultMemberAccess }, set: func(c *AnalyzeConfig, v bool) { c.DetectUnboundDefaultMemberAccess = v }},
		{id: "VBA255", name: "bang notation", defaultValue: false, get: func(c AnalyzeConfig) bool { return c.DetectBangNotation }, set: func(c *AnalyzeConfig, v bool) { c.DetectBangNotation = v }},
	}
	for _, test := range tests {
		t.Run(test.id, func(t *testing.T) {
			if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, test.id); !ok || enabled != test.defaultValue || test.get(cfg.Analyze) != test.defaultValue {
				t.Fatalf("%s (%s) enabled = %v, known = %v, field = %v; want %v", test.id, test.name, enabled, ok, test.get(cfg.Analyze), test.defaultValue)
			}
			test.set(&cfg.Analyze, !test.defaultValue)
			if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, test.id); !ok || enabled != !test.defaultValue {
				t.Fatalf("%s after toggle enabled = %v, known = %v; want %v", test.id, enabled, ok, !test.defaultValue)
			}
		})
	}
}

func TestLoadDefaultMemberRuleConfiguration(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_implicit_default_member_access = true
detect_unbound_default_member_access = true
detect_bang_notation = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if !cfg.Analyze.DetectImplicitDefaultMemberAccess {
		t.Fatal("expected VBA253/detect_implicit_default_member_access to be enabled")
	}
	if !cfg.Analyze.DetectUnboundDefaultMemberAccess {
		t.Fatal("expected VBA254/detect_unbound_default_member_access to be enabled")
	}
	if !cfg.Analyze.DetectBangNotation {
		t.Fatal("expected VBA255/detect_bang_notation to be enabled")
	}
}

func TestDeadStoresOptInAndConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA256"); !ok || enabled || cfg.Analyze.DetectDeadStores {
		t.Fatalf("VBA256 enabled = %v, known = %v, config = %v; want disabled configurable rule", enabled, ok, cfg.Analyze.DetectDeadStores)
	}
	cfg.Analyze.DetectDeadStores = true
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA256"); !ok || !enabled {
		t.Fatalf("enabled VBA256 enabled = %v, known = %v", enabled, ok)
	}
}

func TestUnreachableSelectCaseOptInAndConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA259"); !ok || enabled || cfg.Analyze.DetectUnreachableSelectCase {
		t.Fatalf("VBA259 enabled = %v, known = %v, config = %v; want disabled configurable rule", enabled, ok, cfg.Analyze.DetectUnreachableSelectCase)
	}
	cfg.Analyze.DetectUnreachableSelectCase = true
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA259"); !ok || !enabled {
		t.Fatalf("enabled VBA259 enabled = %v, known = %v", enabled, ok)
	}
}

func TestProcedureCallCyclesDefaultEnabledAndConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA244"); !ok || !enabled || !cfg.Analyze.DetectProcedureCallCycles {
		t.Fatalf("VBA244 enabled = %v, known = %v, config = %v; want enabled configurable rule", enabled, ok, cfg.Analyze.DetectProcedureCallCycles)
	}
	cfg.Analyze.DetectProcedureCallCycles = false
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA244"); !ok || enabled {
		t.Fatalf("disabled VBA244 enabled = %v, known = %v", enabled, ok)
	}
}

func TestRiskyModuleStateDefaultsDisabledAndIsConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA240"); !ok || enabled || cfg.Analyze.DetectRiskyModuleState {
		t.Fatalf("VBA240 enabled = %v, known = %v, config = %v; want disabled configurable rule", enabled, ok, cfg.Analyze.DetectRiskyModuleState)
	}

	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_risky_module_state = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(loaded.Analyze, "VBA240"); !ok || !enabled || !loaded.Analyze.DetectRiskyModuleState {
		t.Fatalf("loaded VBA240 enabled = %v, known = %v, config = %v; want enabled", enabled, ok, loaded.Analyze.DetectRiskyModuleState)
	}
	if !hasConfigWarning(loaded.Warnings, "deprecated_analyze_rule_config", "VBA240") {
		t.Fatal("expected legacy compatibility-key warning for VBA240")
	}
}

func TestDiscardedReturnRulesDefaultDisabledAndAreConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA257"); !ok || enabled || cfg.Analyze.DetectDiscardedFunctionReturn {
		t.Fatalf("VBA257 enabled = %v, known = %v, config = %v; want disabled configurable rule", enabled, ok, cfg.Analyze.DetectDiscardedFunctionReturn)
	}
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA258"); !ok || enabled || cfg.Analyze.DetectFunctionReturnAlwaysDiscarded {
		t.Fatalf("VBA258 enabled = %v, known = %v, config = %v; want disabled configurable rule", enabled, ok, cfg.Analyze.DetectFunctionReturnAlwaysDiscarded)
	}

	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_discarded_function_return = true
detect_function_return_always_discarded = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(loaded.Analyze, "VBA257"); !ok || !enabled || !loaded.Analyze.DetectDiscardedFunctionReturn {
		t.Fatalf("loaded VBA257 enabled = %v, known = %v, config = %v; want enabled", enabled, ok, loaded.Analyze.DetectDiscardedFunctionReturn)
	}
	if enabled, ok := AnalyzeRuleEnabled(loaded.Analyze, "VBA258"); !ok || !enabled || !loaded.Analyze.DetectFunctionReturnAlwaysDiscarded {
		t.Fatalf("loaded VBA258 enabled = %v, known = %v, config = %v; want enabled", enabled, ok, loaded.Analyze.DetectFunctionReturnAlwaysDiscarded)
	}
}

func TestExcelSemanticInspectionRulesDefaultDisabledAndAreConfigurable(t *testing.T) {
	t.Parallel()
	cfg := Default()
	tests := []struct {
		id     string
		enable func(*AnalyzeConfig)
	}{
		{id: "VBA260", enable: func(config *AnalyzeConfig) { config.DetectWorksheetStringAccess = true }},
		{id: "VBA261", enable: func(config *AnalyzeConfig) { config.DetectApplicationWorksheetFunction = true }},
		{id: "VBA262", enable: func(config *AnalyzeConfig) { config.DetectHostBracketExpressions = true }},
	}
	for _, test := range tests {
		if enabled, known := AnalyzeRuleEnabled(cfg.Analyze, test.id); !known || enabled {
			t.Errorf("%s enabled = %v, known = %v; want disabled configurable rule", test.id, enabled, known)
		}
		test.enable(&cfg.Analyze)
		if enabled, known := AnalyzeRuleEnabled(cfg.Analyze, test.id); !known || !enabled {
			t.Errorf("%s enabled = %v, known = %v; want enabled after opt-in", test.id, enabled, known)
		}
	}
}

func TestLoadUnsafeSQLConstructionCompatibilityKeyAndDisabledRule(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_unsafe_sql_construction = true
disabled_rules = ["VBA239"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, "VBA239"); !ok || enabled || cfg.Analyze.DetectUnsafeSQLConstruction {
		t.Fatalf("VBA239 enabled = %v, known = %v, config = %v; want disabled", enabled, ok, cfg.Analyze.DetectUnsafeSQLConstruction)
	}
	if !hasConfigWarning(cfg.Warnings, "deprecated_analyze_rule_config", "VBA239") {
		t.Fatalf("missing compatibility-key deprecation warning for VBA239: %+v", cfg.Warnings)
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA239") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA239") {
		t.Fatalf("expected disabled_rules precedence warnings for VBA239, got %+v", cfg.Warnings)
	}
}

func TestLoadDictionaryCollectionMisuseCompatibilityKeysAndDisabledRules(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_dictionary_compare_mode_order = false
detect_dictionary_loop_materialization = false
detect_dictionary_key_normalization = false
detect_late_bound_dictionary_constants = false
detect_collection_iteration_mutation = false
detect_collection_index_origin = true
disabled_rules = ["VBA235"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	for _, id := range []string{"VBA230", "VBA231", "VBA232", "VBA233", "VBA234", "VBA235"} {
		if enabled, ok := AnalyzeRuleEnabled(cfg.Analyze, id); !ok || enabled {
			t.Errorf("%s enabled = %v, known = %v; want disabled", id, enabled, ok)
		}
		if !hasConfigWarning(cfg.Warnings, "deprecated_analyze_rule_config", id) {
			t.Errorf("missing compatibility-key deprecation warning for %s: %+v", id, cfg.Warnings)
		}
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA235") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA235") {
		t.Fatalf("expected disabled_rules precedence warnings for VBA235, got %+v", cfg.Warnings)
	}
}

func TestLoadDefaultsAndConfiguredValues(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
name = "sales"
entry = "Main.Run"

[excel]
path = "build/Sales.xlsm"

[build]
exclude = ["src/modules/Tests/**"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Project.Name != "sales" || cfg.Project.Entry != "Main.Run" {
		t.Fatalf("project config = %+v", cfg.Project)
	}
	if cfg.Src.Modules != "src/modules" {
		t.Fatalf("default modules dir = %q", cfg.Src.Modules)
	}
	if !cfg.VBA.Folders || cfg.VBA.FolderAnnotation != "update" || !cfg.VBA.DefaultComponentFolders {
		t.Fatalf("unexpected vba defaults: %+v", cfg.VBA)
	}
	if cfg.VBA.LineNumbers.Enabled {
		t.Fatal("vba.line_numbers.enabled must default to false")
	}
	if cfg.UserForm.CodeSource != "sidecar" {
		t.Fatalf("unexpected userform defaults: %+v", cfg.UserForm)
	}
	if got, want := cfg.Build.Exclude, []string{"src/modules/Tests/**"}; !reflect.DeepEqual(got, want) {
		t.Fatalf("build.exclude = %#v, want %#v", got, want)
	}
	if cfg.Backup.Retention.Enabled ||
		cfg.Backup.Retention.MaxCount != 20 ||
		cfg.Backup.Retention.MaxAgeDays != 30 ||
		cfg.Backup.Retention.MinKeep != 5 ||
		cfg.Backup.Retention.MaxTotalSizeMB != 2048 {
		t.Fatalf("unexpected backup retention defaults: %+v", cfg.Backup.Retention)
	}
	if !cfg.Fmt.OperatorSpacing {
		t.Fatalf("expected fmt.operator_spacing default to be enabled")
	}
	if !cfg.Fmt.DeclarationSpacing {
		t.Fatalf("expected fmt.declaration_spacing default to be enabled")
	}
	if !cfg.Fmt.KeywordCasing {
		t.Fatalf("expected fmt.keyword_casing default to be enabled")
	}
	if !cfg.Fmt.BuiltinCasing {
		t.Fatalf("expected fmt.builtin_casing default to be enabled")
	}
	if !cfg.Lint.RequireOptionExplicit {
		t.Fatalf("lint defaults were not applied")
	}
	if cfg.Excel.Bridge != "auto" {
		t.Fatalf("unexpected excel bridge default: %q", cfg.Excel.Bridge)
	}
	if !cfg.Lint.ForbidInteractiveInput {
		t.Fatalf("interactive input lint default was not applied")
	}
	if !cfg.Lint.DetectMultipleDeclaratorClarity ||
		!cfg.Lint.DetectUnusedLocalVariables ||
		!cfg.Lint.DetectConfusingCallSyntax || !cfg.Lint.DetectForEachControlType ||
		!cfg.Lint.DetectDangerousResume {
		t.Fatalf("expected high-signal AST lint defaults to be enabled: %+v", cfg.Lint)
	}
	if cfg.Lint.DetectScopeShadowing ||
		cfg.Lint.DetectUnusedPrivateProcedures ||
		cfg.Lint.DetectNestedWithAmbiguity {
		t.Fatalf("expected false-positive-prone AST lint defaults to be opt-in: %+v", cfg.Lint)
	}
	if cfg.Lint.ProcedureNameConstant.Enabled || cfg.Lint.ProcedureNameConstant.ConstantName != "" {
		t.Fatalf("procedure-name constant lint rule must default to disabled: %+v", cfg.Lint.ProcedureNameConstant)
	}
	if !cfg.Analyze.DetectRangeFindNothingCheck || !cfg.Analyze.DetectObjectUseBeforeSet ||
		!cfg.Analyze.DetectApplicationStateRestore || !cfg.Analyze.DetectErrorHandlerFallthrough ||
		!cfg.Analyze.ForbidUnqualifiedExcelObjects || !cfg.Analyze.DetectRedimPreserveDimension ||
		!cfg.Analyze.DetectObjectArrayComparison || !cfg.Analyze.DetectExcelObjectMemberMismatch ||
		!cfg.Analyze.DetectNonShortCircuitObjectGuard || !cfg.Analyze.DetectPublicAPITypeSafety || !cfg.Analyze.DetectUntrustedDataFlow || !cfg.Analyze.DetectUnsafeCommandConstruction || !cfg.Analyze.DetectExcelCellAccessInLoops || !cfg.Analyze.DetectLoopInvariantExcelObjectResolution || !cfg.Analyze.DetectRangeValueArrayShape {
		t.Fatalf("expected high-signal analyze defaults to be enabled: %+v", cfg.Analyze)
	}
	if cfg.Analyze.DetectDictionaryCollectionGuard ||
		cfg.Analyze.DetectFunctionReturnPath || cfg.Analyze.DetectDictionaryIterationValueUsage {
		t.Fatalf("expected remaining false-positive-prone analyze defaults to be opt-in: %+v", cfg.Analyze)
	}
}

func TestMetricsConfigDefaultsAreDisabled(t *testing.T) {
	cfg := Default()
	if len(cfg.Metrics.Exclude) != 0 {
		t.Fatalf("metrics.exclude default = %#v, want empty", cfg.Metrics.Exclude)
	}
	thresholds := cfg.Metrics.Thresholds
	for name, value := range map[string]int{
		"cyclomatic_complexity": thresholds.CyclomaticComplexity,
		"max_nesting_depth":     thresholds.MaxNestingDepth,
		"statement_count":       thresholds.StatementCount,
		"source_line_count":     thresholds.SourceLineCount,
		"branch_count":          thresholds.BranchCount,
		"loop_count":            thresholds.LoopCount,
		"goto_count":            thresholds.GoToCount,
		"exit_point_count":      thresholds.ExitPointCount,
		"parameter_count":       thresholds.ParameterCount,
		"byref_parameter_count": thresholds.ByRefParameterCount,
		"local_variable_count":  thresholds.LocalVariableCount,
		"call_fan_out":          thresholds.CallFanOut,
	} {
		if value != 0 {
			t.Errorf("metrics.thresholds.%s default = %d, want 0 (disabled)", name, value)
		}
	}
	if got := cfg.Metrics.Hotspots; got != (HotspotsConfig{}) {
		t.Fatalf("metrics.hotspots default = %+v, want zero values", got)
	}
}

func TestLoadMetricsHotspotsConfigAndValidation(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[metrics.hotspots]
procedure_top_n = 5
module_top_n = 3
procedure_score_threshold = 80.5
module_score_threshold = 60
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	want := HotspotsConfig{ProcedureTopN: 5, ModuleTopN: 3, ProcedureScoreThreshold: 80.5, ModuleScoreThreshold: 60}
	if cfg.Metrics.Hotspots != want {
		t.Fatalf("metrics.hotspots = %+v, want %+v", cfg.Metrics.Hotspots, want)
	}

	for _, tt := range []struct {
		name, key, value, want string
	}{
		{"negative procedure top n", "procedure_top_n", "-1", "procedure_top_n must be zero or greater"},
		{"negative module top n", "module_top_n", "-1", "module_top_n must be zero or greater"},
		{"score above 100", "procedure_score_threshold", "101", "procedure_score_threshold must be zero or between 1 and 100"},
		{"score fractional", "module_score_threshold", "0.5", "module_score_threshold must be zero or between 1 and 100"},
	} {
		t.Run(tt.name, func(t *testing.T) {
			d := t.TempDir()
			b := []byte("[project]\nentry = \"Main.Run\"\n\n[excel]\npath = \"build/Book.xlsm\"\n\n[metrics.hotspots]\n" + tt.key + " = " + tt.value + "\n")
			if err := os.WriteFile(filepath.Join(d, FileName), b, 0o644); err != nil {
				t.Fatal(err)
			}
			_, err := Load(d)
			if err == nil || !strings.Contains(err.Error(), tt.want) {
				t.Fatalf("Load error = %v, want substring %q", err, tt.want)
			}
		})
	}
}

func TestLoadMetricsConfigNormalizesExcludeAndParsesThresholds(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[metrics]
exclude = ["src\\modules\\Tests\\**", "src/forms/code/*.bas", "src/modules/Tests/**"]

[metrics.thresholds]
cyclomatic_complexity = 10
max_nesting_depth = 4
statement_count = 25
source_line_count = 40
branch_count = 8
loop_count = 3
goto_count = 2
exit_point_count = 5
parameter_count = 6
byref_parameter_count = 2
local_variable_count = 12
call_fan_out = 9
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if got, want := cfg.Metrics.Exclude, []string{"src/forms/code/*.bas", "src/modules/Tests/**"}; !reflect.DeepEqual(got, want) {
		t.Fatalf("metrics.exclude = %#v, want %#v", got, want)
	}
	got := cfg.Metrics.Thresholds
	want := Thresholds{
		CyclomaticComplexity: 10,
		MaxNestingDepth:      4,
		StatementCount:       25,
		SourceLineCount:      40,
		BranchCount:          8,
		LoopCount:            3,
		GoToCount:            2,
		ExitPointCount:       5,
		ParameterCount:       6,
		ByRefParameterCount:  2,
		LocalVariableCount:   12,
		CallFanOut:           9,
	}
	if got != want {
		t.Fatalf("metrics.thresholds = %+v, want %+v", got, want)
	}
}

func TestLoadMetricsConfigRejectsInvalidExcludePatterns(t *testing.T) {
	tests := []struct {
		name    string
		pattern string
		want    string
	}{
		{name: "empty", pattern: `"   "`, want: "empty pattern"},
		{name: "parent", pattern: `"../outside/**"`, want: "project-root-relative"},
		{name: "absolute", pattern: `"C:\\repo\\src\\**"`, want: "project-root-relative"},
		{name: "invalid glob", pattern: `"src/["`, want: "invalid metrics exclusion pattern"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			dir := t.TempDir()
			body := []byte("[project]\nentry = \"Main.Run\"\n\n[excel]\npath = \"build/Book.xlsm\"\n\n[metrics]\nexclude = [" + tt.pattern + "]\n")
			if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
				t.Fatal(err)
			}
			_, err := Load(dir)
			if err == nil || !strings.Contains(err.Error(), tt.want) {
				t.Fatalf("Load error = %v, want substring %q", err, tt.want)
			}
		})
	}
}

func TestLoadMetricsConfigRejectsNegativeThresholds(t *testing.T) {
	keys := []string{
		"cyclomatic_complexity", "max_nesting_depth", "statement_count", "source_line_count",
		"branch_count", "loop_count", "goto_count", "exit_point_count", "parameter_count",
		"byref_parameter_count", "local_variable_count", "call_fan_out",
	}
	for _, key := range keys {
		t.Run(key, func(t *testing.T) {
			dir := t.TempDir()
			body := []byte("[project]\nentry = \"Main.Run\"\n\n[excel]\npath = \"build/Book.xlsm\"\n\n[metrics.thresholds]\n" + key + " = -1\n")
			if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
				t.Fatal(err)
			}
			_, err := Load(dir)
			if err == nil || !strings.Contains(err.Error(), "must be zero or greater") {
				t.Fatalf("Load error = %v, want non-negative threshold validation", err)
			}
		})
	}
}

func TestWriteRoundTripsMetricsConfig(t *testing.T) {
	dir := t.TempDir()
	cfg := Default()
	cfg.Metrics.Exclude = []string{"src\\z\\**", "src/a/**", "src\\z\\**"}
	cfg.Metrics.Thresholds = Thresholds{
		CyclomaticComplexity: 10,
		MaxNestingDepth:      4,
		StatementCount:       25,
		SourceLineCount:      40,
		BranchCount:          8,
		LoopCount:            3,
		GoToCount:            2,
		ExitPointCount:       5,
		ParameterCount:       6,
		ByRefParameterCount:  2,
		LocalVariableCount:   12,
		CallFanOut:           9,
	}
	cfg.Metrics.Hotspots = HotspotsConfig{ProcedureTopN: 5, ModuleTopN: 3, ProcedureScoreThreshold: 80.5, ModuleScoreThreshold: 60}
	path := filepath.Join(dir, FileName)
	if err := Write(path, cfg); err != nil {
		t.Fatal(err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if got, want := loaded.Metrics.Exclude, []string{"src/a/**", "src/z/**"}; !reflect.DeepEqual(got, want) {
		t.Fatalf("round-trip metrics.exclude = %#v, want %#v", got, want)
	}
	if loaded.Metrics.Thresholds != cfg.Metrics.Thresholds {
		t.Fatalf("round-trip metrics.thresholds = %+v, want %+v", loaded.Metrics.Thresholds, cfg.Metrics.Thresholds)
	}
	if loaded.Metrics.Hotspots != cfg.Metrics.Hotspots {
		t.Fatalf("round-trip metrics.hotspots = %+v, want %+v", loaded.Metrics.Hotspots, cfg.Metrics.Hotspots)
	}
	body, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	text := string(body)
	for _, want := range []string{
		"[metrics]", "exclude = [\"src/a/**\", \"src/z/**\"]", "[metrics.thresholds]",
		"cyclomatic_complexity = 10", "byref_parameter_count = 2", "call_fan_out = 9",
		"[metrics.hotspots]", "procedure_top_n = 5", "module_score_threshold = 60",
	} {
		if !strings.Contains(text, want) {
			t.Fatalf("generated config missing %q:\n%s", want, text)
		}
	}
}

func TestMetricsExcludeDoesNotNormalizeBuildExclude(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[build]
exclude = ["src\\modules\\Tests\\**"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if got, want := cfg.Build.Exclude, []string{`src\modules\Tests\**`}; !reflect.DeepEqual(got, want) {
		t.Fatalf("build.exclude = %#v, want raw build-only value %#v", got, want)
	}
}

func TestLoadParsesVBALineNumbers(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[vba.line_numbers]
enabled = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if !cfg.VBA.LineNumbers.Enabled {
		t.Fatal("vba.line_numbers.enabled was not loaded")
	}
}

func TestLoadParsesBackupRetention(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[backup.retention]
enabled = true
max_count = 10
max_age_days = 7
min_keep = 3
max_total_size_mb = 512
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	want := BackupRetentionConfig{Enabled: true, MaxCount: 10, MaxAgeDays: 7, MinKeep: 3, MaxTotalSizeMB: 512}
	if cfg.Backup.Retention != want {
		t.Fatalf("backup.retention = %+v, want %+v", cfg.Backup.Retention, want)
	}
}

func TestLoadBackupRetentionOmittedFieldsKeepDefaultsAndLimitsCanBeDisabled(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[backup.retention]
enabled = true
max_count = 0
max_age_days = 0
max_total_size_mb = 0
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if !cfg.Backup.Retention.Enabled ||
		cfg.Backup.Retention.MaxCount != 0 ||
		cfg.Backup.Retention.MaxAgeDays != 0 ||
		cfg.Backup.Retention.MinKeep != 5 ||
		cfg.Backup.Retention.MaxTotalSizeMB != 0 {
		t.Fatalf("backup.retention = %+v", cfg.Backup.Retention)
	}
}

func TestLoadRejectsInvalidBackupRetention(t *testing.T) {
	tests := []struct {
		name string
		body string
		want string
	}{
		{"negative max_count", "max_count = -1", "backup.retention.max_count"},
		{"negative max_age_days", "max_age_days = -1", "backup.retention.max_age_days"},
		{"negative min_keep", "min_keep = -1", "backup.retention.min_keep"},
		{"negative max_total_size_mb", "max_total_size_mb = -1", "backup.retention.max_total_size_mb"},
		{"min_keep exceeds max_count", "max_count = 2\nmin_keep = 3", "backup.retention.min_keep"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			dir := t.TempDir()
			body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[backup.retention]
` + tt.body + "\n")
			if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
				t.Fatal(err)
			}
			_, err := Load(dir)
			if err == nil || !strings.Contains(err.Error(), tt.want) {
				t.Fatalf("Load error = %v, want key %q", err, tt.want)
			}
		})
	}
}

func TestLoadSupportsDisablingFmtOperatorSpacing(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[fmt]
operator_spacing = false
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Fmt.OperatorSpacing {
		t.Fatal("expected fmt.operator_spacing=false to be honored")
	}
}

func TestLoadSupportsDisablingFmtDeclarationSpacing(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[fmt]
declaration_spacing = false
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Fmt.DeclarationSpacing {
		t.Fatal("expected fmt.declaration_spacing=false to be honored")
	}
	if !cfg.Fmt.OperatorSpacing {
		t.Fatal("expected omitted fmt.operator_spacing to remain enabled")
	}
}

func TestLoadSupportsDisablingFmtCasing(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[fmt]
keyword_casing = false
builtin_casing = false
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Fmt.KeywordCasing {
		t.Fatal("expected fmt.keyword_casing=false to be honored")
	}
	if cfg.Fmt.BuiltinCasing {
		t.Fatal("expected fmt.builtin_casing=false to be honored")
	}
	if !cfg.Fmt.OperatorSpacing || !cfg.Fmt.DeclarationSpacing {
		t.Fatal("expected omitted fmt spacing settings to remain enabled")
	}
}

func TestLoadAllowsDisablingInteractiveInputLint(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[lint]
forbid_interactive_input = false

[analyze]
detect_byref_argument_mismatch = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Lint.ForbidInteractiveInput {
		t.Fatal("expected forbid_interactive_input=false to be honored")
	}
	if !cfg.Analyze.DetectByRefArgumentMismatch {
		t.Fatal("expected analyze override to be honored")
	}
	if !cfg.Lint.RequireOptionExplicit {
		t.Fatal("expected other lint defaults to remain enabled")
	}
}

func TestLoadRejectsConflictingByRefStyleRules(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_implicit_byref_parameters = true
detect_redundant_byref_modifiers = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := Load(dir)
	if err == nil || !strings.Contains(err.Error(), "cannot both be enabled") {
		t.Fatalf("Load error = %v, want conflicting ByRef style rule error", err)
	}
}

func TestLoadSupportsDisabledLintRules(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[lint]
disabled_rules = ["VB002", "vb006", "VB002"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Lint.ForbidSelect {
		t.Fatal("expected VB002/forbid_select to be disabled")
	}
	if cfg.Lint.ForbidPublicModuleFields {
		t.Fatal("expected VB006/forbid_public_module_fields to be disabled")
	}
	if !cfg.Lint.ForbidActivate {
		t.Fatal("expected unrelated lint rule to remain enabled")
	}
	if got := strings.Join(cfg.Lint.DisabledRules, ","); got != "VB002,VB006" {
		t.Fatalf("disabled rules = %q, want VB002,VB006", got)
	}
}

func TestLoadSupportsDisabledAnalyzeRules(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
disabled_rules = ["VBA201", "vba205", "VBA206", "VBA212", "VBA213", "VBA214", "VBA215", "VBA216", "vba217", "VBA218", "VBA219", "VBA220", "VBA221", "VBA222", "VBA223", "vba224", "VBA225", "VBA226", "VBA227", "VBA238", "VBA201"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Analyze.DetectRangeFindNothingCheck {
		t.Fatal("expected VBA201/detect_range_find_nothing_check to be disabled")
	}
	if cfg.Analyze.ForbidUnqualifiedExcelObjects {
		t.Fatal("expected VBA205/forbid_unqualified_excel_objects to be disabled")
	}
	if cfg.Analyze.DetectByRefArgumentMismatch {
		t.Fatal("expected VBA206/detect_byref_argument_mismatch to be disabled")
	}
	if cfg.Analyze.DetectNonShortCircuitObjectGuard {
		t.Fatal("expected VBA212/detect_non_short_circuit_object_guard to be disabled")
	}
	if cfg.Analyze.DetectDictionaryIterationValueUsage {
		t.Fatal("expected VBA213/detect_dictionary_iteration_value_usage to be disabled")
	}
	if cfg.Analyze.DetectLeakedOnErrorResumeNextScopes {
		t.Fatal("expected VBA214/detect_leaked_on_error_resume_next_scopes to be disabled")
	}
	if cfg.Analyze.DetectStatefulExcelCallArguments {
		t.Fatal("expected VBA215/detect_stateful_excel_call_arguments to be disabled")
	}
	if cfg.Analyze.DetectWorksheetRootMismatch {
		t.Fatal("expected VBA216/detect_worksheet_root_mismatch to be disabled")
	}
	if cfg.Analyze.DetectUnstableLastRowPatterns {
		t.Fatal("expected VBA217/detect_unstable_last_row_patterns to be disabled")
	}
	if cfg.Analyze.DetectExcelAPIFailureContracts {
		t.Fatal("expected VBA218/detect_excel_api_failure_contracts to be disabled")
	}
	if cfg.Analyze.DetectResourceLeaks {
		t.Fatal("expected VBA219/detect_resource_leaks to be disabled")
	}
	if cfg.Analyze.DetectEventHandlerReentry {
		t.Fatal("expected VBA220/detect_event_handler_reentry to be disabled")
	}
	if cfg.Analyze.DetectApplicationStateCallEffects {
		t.Fatal("expected VBA221/detect_application_state_call_effects to be disabled")
	}
	if cfg.Analyze.DetectPublicAPITypeSafety {
		t.Fatal("expected VBA222/detect_public_api_type_safety to be disabled")
	}
	if cfg.Analyze.DetectHardcodedSecrets {
		t.Fatal("expected VBA223/detect_hardcoded_secrets to be disabled")
	}
	if cfg.Analyze.DetectUntrustedDataFlow {
		t.Fatal("expected VBA224/detect_untrusted_data_flow to be disabled")
	}
	if cfg.Analyze.DetectExcelCellAccessInLoops {
		t.Fatal("expected VBA225/detect_excel_cell_access_in_loops to be disabled")
	}
	if cfg.Analyze.DetectRangeValueArrayShape {
		t.Fatal("expected VBA226/detect_range_value_array_shape to be disabled")
	}
	if cfg.Analyze.DetectArrayLifecycleSafety {
		t.Fatal("expected VBA227/detect_array_lifecycle_safety to be disabled")
	}
	if cfg.Analyze.DetectLoopInvariantExcelObjectResolution {
		t.Fatal("expected VBA238/detect_loop_invariant_excel_object_resolution to be disabled")
	}
	if !cfg.Analyze.DetectObjectUseBeforeSet {
		t.Fatal("expected unrelated analyze rule to remain enabled")
	}
	if got := strings.Join(cfg.Analyze.DisabledRules, ","); got != "VBA201,VBA205,VBA206,VBA212,VBA213,VBA214,VBA215,VBA216,VBA217,VBA218,VBA219,VBA220,VBA221,VBA222,VBA223,VBA224,VBA225,VBA226,VBA227,VBA238" {
		t.Fatalf("disabled analyze rules = %q, want VBA201,VBA205,VBA206,VBA212,VBA213,VBA214,VBA215,VBA216,VBA217,VBA218,VBA219,VBA220,VBA221,VBA222,VBA223,VBA224,VBA225,VBA226,VBA227,VBA238", got)
	}
}

func TestLoadEnablesDictionaryIterationValueUsageLegacyOptIn(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_dictionary_iteration_value_usage = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if !cfg.Analyze.DetectDictionaryIterationValueUsage {
		t.Fatal("expected VBA213 legacy opt-in to be honored")
	}
	if !hasConfigWarningMessage(cfg.Warnings, "deprecated_analyze_rule_config", "VBA213", "compatibility opt-in") {
		t.Fatalf("expected VBA213 opt-in deprecation warning, got %+v", cfg.Warnings)
	}
}

func TestLoadDictionaryIterationValueUsageDisabledRulesTakePrecedence(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_dictionary_iteration_value_usage = true
disabled_rules = ["VBA213"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Analyze.DetectDictionaryIterationValueUsage {
		t.Fatal("disabled_rules must take precedence over the VBA213 legacy opt-in")
	}
	if !hasConfigWarning(cfg.Warnings, "deprecated_analyze_rule_config", "VBA213") ||
		!hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA213") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA213") {
		t.Fatalf("expected VBA213 deprecation and conflict warnings, got %+v", cfg.Warnings)
	}
}

func TestLoadRejectsUnknownDisabledLintRule(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[lint]
disabled_rules = ["VB999"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := Load(dir)
	if err == nil || !strings.Contains(err.Error(), "unknown lint rule ID in [lint].disabled_rules: VB999") {
		t.Fatalf("expected unknown lint rule error, got %v", err)
	}
}

func TestLoadRejectsUnknownDisabledAnalyzeRule(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
disabled_rules = ["VBA999"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := Load(dir)
	if err == nil || !strings.Contains(err.Error(), "unknown analyze rule ID in [analyze].disabled_rules: VBA999") {
		t.Fatalf("expected unknown analyze rule error, got %v", err)
	}
}

func TestLoadRejectsNonConfigurableDisabledLintRule(t *testing.T) {
	for _, ruleID := range []string{"VB013", "VB015", "VB028", "VB029", "VB030", "VB031", "VB032", "VB033", "VB043"} {
		t.Run(ruleID, func(t *testing.T) {
			dir := t.TempDir()
			body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[lint]
disabled_rules = ["` + ruleID + `"]
`)
			if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
				t.Fatal(err)
			}
			_, err := Load(dir)
			want := "lint rule ID is not configurable in [lint].disabled_rules: " + ruleID
			if err == nil || !strings.Contains(err.Error(), want) {
				t.Fatalf("expected non-configurable lint rule error %q, got %v", want, err)
			}
		})
	}
}

func TestLoadProcedureNameConstantConfig(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[lint]
disabled_rules = ["VB044"]

[lint.procedure_name_constant]
enabled = true
constant_name = " procedure_name "
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Lint.ProcedureNameConstant.Enabled || cfg.Lint.ProcedureNameConstant.ConstantName != "procedure_name" {
		t.Fatalf("disabled_rules should override the enabled procedure-name constant rule: %+v", cfg.Lint.ProcedureNameConstant)
	}
	if !hasConfigWarning(cfg.Warnings, "conflicting_lint_rule_config", "VB044") || !hasConfigWarning(cfg.Warnings, "disabled_rules_precedence", "VB044") {
		t.Fatalf("expected VB044 conflict warnings, got %+v", cfg.Warnings)
	}
}

func TestLoadRejectsInvalidProcedureNameConstantConfig(t *testing.T) {
	for name, constantName := range map[string]string{
		"missing":            "",
		"invalid_character":  "PROCEDURE NAME",
		"leading_underscore": "_PROCEDURE_NAME",
		"combining_mark":     "PROCEDURE\u0301_NAME",
		"too_long":           strings.Repeat("A", 256),
	} {
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			body := []byte(`[project]
entry = "Main.Run"

[lint.procedure_name_constant]
enabled = true
constant_name = "` + constantName + `"
`)
			if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
				t.Fatal(err)
			}
			if _, err := Load(dir); err == nil || !strings.Contains(err.Error(), "lint.procedure_name_constant.constant_name") {
				t.Fatalf("expected constant-name validation error, got %v", err)
			}
		})
	}
}

func TestValidVBAIdentifier(t *testing.T) {
	for name, valid := range map[string]bool{
		"PROCEDURE_NAME":         true,
		"手続き名":                   true,
		strings.Repeat("A", 255): true,
		"_PROCEDURE_NAME":        false,
		"PROCEDURE\u0301_NAME":   false,
		strings.Repeat("A", 256): false,
	} {
		if got := validVBAIdentifier(name); got != valid {
			t.Errorf("validVBAIdentifier(%q) = %t, want %t", name, got, valid)
		}
	}
}

func TestLoadRejectsNonConfigurableDisabledAnalyzeRule(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
disabled_rules = ["VBA104"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := Load(dir)
	if err == nil || !strings.Contains(err.Error(), "analyze rule ID is not configurable in [analyze].disabled_rules: VBA104") {
		t.Fatalf("expected non-configurable analyze rule error, got %v", err)
	}
}

func TestLoadWarnsForLegacyLintRuleConfig(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[lint]
forbid_select = false
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Lint.ForbidSelect {
		t.Fatal("expected legacy forbid_select=false to be honored")
	}
	if !hasConfigWarning(cfg.Warnings, "deprecated_lint_rule_config", "VB002") {
		t.Fatalf("expected deprecated config warning, got %+v", cfg.Warnings)
	}
	if !hasConfigWarningMessage(cfg.Warnings, "deprecated_lint_rule_config", "VB002", `Use [lint].disabled_rules = ["VB002"] instead`) {
		t.Fatalf("expected false legacy lint warning to suggest disabled_rules, got %+v", cfg.Warnings)
	}
}

func TestLoadWarnsForLegacyAnalyzeRuleConfig(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_byref_argument_mismatch = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if !cfg.Analyze.DetectByRefArgumentMismatch {
		t.Fatal("expected legacy detect_byref_argument_mismatch=true to be honored")
	}
	if !hasConfigWarning(cfg.Warnings, "deprecated_analyze_rule_config", "VBA206") {
		t.Fatalf("expected deprecated analyze config warning, got %+v", cfg.Warnings)
	}
	if !hasConfigWarningMessage(cfg.Warnings, "deprecated_analyze_rule_config", "VBA206", "redundant because VBA206 is enabled by default") {
		t.Fatalf("expected redundant default-enabled analyze warning, got %+v", cfg.Warnings)
	}
	if hasConfigWarningMessage(cfg.Warnings, "deprecated_analyze_rule_config", "VBA206", "compatibility opt-in") {
		t.Fatalf("default-enabled rule must not be described as an opt-in, got %+v", cfg.Warnings)
	}
}

func TestLoadWarnsForLegacyResourceLeakConfig(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_resource_leaks = false
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Analyze.DetectResourceLeaks {
		t.Fatal("expected legacy detect_resource_leaks=false to be honored")
	}
	if !hasConfigWarningMessage(cfg.Warnings, "deprecated_analyze_rule_config", "VBA219", `Use [analyze].disabled_rules = ["VBA219"] instead`) {
		t.Fatalf("expected VBA219 deprecation warning, got %+v", cfg.Warnings)
	}
}

func TestLoadWarnsForRedundantLegacyTrueRuleConfig(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[lint]
forbid_select = true
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if !cfg.Lint.ForbidSelect {
		t.Fatal("expected legacy forbid_select=true to keep rule enabled")
	}
	if !hasConfigWarningMessage(cfg.Warnings, "deprecated_lint_rule_config", "VB002", "Remove [lint].forbid_select") {
		t.Fatalf("expected true default-on lint warning to suggest removal, got %+v", cfg.Warnings)
	}
	if hasConfigWarningMessage(cfg.Warnings, "deprecated_lint_rule_config", "VB002", "disabled_rules") {
		t.Fatalf("true default-on lint warning must not suggest disabled_rules, got %+v", cfg.Warnings)
	}
}

func TestLoadDisabledRulesTakePrecedenceOverLegacyLintRuleConfig(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[lint]
forbid_public_module_fields = true
disabled_rules = ["VB006"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Lint.ForbidPublicModuleFields {
		t.Fatal("expected disabled_rules to take precedence over legacy true")
	}
	if !hasConfigWarning(cfg.Warnings, "deprecated_lint_rule_config", "VB006") ||
		!hasConfigWarning(cfg.Warnings, "conflicting_lint_rule_config", "VB006") ||
		!hasConfigWarning(cfg.Warnings, "disabled_rules_precedence", "VB006") {
		t.Fatalf("expected deprecation and conflict warnings, got %+v", cfg.Warnings)
	}
}

func TestLoadAnalyzeDisabledRulesTakePrecedenceOverLegacyRuleConfig(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
forbid_unqualified_excel_objects = true
disabled_rules = ["VBA205"]
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Analyze.ForbidUnqualifiedExcelObjects {
		t.Fatal("expected analyze disabled_rules to take precedence over legacy true")
	}
	if !hasConfigWarning(cfg.Warnings, "deprecated_analyze_rule_config", "VBA205") ||
		!hasConfigWarning(cfg.Warnings, "conflicting_analyze_rule_config", "VBA205") ||
		!hasConfigWarning(cfg.Warnings, "analyze_disabled_rules_precedence", "VBA205") {
		t.Fatalf("expected analyze deprecation and conflict warnings, got %+v", cfg.Warnings)
	}
}

func TestLoadSupportsWorksheetRootRuleLegacyConfig(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[analyze]
detect_worksheet_root_mismatch = false
detect_unstable_last_row_patterns = false
detect_excel_api_failure_contracts = false
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Analyze.DetectWorksheetRootMismatch || cfg.Analyze.DetectUnstableLastRowPatterns || cfg.Analyze.DetectExcelAPIFailureContracts {
		t.Fatalf("legacy analyze settings were not applied: %+v", cfg.Analyze)
	}
	for _, id := range []string{"VBA216", "VBA217", "VBA218"} {
		if !hasConfigWarning(cfg.Warnings, "deprecated_analyze_rule_config", id) {
			t.Fatalf("expected %s legacy-config warning, got %+v", id, cfg.Warnings)
		}
	}
}

func TestLoadMissingConfig(t *testing.T) {
	_, err := Load(t.TempDir())
	if err == nil {
		t.Fatal("expected missing config error")
	}
	if !errors.Is(err, ErrConfigNotFound) {
		t.Fatalf("expected ErrConfigNotFound, got %v", err)
	}
}

func TestLoadRejectsInvalidFolderAnnotation(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[vba]
folder_annotation = "broken"
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := Load(dir)
	if err == nil {
		t.Fatal("expected invalid folder annotation error")
	}
}

func TestLoadRejectsInvalidUserFormCodeSource(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"

[userform]
code_source = "broken"
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := Load(dir)
	if err == nil {
		t.Fatal("expected invalid userform code source error")
	}
}

func TestLoadRejectsInvalidExcelBridge(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"
bridge = "broken"
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := Load(dir)
	if err == nil {
		t.Fatal("expected invalid excel bridge error")
	}
}

func TestLoadNormalizesExcelBridgeValue(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"
bridge = " DotNet "
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	cfg, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if cfg.Excel.Bridge != "dotnet" {
		t.Fatalf("excel.bridge = %q, want dotnet", cfg.Excel.Bridge)
	}
}

func TestLoadRejectsRemovedPowerShellExcelBridge(t *testing.T) {
	dir := t.TempDir()
	body := []byte(`[project]
entry = "Main.Run"

[excel]
path = "build/Book.xlsm"
bridge = " PowerShell "
`)
	if err := os.WriteFile(filepath.Join(dir, FileName), body, 0o644); err != nil {
		t.Fatal(err)
	}
	_, err := Load(dir)
	if !errors.Is(err, ErrInvalidExcelBridge) {
		t.Fatalf("Load error = %v, want %v", err, ErrInvalidExcelBridge)
	}
}

func TestWriteProducesReadableConfig(t *testing.T) {
	dir := t.TempDir()
	cfg := Default()
	cfg.Project.Name = "write-test"
	cfg.Excel.Bridge = "dotnet"
	cfg.UserForm.CodeSource = "frm"
	cfg.Build.Exclude = []string{"src/modules/Tests/**", "src/modules/Xlflow/XlflowAssert.bas"}
	cfg.Lint.ForbidInteractiveInput = false
	cfg.Analyze.ForbidUnqualifiedExcelObjects = false
	cfg.Analyze.DetectDictionaryIterationValueUsage = true
	cfg.Analyze.DetectLeakedOnErrorResumeNextScopes = false
	cfg.Analyze.DetectStatefulExcelCallArguments = false
	cfg.Analyze.DetectExcelAPIFailureContracts = false
	cfg.Analyze.DetectLoopInvariantExcelObjectResolution = false
	cfg.Analyze.DetectValue2PerformanceOpportunities = true
	cfg.Analyze.DevelopmentHTTPOrigins = []string{"http://DEV.example:80", "http://[::1]:8080"}

	p := filepath.Join(dir, FileName)
	if err := Write(p, cfg); err != nil {
		t.Fatalf("Write failed: %v", err)
	}
	body, err := os.ReadFile(p)
	if err != nil {
		t.Fatal(err)
	}
	text := string(body)
	if !strings.Contains(text, "disabled_rules = [") || !strings.Contains(text, `"VB007"`) {
		t.Fatalf("expected generated config to disable VB007 by ID:\n%s", text)
	}
	if !strings.Contains(text, `"VBA205"`) {
		t.Fatalf("expected generated config to disable VBA205 by ID:\n%s", text)
	}
	if !strings.Contains(text, `"VBA214"`) {
		t.Fatalf("expected generated config to disable VBA214 by ID:\n%s", text)
	}
	if !strings.Contains(text, `"VBA215"`) {
		t.Fatalf("expected generated config to disable VBA215 by ID:\n%s", text)
	}
	if !strings.Contains(text, `"VBA218"`) {
		t.Fatalf("expected generated config to disable VBA218 by ID:\n%s", text)
	}
	if !strings.Contains(text, `"VBA238"`) {
		t.Fatalf("expected generated config to disable VBA238 by ID:\n%s", text)
	}
	if strings.Contains(text, "forbid_interactive_input = false") || strings.Contains(text, "require_option_explicit = true") {
		t.Fatalf("generated config should prefer disabled_rules over legacy lint booleans:\n%s", text)
	}
	if strings.Contains(text, "forbid_unqualified_excel_objects = false") || strings.Contains(text, "detect_range_find_nothing_check = true") {
		t.Fatalf("generated config should prefer disabled_rules over legacy analyze booleans:\n%s", text)
	}
	if !strings.Contains(text, "detect_dictionary_iteration_value_usage = true") {
		t.Fatalf("generated config should include the enabled VBA213 opt-in:\n%s", text)
	}
	if !strings.Contains(text, "detect_value2_performance_opportunities = true") {
		t.Fatalf("generated config should include the enabled VBA243 opt-in:\n%s", text)
	}
	if !strings.Contains(text, `development_http_origins = ["http://[::1]:8080", "http://dev.example"]`) {
		t.Fatalf("generated config should include normalized development HTTP origins:\n%s", text)
	}
	if !strings.Contains(text, "[fmt]") ||
		!strings.Contains(text, "operator_spacing = true") ||
		!strings.Contains(text, "declaration_spacing = true") ||
		!strings.Contains(text, "keyword_casing = true") ||
		!strings.Contains(text, "builtin_casing = true") {
		t.Fatalf("generated config should include fmt spacing settings:\n%s", text)
	}
	for _, want := range []string{
		"# Release build source filtering. This affects `build` only; `push` and `pack`",
		"[build]",
		"  \"src/modules/Tests/**\",",
		"  \"src/modules/Xlflow/XlflowAssert.bas\",",
	} {
		if !strings.Contains(text, want) {
			t.Fatalf("generated config missing %q:\n%s", want, text)
		}
	}
	for _, want := range []string{
		"# [backup.retention]",
		"# enabled = false",
		"# max_count = 20",
		"# min_keep = 5",
	} {
		if !strings.Contains(text, want) {
			t.Fatalf("generated config missing %q:\n%s", want, text)
		}
	}
	for _, want := range []string{
		"# [vba.line_numbers]",
		"# enabled = true",
	} {
		if !strings.Contains(text, want) {
			t.Fatalf("generated config missing %q:\n%s", want, text)
		}
	}
	for _, want := range []string{
		"# VB020 unused-local-variable warnings are enabled by default.",
		"# Add \"VB020\" to disabled_rules if a project intentionally keeps scratch locals.",
		"# detect_unused_private_procedures = true # VB021",
		"# [lint.procedure_name_constant]",
		"# constant_name = \"PROCEDURE_NAME\"",
	} {
		if !strings.Contains(text, want) {
			t.Fatalf("generated config missing %q:\n%s", want, text)
		}
	}
	for _, want := range []string{
		"# Optional dataflow-sensitive analyzer rules are disabled by default.",
		"# Uncomment the following setting to check Function and Property Get return paths.",
		"# detect_function_return_path = true # VBA210",
	} {
		if !strings.Contains(text, want) {
			t.Fatalf("generated config missing %q:\n%s", want, text)
		}
	}

	loaded, err := Load(dir)
	if err != nil {
		t.Fatalf("Load failed after Write: %v", err)
	}
	if loaded.Project.Name != "write-test" {
		t.Fatalf("name mismatch: got %q, want write-test", loaded.Project.Name)
	}
	if loaded.UserForm.CodeSource != "frm" {
		t.Fatalf("userform.code_source mismatch: got %q, want frm", loaded.UserForm.CodeSource)
	}
	if !reflect.DeepEqual(loaded.Build.Exclude, cfg.Build.Exclude) {
		t.Fatalf("build.exclude mismatch: got %#v, want %#v", loaded.Build.Exclude, cfg.Build.Exclude)
	}
	if loaded.Excel.Bridge != "dotnet" {
		t.Fatalf("excel.bridge mismatch: got %q, want dotnet", loaded.Excel.Bridge)
	}
	if !loaded.Fmt.OperatorSpacing {
		t.Fatal("expected fmt.operator_spacing=true after Write/Load")
	}
	if !loaded.Fmt.DeclarationSpacing {
		t.Fatal("expected fmt.declaration_spacing=true after Write/Load")
	}
	if !loaded.Fmt.KeywordCasing {
		t.Fatal("expected fmt.keyword_casing=true after Write/Load")
	}
	if !loaded.Fmt.BuiltinCasing {
		t.Fatal("expected fmt.builtin_casing=true after Write/Load")
	}
	if loaded.Lint.ForbidInteractiveInput {
		t.Fatal("expected forbid_interactive_input=false")
	}
	if !loaded.Lint.RequireOptionExplicit {
		t.Fatal("expected require_option_explicit=true")
	}
	if !loaded.Analyze.DetectRangeFindNothingCheck {
		t.Fatal("expected analyze defaults to be written and loaded")
	}
	if !loaded.Analyze.DetectNonShortCircuitObjectGuard {
		t.Fatal("expected detect_non_short_circuit_object_guard=true after Write/Load")
	}
	if want := []string{"http://[::1]:8080", "http://dev.example"}; !reflect.DeepEqual(loaded.Analyze.DevelopmentHTTPOrigins, want) {
		t.Fatalf("development_http_origins = %#v, want %#v", loaded.Analyze.DevelopmentHTTPOrigins, want)
	}
	if loaded.Analyze.ForbidUnqualifiedExcelObjects {
		t.Fatal("expected forbid_unqualified_excel_objects=false")
	}
	if !loaded.Analyze.DetectDictionaryIterationValueUsage {
		t.Fatal("expected detect_dictionary_iteration_value_usage=true after Write/Load")
	}
	if loaded.Analyze.DetectLeakedOnErrorResumeNextScopes {
		t.Fatal("expected detect_leaked_on_error_resume_next_scopes=false after Write/Load")
	}
	if loaded.Analyze.DetectStatefulExcelCallArguments {
		t.Fatal("expected detect_stateful_excel_call_arguments=false after Write/Load")
	}
	if loaded.Analyze.DetectExcelAPIFailureContracts {
		t.Fatal("expected detect_excel_api_failure_contracts=false after Write/Load")
	}
	if loaded.Analyze.DetectLoopInvariantExcelObjectResolution {
		t.Fatal("expected detect_loop_invariant_excel_object_resolution=false after Write/Load")
	}
}

func TestWriteOmitsVBA210HintWhenEnabled(t *testing.T) {
	dir := t.TempDir()
	cfg := Default()
	cfg.Analyze.DetectFunctionReturnPath = true

	path := filepath.Join(dir, FileName)
	if err := Write(path, cfg); err != nil {
		t.Fatalf("Write failed: %v", err)
	}
	body, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	text := string(body)
	if strings.Contains(text, "\n# detect_function_return_path = true") ||
		!strings.Contains(text, "\ndetect_function_return_path = true") {
		t.Fatalf("generated config should preserve enabled VBA210:\n%s", text)
	}
	if strings.Contains(text, "Uncomment the following setting to check Function and Property Get return paths.") {
		t.Fatalf("generated config should omit the inactive VBA210 hint when enabled:\n%s", text)
	}
}

func TestWriteProcedureNameConstantConfig(t *testing.T) {
	dir := t.TempDir()
	cfg := Default()
	cfg.Lint.ProcedureNameConstant = ProcedureNameConstantConfig{Enabled: true, ConstantName: "PROCEDURE_NAME"}
	p := filepath.Join(dir, FileName)
	if err := Write(p, cfg); err != nil {
		t.Fatal(err)
	}
	body, err := os.ReadFile(p)
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(string(body), "[lint.procedure_name_constant]\nenabled = true\nconstant_name = \"PROCEDURE_NAME\"") {
		t.Fatalf("generated config missing enabled procedure-name constant rule:\n%s", body)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatal(err)
	}
	if !loaded.Lint.ProcedureNameConstant.Enabled || loaded.Lint.ProcedureNameConstant.ConstantName != "PROCEDURE_NAME" {
		t.Fatalf("procedure-name constant config did not round-trip: %+v", loaded.Lint.ProcedureNameConstant)
	}
}

func TestWriteOmitsOptionalLintHintsForEnabledOptIns(t *testing.T) {
	dir := t.TempDir()
	cfg := Default()
	cfg.Lint.DetectUnusedPrivateProcedures = true

	p := filepath.Join(dir, FileName)
	if err := Write(p, cfg); err != nil {
		t.Fatalf("Write failed: %v", err)
	}
	body, err := os.ReadFile(p)
	if err != nil {
		t.Fatal(err)
	}
	text := string(body)
	if strings.Contains(text, "# detect_unused_private_procedures = true # VB021") {
		t.Fatalf("generated config should not include opt-in hint for enabled VB021:\n%s", text)
	}
	if !strings.Contains(text, "detect_unused_private_procedures = true") {
		t.Fatalf("generated config should include enabled VB021 setting:\n%s", text)
	}
}

func TestWriteListsEveryOptInRuleHint(t *testing.T) {
	dir := t.TempDir()
	cfg := Default()

	p := filepath.Join(dir, FileName)
	if err := Write(p, cfg); err != nil {
		t.Fatalf("Write failed: %v", err)
	}
	body, err := os.ReadFile(p)
	if err != nil {
		t.Fatal(err)
	}
	text := string(body)
	for _, rule := range configurableLintRules {
		if rule.ID == "VB044" {
			// VB044 is enabled via [lint.procedure_name_constant], not a boolean key.
			continue
		}
		hint := "# " + rule.Key + " = true # " + rule.ID
		if rule.Default {
			if strings.Contains(text, hint) {
				t.Fatalf("generated config should not list default-on lint rule %s as an opt-in hint:\n%s", rule.ID, text)
			}
			continue
		}
		if !strings.Contains(text, hint) {
			t.Fatalf("generated config missing opt-in lint hint %q:\n%s", hint, text)
		}
	}
	for _, rule := range configurableAnalyzeRules {
		hint := "# " + rule.Key + " = true # " + rule.ID
		if rule.Default {
			if strings.Contains(text, hint) {
				t.Fatalf("generated config should not list default-on analyze rule %s as an opt-in hint:\n%s", rule.ID, text)
			}
			continue
		}
		if !strings.Contains(text, hint) {
			t.Fatalf("generated config missing opt-in analyze hint %q:\n%s", hint, text)
		}
	}
	if !strings.Contains(text, "express opposite policies for For Step clauses") {
		t.Fatalf("generated config missing VB084/VB085 conflict note:\n%s", text)
	}
	if !strings.Contains(text, "express opposite ByRef style") {
		t.Fatalf("generated config missing VBA273/VBA277 conflict note:\n%s", text)
	}
}
func TestConfigUpdatesPreserveConditionalConstants(t *testing.T) {
	t.Parallel()
	dir := t.TempDir()
	path := filepath.Join(dir, FileName)
	body := []byte(`[vba]
conditional_constants = { "FeatureFlag" = "False", "Win64" = "True" }

[userform]
code_source = "frm"
`)
	if err := os.WriteFile(path, body, 0o644); err != nil {
		t.Fatal(err)
	}
	if err := UpdateUserFormCodeSource(path, "sidecar"); err != nil {
		t.Fatalf("UpdateUserFormCodeSource failed: %v", err)
	}
	if err := UpdateBlankCodePage(path, 1252); err != nil {
		t.Fatalf("UpdateBlankCodePage failed: %v", err)
	}
	loaded, err := Load(dir)
	if err != nil {
		t.Fatalf("Load after updates failed: %v", err)
	}
	want := map[string]string{"FeatureFlag": "False", "Win64": "True"}
	if !reflect.DeepEqual(loaded.VBA.ConditionalConstants, want) {
		t.Fatalf("conditional constants after updates = %#v, want %#v", loaded.VBA.ConditionalConstants, want)
	}
}

func TestUpdateUserFormCodeSourcePreservesUnrelatedConfig(t *testing.T) {
	dir := t.TempDir()
	path := filepath.Join(dir, FileName)
	body := "# top\r\n[project]\r\nname = \"demo\"\r\n\r\n[userform]\r\n# keep\r\ncode_source = \"frm\"\r\n\r\n[excel]\r\npath = \"build/Book.xlsm\"\r\n"
	if err := os.WriteFile(path, []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := UpdateUserFormCodeSource(path, "sidecar"); err != nil {
		t.Fatal(err)
	}
	got, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	text := string(got)
	if !strings.Contains(text, "# top\r\n[project]") || !strings.Contains(text, "# keep\r\ncode_source = \"sidecar\"") || !strings.Contains(text, "\r\n[excel]\r\n") {
		t.Fatalf("updated config did not preserve unrelated text/newlines:\n%s", text)
	}
	if strings.Contains(text, "code_source = \"frm\"") {
		t.Fatalf("old code_source remained:\n%s", text)
	}
}

func TestUpdateUserFormCodeSourceAddsMissingSection(t *testing.T) {
	dir := t.TempDir()
	path := filepath.Join(dir, FileName)
	if err := os.WriteFile(path, []byte("[project]\nname = \"demo\"\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := UpdateUserFormCodeSource(path, "sidecar"); err != nil {
		t.Fatal(err)
	}
	got, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	text := string(got)
	if !strings.Contains(text, "\n[userform]\ncode_source = \"sidecar\"\n") {
		t.Fatalf("missing inserted userform section:\n%s", text)
	}
}

func TestUpdateUserFormCodeSourceHandlesTableCommentsAndQuotedKeys(t *testing.T) {
	dir := t.TempDir()
	path := filepath.Join(dir, FileName)
	body := "[project]\nname = \"demo\"\n\n[userform] # settings\n\"code_source\" = \"frm\"\n"
	if err := os.WriteFile(path, []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	if err := UpdateUserFormCodeSource(path, "sidecar"); err != nil {
		t.Fatal(err)
	}
	got, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	text := string(got)
	if strings.Count(text, "[userform]") != 1 {
		t.Fatalf("expected one userform table, got:\n%s", text)
	}
	if !strings.Contains(text, "[userform] # settings\ncode_source = \"sidecar\"") {
		t.Fatalf("expected quoted key to be replaced in existing table:\n%s", text)
	}
}

func TestLoadMetricsConfigRejectsUnknownKeys(t *testing.T) {
	dir := t.TempDir()
	body := "[project]\nentry = \"Main.Run\"\n\n[metrics.thresholds]\nunknown_metric = 3\n"
	if err := os.WriteFile(filepath.Join(dir, FileName), []byte(body), 0o644); err != nil {
		t.Fatal(err)
	}
	if _, err := Load(dir); err == nil || !strings.Contains(err.Error(), "unknown metrics configuration key") {
		t.Fatalf("unknown metrics key error = %v", err)
	}
}

func hasConfigWarning(warnings []map[string]any, code string, rule string) bool {
	for _, warning := range warnings {
		if warning["code"] == code && warning["rule"] == rule {
			return true
		}
	}
	return false
}

func hasConfigWarningMessage(warnings []map[string]any, code string, rule string, text string) bool {
	for _, warning := range warnings {
		if warning["code"] != code || warning["rule"] != rule {
			continue
		}
		message, _ := warning["message"].(string)
		if strings.Contains(message, text) {
			return true
		}
	}
	return false
}
