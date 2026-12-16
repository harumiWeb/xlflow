package cicontract

import (
	"fmt"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"gopkg.in/yaml.v3"
)

type step struct {
	Name string            `yaml:"name"`
	Run  string            `yaml:"run"`
	Uses string            `yaml:"uses"`
	With map[string]string `yaml:"with"`
}

type job struct {
	Name        string            `yaml:"name"`
	If          string            `yaml:"if"`
	Needs       yaml.Node         `yaml:"needs"`
	RunsOn      string            `yaml:"runs-on"`
	Permissions map[string]string `yaml:"permissions"`
	Steps       []step            `yaml:"steps"`
	Strategy    struct {
		FailFast bool `yaml:"fail-fast"`
		Matrix   struct {
			Include []struct {
				Runner string `yaml:"runner"`
				Arch   string `yaml:"arch"`
			} `yaml:"include"`
		} `yaml:"matrix"`
	} `yaml:"strategy"`
}

func (j job) needs() []string {
	if j.Needs.Kind == yaml.ScalarNode {
		return []string{j.Needs.Value}
	}
	var values []string
	for _, value := range j.Needs.Content {
		values = append(values, value.Value)
	}
	return values
}

func (j job) commands() string {
	var commands []string
	for _, s := range j.Steps {
		commands = append(commands, s.Run, s.With["args"])
	}
	return strings.Join(commands, "\n")
}

type workflow struct {
	On          map[string]yaml.Node `yaml:"on"`
	Jobs        map[string]job       `yaml:"jobs"`
	Permissions map[string]string    `yaml:"permissions"`
}

func readWorkflow(t *testing.T, name string) workflow {
	t.Helper()
	data, err := os.ReadFile(filepath.Join("..", "..", ".github", "workflows", name+".yml"))
	if err != nil {
		t.Fatal(err)
	}
	var w workflow
	if err := yaml.Unmarshal(data, &w); err != nil {
		t.Fatal(err)
	}
	return w
}

func releaseContract(w workflow) error {
	if !reflect.DeepEqual(w.Jobs["acceptance"].needs(), []string{"build-windows", "build-linux", "build-darwin"}) ||
		w.Jobs["acceptance"].If != "always()" {
		return fmt.Errorf("all-platform acceptance must always evaluate")
	}
	if !reflect.DeepEqual(w.Jobs["publish"].needs(), []string{"acceptance"}) || w.Jobs["publish"].If != "" {
		return fmt.Errorf("publication must depend on successful acceptance")
	}
	if !reflect.DeepEqual(w.Jobs["publish-windows-packages"].needs(), []string{"publish"}) {
		return fmt.Errorf("package publication must wait for accepted release")
	}
	for name, j := range w.Jobs {
		commands := j.commands()
		if name != "publish" && strings.Contains(commands, "gh release ") {
			return fmt.Errorf("release write before acceptance: %s", name)
		}
		if name == "publish" && (strings.Contains(commands, "go build") || strings.Contains(commands, "goreleaser") || strings.Contains(commands, "build-darwin.sh")) {
			return fmt.Errorf("publication must not rebuild accepted bytes")
		}
	}
	for _, name := range []string{"build-windows", "build-linux"} {
		if !strings.Contains(w.Jobs[name].commands(), "--skip=publish") {
			return fmt.Errorf("%s can publish during build", name)
		}
	}
	if !strings.Contains(w.Jobs["acceptance"].commands(), "check-gate.py build-windows build-linux build-darwin") ||
		!strings.Contains(w.Jobs["acceptance"].commands(), "darwin-evidence.py verify") ||
		!strings.Contains(w.Jobs["publish"].commands(), "darwin-evidence.py verify") {
		return fmt.Errorf("required result/provenance verification missing")
	}
	if !strings.Contains(w.Jobs["build-darwin"].commands(), "darwin-evidence.py test") {
		return fmt.Errorf("native suite missing")
	}
	if w.Jobs["build-darwin"].Strategy.FailFast {
		return fmt.Errorf("preserve other architecture evidence")
	}
	targets := map[string]string{"arm64": "macos-15", "x86_64": "macos-15-intel"}
	for _, target := range w.Jobs["build-darwin"].Strategy.Matrix.Include {
		if targets[target.Arch] != target.Runner {
			return fmt.Errorf("release native architecture/runner mismatch")
		}
		delete(targets, target.Arch)
	}
	if len(targets) != 0 {
		return fmt.Errorf("release native architecture missing")
	}
	return nil
}

func TestReleasePublicationContract(t *testing.T) {
	w := readWorkflow(t, "release")
	if err := releaseContract(w); err != nil {
		t.Fatal(err)
	}
	for name, mutate := range map[string]func(*workflow){
		"early publish": func(w *workflow) {
			j := w.Jobs["publish"]
			j.Needs = w.Jobs["publish-windows-packages"].Needs
			w.Jobs["publish"] = j
		},
		"skip gate": func(w *workflow) { j := w.Jobs["acceptance"]; j.If = "success()"; w.Jobs["acceptance"] = j },
		"partial platforms": func(w *workflow) {
			j := w.Jobs["acceptance"]
			j.Needs.Content = j.Needs.Content[:2]
			w.Jobs["acceptance"] = j
		},
		"rebuild": func(w *workflow) {
			j := w.Jobs["publish"]
			j.Steps = append(j.Steps, step{Run: "go build ./cmd/xlflow"})
			w.Jobs["publish"] = j
		},
		"early asset upload": func(w *workflow) {
			j := w.Jobs["build-windows"]
			j.Steps = append(j.Steps, step{Run: "gh release upload tag candidate"})
			w.Jobs["build-windows"] = j
		},
		"one architecture": func(w *workflow) {
			j := w.Jobs["build-darwin"]
			j.Strategy.Matrix.Include = j.Strategy.Matrix.Include[:1]
			w.Jobs["build-darwin"] = j
		},
	} {
		t.Run(name, func(t *testing.T) {
			changed := readWorkflow(t, "release")
			mutate(&changed)
			if releaseContract(changed) == nil {
				t.Fatal("unsafe release DAG accepted")
			}
		})
	}
}

func TestV040RecoveryOnlyPublishesAfterValidationAndPreservesDownstreamGates(t *testing.T) {
	w := readWorkflow(t, "recover-v040-publication")
	if len(w.On) != 1 {
		t.Fatal("recovery must only run explicitly")
	}
	if _, ok := w.On["workflow_dispatch"]; !ok {
		t.Fatal("manual recovery event missing")
	}
	for name, want := range map[string]string{"publish": "validate", "homebrew": "publish", "windows-packages": "publish"} {
		if !reflect.DeepEqual(w.Jobs[name].needs(), []string{want}) {
			t.Fatalf("unsafe recovery dependency: %s", name)
		}
	}
	for _, j := range w.Jobs {
		commands := j.commands()
		for _, forbidden := range []string{"go build", "goreleaser", "build-darwin.sh", "--clobber", "gh release delete", "git push"} {
			if strings.Contains(commands, forbidden) {
				t.Fatalf("recovery must not rebuild or replace: %s", forbidden)
			}
		}
	}
	attestations := 0
	for _, s := range w.Jobs["publish"].Steps {
		if strings.HasPrefix(s.Uses, "actions/attest@") {
			attestations++
			if !reflect.DeepEqual(s.With, map[string]string{"subject-checksums": "candidates/recovery-subjects.txt"}) {
				t.Fatal("recovery must use generated standard provenance for one complete origin-bound subject set")
			}
		}
	}
	if attestations != 1 {
		t.Fatal("all CORE subjects and origin record must share one atomic provenance statement")
	}
}

func recoveryDraftReadPermissions(w workflow) error {
	readOnly := map[string]string{"contents": "read", "actions": "read"}
	if !reflect.DeepEqual(w.Permissions, readOnly) {
		return fmt.Errorf("recovery defaults must remain read-only")
	}
	// Draft releases require push access even for GET. Scope that token grant
	// to the inspector job and retain actions:read for the sealed input.
	if !reflect.DeepEqual(w.Jobs["validate"].Permissions, map[string]string{"contents": "write", "actions": "read"}) {
		return fmt.Errorf("draft inspector needs job-scoped contents:write and actions:read only")
	}
	if w.Jobs["publish"].Permissions["contents"] != "write" {
		return fmt.Errorf("draft publisher needs contents:write")
	}
	for _, name := range []string{"homebrew", "windows-packages"} {
		if len(w.Jobs[name].Permissions) != 0 {
			return fmt.Errorf("public-only downstream must inherit read-only permissions: %s", name)
		}
	}
	return nil
}

func TestV040RecoveryDraftReadPermissions(t *testing.T) {
	w := readWorkflow(t, "recover-v040-publication")
	if err := recoveryDraftReadPermissions(w); err != nil {
		t.Fatal(err)
	}
	for _, mutation := range []string{"missing", "read only", "missing actions", "broad defaults", "extra signing"} {
		t.Run(mutation, func(t *testing.T) {
			changed := readWorkflow(t, "recover-v040-publication")
			j := changed.Jobs["validate"]
			switch mutation {
			case "missing":
				j.Permissions = nil
			case "read only":
				j.Permissions["contents"] = "read"
			case "missing actions":
				delete(j.Permissions, "actions")
			case "broad defaults":
				changed.Permissions["contents"] = "write"
			case "extra signing":
				j.Permissions["id-token"] = "write"
			}
			changed.Jobs["validate"] = j
			if recoveryDraftReadPermissions(changed) == nil {
				t.Fatal("unsafe or insufficient permission mutation accepted")
			}
		})
	}
}

func TestMacOSRoutesAndAlwaysEmittedPRGate(t *testing.T) {
	w := readWorkflow(t, "macos")
	for _, event := range []string{"pull_request", "push", "schedule", "workflow_dispatch"} {
		if _, ok := w.On[event]; !ok {
			t.Fatalf("missing event %s", event)
		}
	}
	if len(w.On["pull_request"].Content) != 0 {
		t.Fatal("PR workflow must not be path/branch filtered")
	}
	for _, name := range []string{"pr-intel", "pr-arm-build"} {
		j := w.Jobs[name]
		if j.RunsOn != "macos-15-intel" || j.If != "github.event_name == 'pull_request'" {
			t.Fatalf("PR route %s: %+v", name, j)
		}
	}
	gate := w.Jobs["pr-gate"]
	if gate.Name != "macOS PR gate" || gate.If != "always() && github.event_name == 'pull_request'" ||
		!reflect.DeepEqual(gate.needs(), []string{"pr-intel", "pr-arm-build"}) ||
		!strings.Contains(gate.commands(), "check-gate.py pr-intel pr-arm-build") {
		t.Fatal("PR gate can skip required results")
	}
	if !strings.Contains(w.Jobs["pr-intel"].commands(), "darwin-evidence.py test") {
		t.Fatal("Intel full acceptance missing")
	}
	if !strings.Contains(w.Jobs["pr-arm-build"].commands(), "crossbuild-darwin.sh") ||
		strings.Contains(w.Jobs["pr-arm-build"].commands(), "darwin-evidence.py test") {
		t.Fatal("cross-build must not claim target execution")
	}
	native := w.Jobs["native"]
	if native.If != "github.event_name != 'pull_request'" || native.Strategy.FailFast {
		t.Fatal("native route must retain both architectures")
	}
	want := map[string]string{"arm64": "macos-15", "x86_64": "macos-15-intel"}
	for _, target := range native.Strategy.Matrix.Include {
		if want[target.Arch] != target.Runner {
			t.Fatal("native architecture/runner mismatch")
		}
		delete(want, target.Arch)
	}
	if len(want) != 0 {
		t.Fatal("native architecture missing")
	}
}
