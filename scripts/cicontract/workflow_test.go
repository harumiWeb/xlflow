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
	If   string            `yaml:"if"`
	ID   string            `yaml:"id"`
	Env  map[string]string `yaml:"env"`
	Name string            `yaml:"name"`
	Run  string            `yaml:"run"`
	Uses string            `yaml:"uses"`
	With map[string]string `yaml:"with"`
}

type matrix struct {
	Include []struct {
		Runner string `yaml:"runner"`
		Arch   string `yaml:"arch"`
	} `yaml:"include"`
	Expression string
}

func (m *matrix) UnmarshalYAML(value *yaml.Node) error {
	if value.Kind == yaml.ScalarNode {
		m.Expression = value.Value
		return nil
	}
	type plain matrix
	return value.Decode((*plain)(m))
}

type job struct {
	Name        string            `yaml:"name"`
	If          string            `yaml:"if"`
	Needs       yaml.Node         `yaml:"needs"`
	RunsOn      string            `yaml:"runs-on"`
	Permissions map[string]string `yaml:"permissions"`
	Outputs     map[string]string `yaml:"outputs"`
	Steps       []step            `yaml:"steps"`
	Strategy    struct {
		FailFast bool   `yaml:"fail-fast"`
		Matrix   matrix `yaml:"matrix"`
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
	for _, target := range []string{"build-darwin", "build-linux"} {
		if !strings.Contains(w.Jobs[target].commands(), "scripts/release/homebrew.py smoke dist") {
			return fmt.Errorf("release must install/test the exact native candidate through Homebrew: %s", target)
		}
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
		"missing native Homebrew": func(w *workflow) {
			j := w.Jobs["build-darwin"]
			for i := range j.Steps {
				if strings.Contains(j.Steps[i].Run, "homebrew.py smoke") {
					j.Steps[i].Run = "echo removed"
				}
			}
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

func homebrewContract(w workflow) error {
	if len(w.On) != 2 || len(w.Jobs) != 3 || !reflect.DeepEqual(w.Permissions, map[string]string{"contents": "read"}) {
		return fmt.Errorf("Homebrew routes must stay read-only PR/main only")
	}
	for _, event := range []string{"pull_request", "push"} {
		var trigger struct {
			Paths    []string `yaml:"paths"`
			Branches []string `yaml:"branches"`
		}
		node, ok := w.On[event]
		if !ok || node.Decode(&trigger) != nil ||
			(event == "pull_request" && !reflect.DeepEqual(trigger.Paths, []string{
				"scripts/release/**", ".github/workflows/release.yml", ".github/workflows/homebrew.yml",
			})) || (event == "push" && (len(trigger.Paths) != 0 || !reflect.DeepEqual(trigger.Branches, []string{"main"}))) {
			return fmt.Errorf("Homebrew planner/build inputs must still trigger PR/main: %s", event)
		}
	}
	plan, candidate, gate := w.Jobs["plan"], w.Jobs["candidate"], w.Jobs["gate"]
	if plan.Name != "Homebrew plan" || plan.If != "" || plan.RunsOn != "ubuntu-latest" ||
		!reflect.DeepEqual(plan.Outputs, map[string]string{"matrix": "${{ steps.route.outputs.matrix }}"}) ||
		strings.TrimSpace(plan.commands()) != "python3 scripts/release/homebrew-ci.py plan" {
		return fmt.Errorf("explicit planner output required")
	}
	if candidate.Name != "Homebrew candidate (${{ matrix.target }})" || candidate.If != "" ||
		!reflect.DeepEqual(candidate.needs(), []string{"plan"}) || candidate.Strategy.FailFast ||
		candidate.Strategy.Matrix.Expression != "${{ fromJSON(needs.plan.outputs.matrix) }}" ||
		candidate.RunsOn != "${{ matrix.runner }}" {
		return fmt.Errorf("candidates must consume the successful exact plan")
	}
	found := false
	for _, s := range candidate.Steps {
		if s.Name == "Ruby syntax, style, audit, install, version and saved-file tests" {
			found = s.If == "" && s.Run == "python3 scripts/release/homebrew.py smoke dist '${{ matrix.target }}' v0.40.0"
		}
	}
	if !found || !strings.Contains(candidate.commands(), "scripts/release/build-darwin.sh") ||
		!strings.Contains(candidate.commands(), "go build -trimpath") {
		return fmt.Errorf("every native candidate must build and execute the complete Homebrew smoke")
	}
	if gate.Name != "Homebrew candidate gate" || gate.If != "always()" ||
		!reflect.DeepEqual(gate.needs(), []string{"plan", "candidate"}) ||
		strings.TrimSpace(gate.commands()) != "python3 scripts/release/homebrew-ci.py gate" {
		return fmt.Errorf("planner and candidate results must always be aggregated")
	}
	found = false
	for _, s := range gate.Steps {
		if s.Run == "python3 scripts/release/homebrew-ci.py gate" {
			found = reflect.DeepEqual(s.Env, map[string]string{
				"HOMEBREW_MATRIX": "${{ needs.plan.outputs.matrix }}", "GATE_NEEDS": "${{ toJSON(needs) }}",
			})
		}
	}
	if !found {
		return fmt.Errorf("gate must verify the actual matrix and needs outcomes")
	}
	return nil
}

func TestHomebrewPlannedRoutesAndFailClosedAggregate(t *testing.T) {
	if err := homebrewContract(readWorkflow(t, "homebrew")); err != nil {
		t.Fatal(err)
	}
	for _, mutation := range []string{"no planner", "empty output", "different matrix", "skip candidate", "skip gate", "partial gate", "missing smoke", "conditional smoke", "missing outcomes", "filtered main"} {
		t.Run(mutation, func(t *testing.T) {
			w := readWorkflow(t, "homebrew")
			plan, candidate, gate := w.Jobs["plan"], w.Jobs["candidate"], w.Jobs["gate"]
			switch mutation {
			case "no planner":
				candidate.Needs = yaml.Node{}
			case "empty output":
				plan.Outputs = nil
			case "different matrix":
				candidate.Strategy.Matrix.Expression = "${{ fromJSON('[]') }}"
			case "skip candidate":
				candidate.If = "false"
			case "skip gate":
				gate.If = "success()"
			case "partial gate":
				gate.Needs.Content = gate.Needs.Content[:1]
			case "missing smoke", "conditional smoke":
				for i := range candidate.Steps {
					if strings.Contains(candidate.Steps[i].Run, "homebrew.py smoke") {
						if mutation == "missing smoke" {
							candidate.Steps[i].Run = "echo removed"
						} else {
							candidate.Steps[i].If = "false"
						}
					}
				}
			case "missing outcomes":
				gate.Steps[len(gate.Steps)-1].Env = nil
			case "filtered main":
				var trigger yaml.Node
				if err := trigger.Encode(map[string]any{"branches": []string{"main"}, "paths": []string{"scripts/release/**"}}); err != nil {
					t.Fatal(err)
				}
				w.On["push"] = trigger
			}
			w.Jobs["plan"], w.Jobs["candidate"], w.Jobs["gate"] = plan, candidate, gate
			if homebrewContract(w) == nil {
				t.Fatal("unsafe Homebrew route accepted")
			}
		})
	}
}

func recoveryEffectContract(w workflow) error {
	publish := w.Jobs["publish"]
	if !reflect.DeepEqual(publish.Outputs, map[string]string{"publication": "${{ steps.publication.outputs.publication }}"}) {
		return fmt.Errorf("successful publisher must pass its recorded identity/acceptance to downstream")
	}
	stage, check, sign, effect := -1, -1, -1, -1
	for i, s := range publish.Steps {
		if strings.HasSuffix(s.Run, " stage candidates") {
			stage = i
		}
		if strings.HasSuffix(s.Run, " sign-check candidates") && s.If == "" {
			check = i
		}
		if strings.HasPrefix(s.Uses, "actions/attest@") {
			sign = i
		}
		if strings.HasSuffix(s.Run, " publish candidates") && s.ID == "publication" {
			effect = i
		}
	}
	if stage < 0 || check != stage+1 || sign != check+1 || effect != sign+1 {
		return fmt.Errorf("staging must be followed by the immediate pre-sign guard, signing and verified publication")
	}
	found := false
	for _, s := range w.Jobs["homebrew"].Steps {
		if strings.HasSuffix(s.Run, " homebrew candidates") {
			found = s.Env["RECOVERY_PUBLICATION"] == "${{ needs.publish.outputs.publication }}"
		}
	}
	if !found {
		return fmt.Errorf("downstream may only consume the successful original publisher output")
	}
	return nil
}

func TestRecoveryEffectGuardsAndRecordedDownstream(t *testing.T) {
	if err := recoveryEffectContract(readWorkflow(t, "recover-v040-publication")); err != nil {
		t.Fatal(err)
	}
	for _, mutation := range []string{"no signing guard", "late signing guard", "conditional guard", "no output", "manual record", "wrong publisher step"} {
		t.Run(mutation, func(t *testing.T) {
			w := readWorkflow(t, "recover-v040-publication")
			publish, homebrew := w.Jobs["publish"], w.Jobs["homebrew"]
			switch mutation {
			case "no output":
				publish.Outputs = nil
			case "manual record":
				homebrew.Steps[len(homebrew.Steps)-1].Env["RECOVERY_PUBLICATION"] = "${{ inputs.record }}"
			default:
				for i, s := range append([]step(nil), publish.Steps...) {
					if strings.HasSuffix(s.Run, " sign-check candidates") {
						switch mutation {
						case "no signing guard":
							publish.Steps[i].Run = "echo removed"
						case "late signing guard":
							publish.Steps[i], publish.Steps[i+1] = publish.Steps[i+1], publish.Steps[i]
						case "conditional guard":
							publish.Steps[i].If = "false"
						}
					}
					if mutation == "wrong publisher step" && s.ID == "publication" {
						publish.Steps[i].ID = "other"
					}
				}
			}
			w.Jobs["publish"], w.Jobs["homebrew"] = publish, homebrew
			if recoveryEffectContract(w) == nil {
				t.Fatal("unsafe effect/retry boundary accepted")
			}
		})
	}
}
