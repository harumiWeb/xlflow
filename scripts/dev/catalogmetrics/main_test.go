package main

import (
	"os"
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/semanticrefs"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

func TestCanonicalCollectorPreservesShadowingAndMissingInventory(t *testing.T) {
	doc, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Main.bas", ModuleKind: "standard"}, []byte("Option Explicit\nPublic Sub Example()\nConst xlUp As Long = 7\nDebug.Print xlUp, fmShowDropButtonWhenAlways\nEnd Sub\n"))
	if err != nil {
		t.Fatal(err)
	}
	for _, p := range profiles()[:2] {
		t.Run(p.Name, func(t *testing.T) {
			loaded, err := typedb.LoadForProject(t.TempDir(), p.Inventory)
			if err != nil {
				t.Fatal(err)
			}
			resolver := semanticrefs.Resolver(procedureir.BuildProjectResolver([]procedureir.DocumentIR{doc}, nil, true), loaded.Symbols)
			seen := map[string]row{}
			err = collect(doc, row{Profile: p.Name, Library: "unknown", ProjectBindingComplete: true}, resolver, loaded, func(r row) error {
				if r.Fact == "value-read" {
					seen[r.Name] = r
				}
				return nil
			})
			if err != nil {
				t.Fatal(err)
			}
			if r := seen["xlUp"]; r.Library != "project" || r.State != typedb.Resolved || r.BoundKind != "project-value" {
				t.Fatalf("shadowed constant incorrectly attributed: %+v", r)
			}
			r := seen["fmShowDropButtonWhenAlways"]
			if p.Name == "no-reference" {
				if r.State != typedb.Incomplete || r.Library != "unknown" {
					t.Fatalf("missing inventory inferred library or absence: %+v", r)
				}
			} else if r.State != typedb.Resolved || r.Library != "MSForms" {
				t.Fatalf("explicit profile positive missing: %+v", r)
			}
		})
	}
}

func TestRejectStaleExecutableAfterCatalogSwitch(t *testing.T) {
	root := t.TempDir()
	if err := os.MkdirAll(filepath.Join(root, "internal"), 0o755); err != nil {
		t.Fatal(err)
	}
	command := func(args ...string) string {
		t.Helper()
		out, err := git(root, args...)
		if err != nil {
			t.Fatal(err)
		}
		return out
	}
	command("init", "--quiet")
	command("config", "user.name", "Catalog metrics test")
	command("config", "user.email", "metrics@example.invalid")
	path := filepath.Join(root, "internal", "catalog.json")
	if err := os.WriteFile(path, []byte("baseline"), 0o644); err != nil {
		t.Fatal(err)
	}
	command("add", ".")
	command("commit", "--quiet", "-m", "baseline")
	baseline := command("rev-parse", "HEAD")
	if err := verifyCompiledRevision(root, baseline, baseline, false); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, []byte("target"), 0o644); err != nil {
		t.Fatal(err)
	}
	command("add", ".")
	command("commit", "--quiet", "-m", "catalog target")
	target := command("rev-parse", "HEAD")
	if err := verifyCompiledRevision(root, target, baseline, false); err == nil {
		t.Fatal("stale embedded catalog executable accepted for target worktree")
	}
	if err := verifyCompiledRevision(root, target, target, true); err == nil {
		t.Fatal("uncommitted compiled provenance accepted")
	}
}

func TestCommittedGoldSourceRangesAndDigests(t *testing.T) {
	root, err := filepath.Abs("../../..")
	if err != nil {
		t.Fatal(err)
	}
	ledger, err := os.ReadFile("gold.jsonl")
	if err != nil {
		t.Fatal(err)
	}
	sites, err := loadGold(root, ledger)
	if err != nil {
		t.Fatal(err)
	}
	if len(sites) == 0 {
		t.Fatal("empty gold ledger")
	}
	strata := map[string]bool{}
	for _, s := range sites {
		strata[s.Stratum] = true
	}
	for _, required := range []string{"shadowing", "invalid-assignment", "With-receiver", "UserForm-initialization", "optional-default-access", "qualified-type", "global-function"} {
		if !strata[required] {
			t.Errorf("missing declared stratum %s", required)
		}
	}
}

func TestAmbiguousProjectScopeDoesNotBecomePositive(t *testing.T) {
	got, reason := state(procedureir.ResolutionAmbiguous, procedureir.ScopeProject)
	if got != typedb.Incomplete || reason != "ambiguity" {
		t.Fatalf("ambiguous scope promoted to a binding: %s/%s", got, reason)
	}
}

func TestExternalCallPlaceholdersAreNotProjectBindings(t *testing.T) {
	source := []byte("Attribute VB_Name = \"Main\"\nOption Explicit\nPublic Sub Helper()\nEnd Sub\nPublic Sub Example()\nApplication.UnknownMethod\nDebug.Print 1\nMe.Show\nMain.UnknownHostMember\nHelper\nEnd Sub\n")
	doc, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Main.frm", ModuleKind: "form"}, source)
	if err != nil {
		t.Fatal(err)
	}
	loaded, err := typedb.LoadForProject(t.TempDir(), profiles()[0].Inventory)
	if err != nil {
		t.Fatal(err)
	}
	resolver := semanticrefs.Resolver(procedureir.BuildProjectResolver([]procedureir.DocumentIR{doc}, nil, true), loaded.Symbols)
	seen := map[string]row{}
	err = collect(doc, row{Profile: "no-reference", Library: "unknown", ProjectBindingComplete: true}, resolver, loaded, func(r row) error {
		if r.Fact == "call" {
			seen[r.Name] = r
		}
		return nil
	})
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"Application.UnknownMethod", "Debug.Print", "Me.Show", "Main.UnknownHostMember"} {
		r, ok := seen[name]
		if !ok || r.Binding != procedureir.ResolutionExternal || r.State != typedb.Incomplete || r.Library != "unknown" {
			t.Errorf("unverified call %s promoted to a binding: %+v", name, r)
		}
	}
	if r := seen["Helper"]; r.Binding != procedureir.ResolutionMatched || r.State != typedb.Resolved || r.Library != "project" {
		t.Errorf("confirmed project call lost: %+v", r)
	}
}
