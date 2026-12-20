package main

import (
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

func TestCommittedGoldSourceRangesAndDigests(t *testing.T) {
	root, err := filepath.Abs("../../..")
	if err != nil {
		t.Fatal(err)
	}
	sites, err := loadGold(root, "gold.jsonl")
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
