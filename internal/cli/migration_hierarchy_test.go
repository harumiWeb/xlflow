package cli

import (
	"bytes"
	"errors"
	"path/filepath"
	"testing"

	"github.com/harumiWeb/xlflow/internal/coordination"
)

func TestMigrationHierarchyPlanAndPartialAdmission(t *testing.T) {
	for _, mode := range []string{"frm", "sidecar"} {
		for _, kind := range []string{"nested", "external", "same"} {
			t.Run(mode+"/"+kind, func(t *testing.T) {
				a, cfg, _, _ := migrationFixture(t, mode)
				if kind == "external" {
					cfg.Src.Forms = filepath.Join(t.TempDir(), "external")
				}
				if kind == "same" {
					cfg.Src.Forms = a.cwd
				}
				requests, err := migrationSourceRequests(a.cwd, cfg)
				if err != nil {
					t.Fatal(err)
				}
				forms, err := coordination.NewSourceTreeIdentity(a.cwd, cfg.Src.Forms)
				if err != nil {
					t.Fatal(err)
				}
				project, err := coordination.NewSourceTreeIdentity(a.cwd, a.cwd)
				if err != nil {
					t.Fatal(err)
				}
				got := map[string]bool{}
				for i, req := range requests {
					if req.Wait || req.Command != "form.migrate.sidecar" || req.ResourceScope != coordination.ResourceSourceTree || req.OperationKind != coordination.OperationMutate || i > 0 && requests[i-1].Identity.LockID >= req.Identity.LockID {
						t.Fatal("wrong request plan", req)
					}
					got[req.Identity.LockID] = req.Shared
				}
				if shared, ok := got[forms.LockID]; !ok || shared {
					t.Fatal("forms not exclusive")
				}
				shared, present := got[project.LockID]
				if mode == "frm" || kind == "same" {
					if !present || shared {
						t.Fatal("project not exclusive")
					}
				} else if kind == "nested" {
					if !present || !shared {
						t.Fatal("missing project ancestor intent")
					}
				} else if present {
					t.Fatal("external repair added project root")
				}
				for _, ancestor := range coordination.SourceTreeLockHierarchy(forms)[1:] {
					if _, ok := got[ancestor.LockID]; !ok {
						t.Fatal("ancestor missing")
					}
				}
				other, err := coordination.NewManager(a.coordination.StateDir())
				if err != nil {
					t.Fatal(err)
				}
				last := requests[len(requests)-1]
				last.Shared = false
				owner, err := other.Acquire(t.Context(), last)
				if err != nil {
					t.Fatal(err)
				}
				a.stdout, a.stderr, a.json = &bytes.Buffer{}, &bytes.Buffer{}, true
				err = a.withMigrationAdmission(migrationCommand(t), cfg, func() { t.Fatal("entered after partial admission failure") })
				if e := owner.Release(); e != nil {
					t.Fatal(e)
				}
				if !errors.Is(err, coordination.ErrSourceTreeBusy) || len(a.migrationSources) != 0 || a.activeLeases != nil {
					t.Fatal("wrong failure or leaked grants", err)
				}
				for _, req := range requests {
					req.Shared = false
					grant, e := other.Acquire(t.Context(), req)
					if e != nil {
						t.Fatal("partial grant leaked", e)
					}
					if e = grant.Release(); e != nil {
						t.Fatal(e)
					}
				}
			})
		}
	}
}
