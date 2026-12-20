package cli

import (
	"bytes"
	"context"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/spf13/cobra"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/coordination"
	packpkg "github.com/harumiWeb/xlflow/internal/pack"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
)

func savedReferenceCommand(t *testing.T, root string, args ...string) (string, error) {
	t.Helper()
	manager, err := coordination.NewManager(filepath.Join(root, ".coordination-test"))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	a := &app{cwd: root, stdout: &out, stderr: &bytes.Buffer{}, coordination: manager}
	cmd := a.rootCommand()
	cmd.SetArgs(args)
	err = cmd.ExecuteContext(t.Context())
	return out.String(), err
}

func savedReferenceWorkbook(t *testing.T, root string) string {
	t.Helper()
	body, _, err := packpkg.BuildBlankWorkbook([]packpkg.SourceModule{
		{Name: "ThisWorkbook", Type: packpkg.ModuleTypeDocument, Source: "Option Explicit\n"},
		{Name: "Sheet1", Type: packpkg.ModuleTypeDocument, Source: "Option Explicit\n"},
	}, packpkg.BlankOptions{CodePage: 1252})
	if err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(root, "synthetic.xlsm")
	if err := os.WriteFile(path, body, 0600); err != nil {
		t.Fatal(err)
	}
	return path
}

func TestSavedReferencesCLIDiscoveryApplyConflictAndNoAcquisition(t *testing.T) {
	t.Setenv("XLFLOW_WSL", "0")
	root := t.TempDir()
	home := t.TempDir()
	t.Setenv("HOME", home)
	t.Setenv("USERPROFILE", home)
	t.Setenv("XDG_CACHE_HOME", filepath.Join(home, "cache"))
	path := savedReferenceWorkbook(t, root)
	if err := config.Write(filepath.Join(root, config.FileName), config.Default()); err != nil {
		t.Fatal(err)
	}
	before, err := os.ReadFile(filepath.Join(root, config.FileName))
	if err != nil {
		t.Fatal(err)
	}
	args := []string{"inspect", "references", "--path", path, "--format", "json"}
	if checkReferenceFileWrites() == nil {
		args = append(args, "--out", "review.json")
	}
	out, err := savedReferenceCommand(t, root, args...)
	if err != nil {
		t.Fatalf("inspect: %s %v", out, err)
	}
	var env struct {
		Inspect struct {
			Inventory vbaproject.SavedReferenceInventory `json:"inventory"`
			Preview   string                             `json:"semantic_toml"`
		} `json:"inspect"`
	}
	if err := json.Unmarshal([]byte(out), &env); err != nil {
		t.Fatal(err)
	}
	if env.Inspect.Inventory.Complete || len(env.Inspect.Inventory.References) != 2 || !strings.Contains(env.Inspect.Preview, "references_complete = false") || strings.Contains(env.Inspect.Preview, "minor = 8") {
		t.Fatal(out)
	}
	after, _ := os.ReadFile(filepath.Join(root, config.FileName))
	if !bytes.Equal(before, after) {
		t.Fatal("discovery changed config")
	}
	if checkReferenceFileWrites() != nil {
		if out, err := savedReferenceCommand(t, root, "inspect", "references", "--path", path, "--out", "review.json", "--json"); err == nil || !strings.Contains(out, "saved_references_output_unsupported") {
			t.Fatalf("unsupported review output was not refused: %s %v", out, err)
		}
		if out, err := savedReferenceCommand(t, root, "type", "db", "apply-references", "--inventory", "absent.json", "--json"); err == nil || !strings.Contains(out, "saved_references_apply_unsupported") {
			t.Fatalf("unsupported apply was not refused: %s %v", out, err)
		}
		after, _ = os.ReadFile(filepath.Join(root, config.FileName))
		if !bytes.Equal(before, after) {
			t.Fatal("unsupported apply changed configuration")
		}
		if _, err := os.Lstat(filepath.Join(root, "review.json")); !os.IsNotExist(err) {
			t.Fatal("unsupported output created a review file")
		}
		entries, err := os.ReadDir(home)
		if err != nil || len(entries) != 0 {
			t.Fatalf("unexpected home/cache writes: %v %v", entries, err)
		}
		return
	}
	if out, err := savedReferenceCommand(t, root, "inspect", "references", "--path", path, "--out", "review.json", "--json"); err == nil || !strings.Contains(out, "saved_references_output_failed") {
		t.Fatal("existing review silently overwritten")
	}
	out, err = savedReferenceCommand(t, root, "type", "db", "apply-references", "--inventory", "review.json", "--json")
	if err != nil {
		t.Fatalf("apply: %s %v", out, err)
	}
	after, _ = os.ReadFile(filepath.Join(root, config.FileName))
	if !bytes.HasPrefix(after, before) {
		t.Fatal("authored config/comment bytes changed")
	}
	cfg, err := config.Load(root)
	if err != nil || cfg.Semantic.ReferencesComplete || len(cfg.Semantic.References) != 2 || cfg.Semantic.References[1].Name != "Office" || cfg.Semantic.References[1].Minor != 0 {
		t.Fatalf("%+v %v", cfg.Semantic, err)
	}
	for _, flags := range [][]string{nil, {"--replace-semantic"}} {
		out, err := savedReferenceCommand(t, root, append([]string{"type", "db", "apply-references", "--inventory", "review.json", "--json"}, flags...)...)
		if len(flags) == 0 {
			if err == nil || !strings.Contains(out, "--replace-semantic") {
				t.Fatal("authored semantic overwrite was not refused")
			}
			unchanged, _ := os.ReadFile(filepath.Join(root, config.FileName))
			if !bytes.Equal(unchanged, after) {
				t.Fatal("failed apply mutated config")
			}
		} else if err != nil {
			t.Fatalf("explicit replacement: %s %v", out, err)
		}
	}
	// The isolated home/cache stays empty: no TypeDB status/import/bootstrap API is used.
	entries, err := os.ReadDir(home)
	if err != nil || len(entries) != 0 {
		t.Fatalf("unexpected home/cache writes: %v %v", entries, err)
	}
}

func TestSavedReferencesCLIInvalidInputsAndLocalDelegationPolicy(t *testing.T) {
	t.Setenv("XLFLOW_WSL", "0")
	root := t.TempDir()
	for _, args := range [][]string{
		{"inspect", "references", "--format", "markdown", "--path", "absent.xlsm"},
		{"inspect", "references", "--path", "absent.xlsm"},
		{"type", "db", "apply-references"},
		{"type", "db", "apply-references", "--inventory", "absent.json"},
	} {
		if out, err := savedReferenceCommand(t, root, append(args, "--json")...); err == nil {
			t.Fatalf("invalid command succeeded: %v %s", args, out)
		}
	}
	for _, path := range []string{"inspect references", "type db apply-references"} {
		d, err := coordination.LookupCLI(path)
		if err != nil || d.RequiresExcel || len(d.Bridge) != 0 {
			t.Fatalf("acquisition seam: %+v %v", d, err)
		}
		a := &app{}
		root := a.rootCommand()
		cmd, _, err := root.Find(strings.Fields(path))
		if err != nil {
			t.Fatal(err)
		}
		if shouldDelegateCommand(cmd, strings.Fields(path)[0]) {
			t.Fatalf("file command delegated: %s", path)
		}
	}
}

func TestSavedReferencesConfigPublicationRejectsChangedAndCanceled(t *testing.T) {
	root := t.TempDir()
	path := filepath.Join(root, "xlflow.toml")
	original := []byte("# authored\n")
	if err := os.WriteFile(path, original, 0600); err != nil {
		t.Fatal(err)
	}
	info, err := os.Stat(path)
	if err != nil {
		t.Fatal(err)
	}
	cmd := &cobra.Command{}
	cmd.SetContext(context.Background())
	changed := []byte("# concurrent authored edit\n")
	if err := os.WriteFile(path, changed, 0600); err != nil {
		t.Fatal(err)
	}
	if err := publishReferenceConfig(cmd, path, original, []byte("new"), info); err == nil {
		t.Fatal("concurrent config edit overwritten")
	}
	ctx, cancel := context.WithCancel(t.Context())
	cancel()
	cmd.SetContext(ctx)
	if err := publishReferenceConfig(cmd, path, changed, []byte("new"), info); err == nil {
		t.Fatal("canceled config apply published")
	}
	got, _ := os.ReadFile(path)
	if !bytes.Equal(got, changed) {
		t.Fatal("authored file modified after rejection")
	}
	if matches, err := filepath.Glob(filepath.Join(root, ".xlflow-references-*.tmp")); err != nil || len(matches) != 0 {
		t.Fatal("temporary config leak")
	}
}
