//go:build darwin

package cli

import (
	"bytes"
	"encoding/json"
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"syscall"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
)

func darwinReferenceACL(t *testing.T, path string) string {
	t.Helper()
	out, err := exec.Command("/bin/ls", "-led", path).CombinedOutput()
	if err != nil {
		t.Fatalf("fixture ACL read: %v %s", err, out)
	}
	return string(out)
}

func TestSavedReferencesDarwinRefusesWritesAndRetainsStdout(t *testing.T) {
	t.Setenv("XLFLOW_WSL", "0")
	home := t.TempDir()
	t.Setenv("HOME", home)
	t.Setenv("USERPROFILE", home)
	t.Setenv("XDG_CACHE_HOME", filepath.Join(home, "cache"))
	t.Setenv("XLFLOW_TYPE_DB_DIR", filepath.Join(home, "empty-typedb"))
	for _, acl := range []bool{false, true} {
		name := "ordinary"
		if acl {
			name = "restrictive-ACL"
		}
		t.Run(name, func(t *testing.T) {
			root := t.TempDir()
			book := savedReferenceWorkbook(t, root)
			path := filepath.Join(root, config.FileName)
			if err := config.Write(path, config.Default()); err != nil {
				t.Fatal(err)
			}
			if acl {
				user, err := exec.Command("/usr/bin/id", "-un").Output()
				if err != nil {
					t.Fatal(err)
				}
				// Restrict this disposable file only. Never alter a parent, user ACL,
				// privilege, or an unrelated file, and never add an allow grant.
				out, err := exec.Command("/bin/chmod", "+a", "user:"+strings.TrimSpace(string(user))+" deny execute", path).CombinedOutput()
				if err != nil {
					t.Fatalf("fixture ACL setup: %v %s", err, out)
				}
			}
			beforeACL := darwinReferenceACL(t, path)
			hasACL := false
			for _, line := range strings.Split(beforeACL, "\n") {
				hasACL = hasACL || strings.HasPrefix(strings.TrimSpace(line), "0:")
			}
			if hasACL != acl {
				t.Fatalf("fixture does not establish requested ACL control: %s", beforeACL)
			}
			before, err := os.ReadFile(path)
			if err != nil {
				t.Fatal(err)
			}
			info, err := os.Stat(path)
			if err != nil {
				t.Fatal(err)
			}
			out, err := savedReferenceCommand(t, root, "inspect", "references", "--path", book, "--json")
			if err != nil {
				t.Fatalf("stdout discovery failed: %s %v", out, err)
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
			if env.Inspect.Inventory.Complete || len(env.Inspect.Inventory.References) != 2 || !strings.Contains(env.Inspect.Preview, "references_complete = false") {
				t.Fatal(out)
			}
			text, err := savedReferenceCommand(t, root, "inspect", "references", "--path", book)
			if err != nil || !strings.Contains(text, "saved references: 2") || !strings.Contains(text, "--json") || strings.Contains(text, `"raw"`) {
				t.Fatalf("private summary contract changed: %s %v", text, err)
			}
			for _, ref := range env.Inspect.Inventory.References {
				privateValues := []string{ref.Name}
				if ref.Stored != nil {
					privateValues = append(privateValues, ref.Stored.Path)
				}
				for _, private := range privateValues {
					if private != "" && strings.Contains(text, private) {
						t.Fatal("text summary exposed reference evidence", text)
					}
				}
			}
			// Test-authored input, not a product review-file export. Its validity
			// ensures apply refusal is the OS policy, not malformed inventory.
			body, err := json.Marshal(env.Inspect.Inventory)
			if err != nil {
				t.Fatal(err)
			}
			if _, err := vbaproject.DecodeReviewedInventory(body); err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(filepath.Join(root, "fixture-review.json"), body, 0600); err != nil {
				t.Fatal(err)
			}
			for _, args := range [][]string{
				{"inspect", "references", "--path", book, "--out", "not-created.json", "--json"},
				{"type", "db", "apply-references", "--inventory", "fixture-review.json", "--json"},
				{"type", "db", "apply-references", "--inventory", "fixture-review.json", "--replace-semantic", "--json"},
			} {
				out, err := savedReferenceCommand(t, root, args...)
				if err == nil || !strings.Contains(out, "_unsupported") || !strings.Contains(out, "stdout") || !strings.Contains(out, "privately") || !strings.Contains(out, "manually") {
					t.Fatalf("missing safe refusal/guidance: %s %v", out, err)
				}
			}
			if _, err := os.Lstat(filepath.Join(root, "not-created.json")); !os.IsNotExist(err) {
				t.Fatal("unsupported review created a file")
			}
			after, err := os.ReadFile(path)
			if err != nil || !bytes.Equal(before, after) {
				t.Fatalf("original contents changed: %v", err)
			}
			current, err := os.Stat(path)
			if err != nil {
				t.Fatal(err)
			}
			oldStat, newStat := info.Sys().(*syscall.Stat_t), current.Sys().(*syscall.Stat_t)
			if !os.SameFile(info, current) || info.Mode() != current.Mode() || oldStat.Uid != newStat.Uid || oldStat.Gid != newStat.Gid || beforeACL != darwinReferenceACL(t, path) {
				t.Fatal("original identity/security changed")
			}
			if matches, err := filepath.Glob(filepath.Join(root, ".xlflow-references-*.tmp")); err != nil || len(matches) != 0 {
				t.Fatal("unsupported operation created a sibling")
			}
			// Defense in depth: low-level publication helpers also refuse before
			// creating anything, even if future callers omit the command guard.
			if err := writeNewReviewFile(filepath.Join(root, "direct.json"), []byte("confidential fixture")); !errors.Is(err, errReferenceFileWritesUnsupported) {
				t.Fatal(err)
			}
			if f, err := (referenceFileSecurity{}).newSibling(path); !errors.Is(err, errReferenceFileWritesUnsupported) || f != nil {
				t.Fatalf("unsafe low-level sibling: %v %v", f, err)
			}
			if _, err := os.Lstat(filepath.Join(root, "direct.json")); !os.IsNotExist(err) {
				t.Fatal("low-level review created a file")
			}
			t.Logf("fixture=%s ACL=%t; stdout incomplete inventory/preview succeeded; command/helper writes refused; original body/identity/owner/group/mode/ACL unchanged", path, acl)
		})
	}
	entries, err := os.ReadDir(home)
	if err != nil || len(entries) != 0 {
		t.Fatalf("acquisition/cache side effects: %v %v", entries, err)
	}
}
