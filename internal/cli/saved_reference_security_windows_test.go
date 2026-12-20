package cli

import (
	"context"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"testing"

	"github.com/spf13/cobra"
	"golang.org/x/sys/windows"
)

func TestSavedReferencesWindowsProtectedAIGuard(t *testing.T) {
	source := referenceFileSecurity{owner: "owner", group: "group", dacl: "ordered ACE bytes", label: "label", control: 0x1404, mode: 0666}
	created := source
	created.control = 0x1004
	for _, field := range []string{"exact", "owner", "group", "dacl", "label", "mode", "control", "reverse"} {
		t.Run(field, func(t *testing.T) {
			s, a := source, created
			switch field {
			case "owner":
				a.owner += "different"
			case "group":
				a.group += "different"
			case "dacl":
				a.dacl += "different"
			case "label":
				a.label += "different"
			case "mode":
				a.mode = 0444
			case "control":
				a.control = 4
			case "reverse":
				s, a = created, source
			}
			calls := 0
			got, err := s.restoreProtectedAI(a, func() (referenceFileSecurity, error) { calls++; return source, nil })
			if err != nil {
				t.Fatal(err)
			}
			if field == "exact" {
				if calls != 1 || !got.equal(source) {
					t.Fatal("exact restoration failed")
				}
			} else if calls != 0 {
				t.Fatal("restoration called outside exact protected AI case")
			}
		})
	}
	for _, setterError := range []bool{false, true} {
		_, err := source.restoreProtectedAI(created, func() (referenceFileSecurity, error) {
			if setterError {
				return created, errors.New("fixture setter failure")
			}
			return created, nil // Successful setter without exact recaptured state.
		})
		if err == nil {
			t.Fatal("unverified restoration accepted")
		}
	}
}

func TestSavedReferencesWindowsPrivateCreation(t *testing.T) {
	path := filepath.Join(t.TempDir(), "review.json")
	if err := writeNewReviewFile(path, []byte("fixture")); err != nil {
		t.Fatal(err)
	}
	sd, err := windows.GetNamedSecurityInfo(path, windows.SE_FILE_OBJECT, windows.OWNER_SECURITY_INFORMATION|windows.DACL_SECURITY_INFORMATION)
	if err != nil {
		t.Fatal(err)
	}
	control, _, err := sd.Control()
	if err != nil {
		t.Fatal(err)
	}
	dacl, _, err := sd.DACL()
	if err != nil {
		t.Fatal(err)
	}
	t.Logf("fixture=%s security=%s", path, sd.String())
	if control&windows.SE_DACL_PROTECTED == 0 || dacl == nil || dacl.AceCount != 1 {
		t.Fatalf("review inherits additional principals: %s", sd.String())
	}
}

func TestSavedReferencesWindowsPreservesRestrictedFileSecurity(t *testing.T) {
	for _, multiple := range []bool{false, true} {
		t.Run(fmt.Sprint(multiple), func(t *testing.T) { testRestrictedReferenceSecurity(t, multiple) })
	}
}

func testRestrictedReferenceSecurity(t *testing.T, multiple bool) {
	path := filepath.Join(t.TempDir(), "xlflow.toml")
	if err := os.WriteFile(path, []byte("original"), 0600); err != nil {
		t.Fatal(err)
	}
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		t.Fatal(err)
	}
	// Narrow only this owned fixture file. Never change parent or user ACLs.
	aces := "(A;;FA;;;" + user.User.Sid.String() + ")"
	if multiple {
		// Deny execute on this fixture only; do not grant another principal.
		aces = "(D;;0x20;;;" + user.User.Sid.String() + ")" + aces
	}
	private, err := windows.SecurityDescriptorFromString("D:P" + aces)
	if err != nil {
		t.Fatal(err)
	}
	dacl, _, err := private.DACL()
	if err != nil {
		t.Fatal(err)
	}
	if err := windows.SetNamedSecurityInfo(path, windows.SE_FILE_OBJECT, windows.DACL_SECURITY_INFORMATION|windows.PROTECTED_DACL_SECURITY_INFORMATION, nil, nil, dacl, nil); err != nil {
		t.Fatal(err)
	}
	const flags = windows.OWNER_SECURITY_INFORMATION | windows.GROUP_SECURITY_INFORMATION | windows.DACL_SECURITY_INFORMATION
	before, err := windows.GetNamedSecurityInfo(path, windows.SE_FILE_OBJECT, flags)
	if err != nil {
		t.Fatal(err)
	}
	info, err := os.Stat(path)
	if err != nil {
		t.Fatal(err)
	}
	cmd := &cobra.Command{}
	cmd.SetContext(context.Background())
	if err := publishReferenceConfig(cmd, path, []byte("original"), []byte("updated"), info); err != nil {
		t.Fatal(err)
	}
	after, err := windows.GetNamedSecurityInfo(path, windows.SE_FILE_OBJECT, flags)
	if err != nil {
		t.Fatal(err)
	}
	t.Logf("fixture=%s before=%s after=%s", path, before.String(), after.String())
	if before.String() != after.String() {
		t.Fatal("replacement changed protected per-file security")
	}
}

func TestSavedReferencesWindowsSecurityFailureBeforePublication(t *testing.T) {
	path := filepath.Join(t.TempDir(), "xlflow.toml")
	if err := os.WriteFile(path, []byte("original"), 0600); err != nil {
		t.Fatal(err)
	}
	info, err := os.Stat(path)
	if err != nil {
		t.Fatal(err)
	}
	f, err := os.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	security, err := captureReferenceSecurity(f)
	_ = f.Close()
	if err != nil {
		t.Fatal(err)
	}
	if _, err := captureReferenceSecurity(f); err == nil {
		t.Fatal("closed handle accepted")
	}
	// Synthetic label mismatch tests the refusal guard, without changing any
	// integrity label or privilege on the machine.
	security.label += "unreproducible"
	if f, err := security.newSibling(path); err == nil {
		_ = f.Close()
		t.Fatal("label mismatch accepted")
	}
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		t.Fatal(err)
	}
	private, err := windows.SecurityDescriptorFromString("D:P(A;;FA;;;" + user.User.Sid.String() + ")")
	if err != nil {
		t.Fatal(err)
	}
	dacl, _, err := private.DACL()
	if err != nil {
		t.Fatal(err)
	}
	cmd := &cobra.Command{}
	cmd.SetContext(context.Background())
	err = publishReferenceConfigWithRead(cmd, path, []byte("original"), []byte("secret updated"), info, func(f *os.File) ([]byte, error) {
		body, err := io.ReadAll(f)
		if err != nil {
			return nil, err
		}
		// Narrow only the disposable file during final same-handle read.
		if err := windows.SetNamedSecurityInfo(path, windows.SE_FILE_OBJECT, windows.DACL_SECURITY_INFORMATION|windows.PROTECTED_DACL_SECURITY_INFORMATION, nil, nil, dacl, nil); err != nil {
			return nil, err
		}
		return body, nil
	})
	if err == nil {
		t.Fatal("security-only concurrent edit accepted")
	}
	body, err := os.ReadFile(path)
	if err != nil || string(body) != "original" {
		t.Fatalf("original changed: %q %v", body, err)
	}
	temps, err := filepath.Glob(filepath.Join(filepath.Dir(path), ".xlflow-references-*.tmp"))
	if err != nil || len(temps) != 0 {
		t.Fatalf("failed sibling not removed: %v %v", temps, err)
	}
}
