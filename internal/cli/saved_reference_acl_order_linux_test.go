package cli

import (
	"bytes"
	"encoding/binary"
	"fmt"
	"os"
	"path/filepath"
	"testing"

	"golang.org/x/sys/unix"
)

// No named principal and no effective group/other access: mode group bits
// represent MASK=r, while the owning group's ACL entry grants nothing.
func referenceMaskReadGroupNoneACL() []byte {
	value := binary.LittleEndian.AppendUint32(nil, 2)
	for _, entry := range []struct{ tag, perm uint16 }{{1, 6}, {4, 0}, {16, 4}, {32, 0}} {
		value = binary.LittleEndian.AppendUint16(value, entry.tag)
		value = binary.LittleEndian.AppendUint16(value, entry.perm)
		value = binary.LittleEndian.AppendUint32(value, ^uint32(0))
	}
	return value
}

func TestSavedReferencesLinuxACLMaskIsNotGroupPermission(t *testing.T) {
	path := filepath.Join(t.TempDir(), "xlflow.toml")
	if err := os.WriteFile(path, []byte("original"), 0600); err != nil {
		t.Fatal(err)
	}
	acl := referenceMaskReadGroupNoneACL()
	// Apply only this restrictive ACL to our own fixture. Never chmod 0640
	// without its ACL, change a parent/user ACL, or test another principal.
	if err := unix.Setxattr(path, "system.posix_acl_access", acl, 0); err != nil {
		t.Fatal(err)
	}
	info, err := os.Stat(path)
	if err != nil {
		t.Fatal(err)
	}
	if info.Mode().Perm() != 0640 {
		t.Fatalf("ACL mask control has mode %o", info.Mode().Perm())
	}
	_, security, err := readReferenceConfig(path, info, readReferenceFile)
	if err != nil {
		t.Fatal(err)
	}
	f, err := security.newSiblingWithPreparation(path, func(f *os.File) error {
		ops := referenceLinuxOperations(f)
		chmod := ops.chmod
		ops.chmod = func(mode os.FileMode) error {
			if mode != 0 {
				return fmt.Errorf("guard blocked original-mode chmod before syscall")
			}
			return chmod(mode)
		}
		return prepareReferenceLinuxSibling(security, ops, uint32(os.Geteuid()))
	})
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = f.Close(); removeOwnedReferenceFile(f.Name(), f.owned) }()
	prepared, err := captureReferenceSecurity(f.File)
	if err != nil || !security.equal(prepared) {
		t.Fatal("prepared ACL/mode/owner/group/labels mismatch", err)
	}
	got := make([]byte, 1024)
	n, err := unix.Getxattr(path, "system.posix_acl_access", got)
	if err != nil || !bytes.Equal(got[:max(n, 0)], acl) {
		t.Fatal("ACL changed", err)
	}
	after, err := os.Stat(path)
	if err != nil || after.Mode().Perm() != 0640 {
		t.Fatal("mode changed", err)
	}
	if !os.SameFile(info, after) {
		t.Fatal("fixture source identity changed")
	}
	body, err := os.ReadFile(path)
	if err != nil || string(body) != "original" {
		t.Fatal("fixture source contents changed", err)
	}
}
