package cli

import (
	"bytes"
	"context"
	"encoding/binary"
	"io"
	"os"
	"path/filepath"
	"testing"

	"github.com/spf13/cobra"
	"golang.org/x/sys/unix"
)

func maskedReferenceACL(uid uint32) []byte {
	value := binary.LittleEndian.AppendUint32(nil, 2)
	for _, entry := range []struct {
		tag, perm uint16
		id        uint32
	}{{1, 6, ^uint32(0)}, {2, 4, uid}, {4, 0, ^uint32(0)}, {16, 0, ^uint32(0)}, {32, 0, ^uint32(0)}} {
		value = binary.LittleEndian.AppendUint16(value, entry.tag)
		value = binary.LittleEndian.AppendUint16(value, entry.perm)
		value = binary.LittleEndian.AppendUint32(value, entry.id)
	}
	return value
}

func TestSavedReferencesLinuxSecurityFailureBeforePublication(t *testing.T) {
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
	_ = f.Close()
	if _, err := captureReferenceSecurity(f); err == nil {
		t.Fatal("closed handle accepted")
	}
	cmd := &cobra.Command{}
	cmd.SetContext(context.Background())
	acl := maskedReferenceACL(65534)
	err = publishReferenceConfigWithRead(cmd, path, []byte("original"), []byte("secret updated"), info, func(f *os.File) ([]byte, error) {
		body, err := io.ReadAll(f)
		if err != nil {
			return nil, err
		}
		if err := unix.Setxattr(path, "system.posix_acl_access", acl, 0); err != nil {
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
	value := make([]byte, 1024)
	n, err := unix.Getxattr(path, "system.posix_acl_access", value)
	if err != nil || !bytes.Equal(value[:max(n, 0)], acl) {
		t.Fatal("concurrent security edit was overwritten")
	}
	temps, err := filepath.Glob(filepath.Join(filepath.Dir(path), ".xlflow-references-*.tmp"))
	if err != nil || len(temps) != 0 {
		t.Fatalf("failed sibling not removed: %v %v", temps, err)
	}
}

func TestSavedReferencesLinuxPreservesMaskedACL(t *testing.T) {
	path := filepath.Join(t.TempDir(), "xlflow.toml")
	if err := os.WriteFile(path, []byte("original"), 0600); err != nil {
		t.Fatal(err)
	}
	acl := maskedReferenceACL(65534)
	// The named-user entry is masked to zero: no additional principal gains
	// effective access, and only this disposable fixture file is changed.
	if err := unix.Setxattr(path, "system.posix_acl_access", acl, 0); err != nil {
		t.Fatal(err)
	}
	info, err := os.Stat(path)
	if err != nil {
		t.Fatal(err)
	}
	if info.Mode().Perm() != 0600 {
		t.Fatal("fixture broadened effective mode")
	}
	cmd := &cobra.Command{}
	cmd.SetContext(context.Background())
	if err := publishReferenceConfig(cmd, path, []byte("original"), []byte("updated"), info); err != nil {
		t.Fatal(err)
	}
	got := make([]byte, 1024)
	n, err := unix.Getxattr(path, "system.posix_acl_access", got)
	t.Logf("fixture=%s originalACL=%x actualACL=%x err=%v", path, acl, got[:max(n, 0)], err)
	if err != nil || !bytes.Equal(got[:n], acl) {
		t.Fatal("replacement lost per-file POSIX ACL")
	}
}

func TestSavedReferencesLinuxPreservesGroup(t *testing.T) {
	if os.Geteuid() != 0 {
		t.Skip("group-assignment control uses existing container uid0; no privilege escalation")
	}
	path := filepath.Join(t.TempDir(), "xlflow.toml")
	if err := os.WriteFile(path, []byte("original"), 0600); err != nil {
		t.Fatal(err)
	}
	if err := os.Chown(path, -1, 65534); err != nil {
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
	var stat unix.Stat_t
	if err := unix.Stat(path, &stat); err != nil {
		t.Fatal(err)
	}
	t.Logf("fixture=%s gid=%d mode=%o", path, stat.Gid, stat.Mode&0777)
	if stat.Gid != 65534 || stat.Mode&0777 != 0600 {
		t.Fatal("replacement lost group/mode")
	}
}
