package cli

import (
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"golang.org/x/sys/unix"
)

type referenceFileSecurity struct {
	uid, gid uint32
	mode     uint32
	attrs    map[string][]byte
}

func captureReferenceSecurity(f *os.File) (referenceFileSecurity, error) {
	var result referenceFileSecurity
	fd := int(f.Fd())
	var stat unix.Stat_t
	if err := unix.Fstat(fd, &stat); err != nil {
		return result, err
	}
	result.uid, result.gid, result.mode = stat.Uid, stat.Gid, stat.Mode&07777
	if result.mode&07000 != 0 {
		return result, fmt.Errorf("special permission bits cannot be safely reproduced")
	}
	size, err := unix.Flistxattr(fd, nil)
	if err != nil {
		return result, err
	}
	if size > 64<<10 {
		return result, fmt.Errorf("security attribute list exceeds bound")
	}
	names := make([]byte, size)
	count, err := unix.Flistxattr(fd, names)
	if err != nil {
		return result, err
	}
	if count > len(names) {
		return result, fmt.Errorf("security attribute list changed")
	}
	result.attrs = map[string][]byte{}
	for _, name := range strings.Split(string(names[:count]), "\x00") {
		switch name {
		case "system.posix_acl_access", "security.selinux", "security.SMACK64":
		default:
			if strings.HasPrefix(name, "security.") || strings.HasPrefix(name, "system.") {
				return result, fmt.Errorf("unsupported access-control attribute %s", name)
			}
			continue
		}
		size, err := unix.Fgetxattr(fd, name, nil)
		if err != nil {
			return result, err
		}
		if size > 64<<10 {
			return result, fmt.Errorf("security attribute exceeds bound")
		}
		value := make([]byte, size)
		n, err := unix.Fgetxattr(fd, name, value)
		if err != nil {
			return result, err
		}
		if n > len(value) {
			return result, fmt.Errorf("security attribute changed")
		}
		result.attrs[name] = value[:n]
	}
	return result, nil
}

func (s referenceFileSecurity) equal(other referenceFileSecurity) bool {
	if s.uid != other.uid || s.gid != other.gid || s.mode != other.mode || len(s.attrs) != len(other.attrs) {
		return false
	}
	for name, value := range s.attrs {
		candidate, ok := other.attrs[name]
		if !ok || !bytes.Equal(value, candidate) {
			return false
		}
	}
	return true
}

func createPrivateReferenceReview(path string) (*os.File, error) {
	f, err := os.OpenFile(path, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0600)
	if err != nil {
		return nil, err
	}
	info, err := f.Stat()
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	// Remove masked inherited POSIX ACL entries before any sensitive data write.
	if err = unix.Fremovexattr(int(f.Fd()), "system.posix_acl_access"); err == unix.ENODATA {
		err = nil
	}
	if err == nil {
		err = f.Chmod(0600)
	}
	var security referenceFileSecurity
	if err == nil {
		security, err = captureReferenceSecurity(f)
	}
	if err == nil && (security.uid != uint32(os.Geteuid()) || security.mode != 0600 || security.attrs["system.posix_acl_access"] != nil) {
		err = fmt.Errorf("review file is not owner-only")
	}
	if err != nil {
		_ = f.Close()
		removeOwnedReferenceFile(path, info)
		return nil, err
	}
	return f, nil
}

func (s referenceFileSecurity) newSibling(path string) (*referenceOwnedFile, error) {
	f, err := os.CreateTemp(filepath.Dir(path), ".xlflow-references-*.tmp")
	if err != nil {
		return nil, err
	}
	info, err := f.Stat()
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	fd := int(f.Fd())
	current, err := captureReferenceSecurity(f)
	if err == nil && (s.uid != current.uid || s.gid != current.gid) {
		err = f.Chown(int(s.uid), int(s.gid))
	}
	// Clear inherited access ACL before restoring mode, so chmod cannot widen
	// a previously masked inherited named-user entry.
	if err == nil {
		err = unix.Fremovexattr(fd, "system.posix_acl_access")
		if err == unix.ENODATA {
			err = nil
		}
	}
	if err == nil {
		err = f.Chmod(os.FileMode(s.mode))
	}
	for name, value := range s.attrs {
		if err != nil {
			break
		}
		if name != "system.posix_acl_access" && bytes.Equal(current.attrs[name], value) {
			continue
		}
		err = unix.Fsetxattr(fd, name, value, 0)
	}
	var actual referenceFileSecurity
	if err == nil {
		actual, err = captureReferenceSecurity(f)
	}
	if err == nil && !s.equal(actual) {
		err = fmt.Errorf("new configuration cannot reproduce uid/gid/mode/ACL/labels")
	}
	if err != nil {
		_ = f.Close()
		removeOwnedReferenceFile(f.Name(), info)
		return nil, err
	}
	return &referenceOwnedFile{File: f, owned: info}, nil
}
