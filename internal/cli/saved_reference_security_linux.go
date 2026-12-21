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

const referenceAccessACLName = "system.posix_acl_access"

// Probe directly: attribute-list omission is not proof that an access ACL is
// absent. Only ENODATA establishes absence; unreadable/empty values fail closed.
func readReferenceLinuxAccessACL(get func([]byte) (int, error)) ([]byte, bool, error) {
	size, err := get(nil)
	if err == unix.ENODATA {
		return nil, false, nil
	}
	if err != nil {
		return nil, false, err
	}
	if size <= 0 || size > 64<<10 {
		return nil, false, fmt.Errorf("invalid access ACL size")
	}
	value := make([]byte, size)
	n, err := get(value)
	if err != nil {
		return nil, false, err
	}
	if n <= 0 || n > len(value) {
		return nil, false, fmt.Errorf("access ACL changed while reading")
	}
	return value[:n], true, nil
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
		case referenceAccessACLName:
			continue // Read independently of listing below.
		case "security.selinux", "security.SMACK64":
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
	acl, present, err := readReferenceLinuxAccessACL(func(value []byte) (int, error) {
		return unix.Fgetxattr(fd, referenceAccessACLName, value)
	})
	if err != nil {
		return result, err
	}
	if present {
		result.attrs[referenceAccessACLName] = acl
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
	return s.newSiblingWithPreparation(path, func(f *os.File) error {
		return prepareReferenceLinuxSibling(s, referenceLinuxOperations(f), uint32(os.Geteuid()))
	})
}

func (s referenceFileSecurity) newSiblingWithPreparation(path string, prepare func(*os.File) error) (*referenceOwnedFile, error) {
	f, err := os.CreateTemp(filepath.Dir(path), ".xlflow-references-*.tmp")
	if err != nil {
		return nil, err
	}
	info, err := f.Stat()
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	if err := prepare(f); err != nil {
		_ = f.Close()
		removeOwnedReferenceFile(f.Name(), info)
		return nil, err
	}
	return &referenceOwnedFile{File: f, owned: info}, nil
}

// Per-invocation operations allow tests to reject unsafe ordering before a real
// chmod. No global hooks, another principal, or permission-broadening probe.
type referenceLinuxPreparationOps struct {
	capture   func() (referenceFileSecurity, error)
	chmod     func(os.FileMode) error
	chown     func(uint32, uint32) error
	setattr   func(string, []byte) error
	removeACL func() error
}

func referenceLinuxOperations(f *os.File) referenceLinuxPreparationOps {
	fd := int(f.Fd())
	return referenceLinuxPreparationOps{
		capture:   func() (referenceFileSecurity, error) { return captureReferenceSecurity(f) },
		chmod:     f.Chmod,
		chown:     func(uid, gid uint32) error { return f.Chown(int(uid), int(gid)) },
		setattr:   func(name string, value []byte) error { return unix.Fsetxattr(fd, name, value, 0) },
		removeACL: func() error { return unix.Fremovexattr(fd, referenceAccessACLName) },
	}
}

func prepareReferenceLinuxSibling(want referenceFileSecurity, ops referenceLinuxPreparationOps, creator uint32) error {
	current, err := ops.capture()
	if err != nil {
		return err
	}
	if current.uid != creator || current.mode&0077 != 0 {
		return fmt.Errorf("created configuration sibling is not private to its creator")
	}
	transferred := want.uid != current.uid
	if transferred {
		// Otherwise owner read/write permissions could transfer to a different
		// uid before its original ACL/labels are established.
		if err := ops.chmod(0); err != nil {
			return err
		}
		limited, err := ops.capture()
		if err != nil {
			return err
		}
		if limited.uid != current.uid || limited.gid != current.gid || limited.mode != 0 {
			return fmt.Errorf("cannot prove private ownership transfer")
		}
	}
	if want.uid != current.uid || want.gid != current.gid {
		if err := ops.chown(want.uid, want.gid); err != nil {
			return err
		}
	}
	private := func(s referenceFileSecurity) bool {
		return s.uid == want.uid && s.gid == want.gid && s.mode&0077 == 0 && (!transferred || s.mode == 0)
	}
	current, err = ops.capture()
	if err != nil {
		return err
	}
	if !private(current) {
		return fmt.Errorf("configuration ownership preparation is not private")
	}
	// Labels are deterministic and complete before access rights are restored.
	// Never iterate labels and the access ACL through the same unordered map.
	for _, name := range []string{"security.selinux", "security.SMACK64"} {
		expected, expectedPresent := want.attrs[name]
		observed, observedPresent := current.attrs[name]
		if !expectedPresent && observedPresent {
			return fmt.Errorf("unexpected configuration security label %s", name)
		}
		if expectedPresent && (!observedPresent || !bytes.Equal(expected, observed)) {
			if err := ops.setattr(name, expected); err != nil {
				return err
			}
		}
	}
	current, err = ops.capture()
	if err != nil {
		return err
	}
	if !private(current) || !referenceLinuxLabelsEqual(want, current) {
		return fmt.Errorf("configuration labels/ownership could not be prepared privately")
	}
	if acl, present := want.attrs[referenceAccessACLName]; present {
		if len(acl) == 0 {
			return fmt.Errorf("empty original access ACL")
		}
		// ACL_MASK is not ACL_GROUP_OBJ. Replace directly while private; never
		// project its group mode bits onto an ACL-free intermediate file.
		if err := ops.setattr(referenceAccessACLName, acl); err != nil {
			return err
		}
	} else {
		if err := ops.removeACL(); err != nil && err != unix.ENODATA {
			return err
		}
		current, err = ops.capture() // Includes a direct ENODATA/present ACL probe.
		if err != nil {
			return err
		}
		_, present := current.attrs[referenceAccessACLName]
		if present || !private(current) || !referenceLinuxLabelsEqual(want, current) {
			return fmt.Errorf("cannot prove private access ACL absence")
		}
		if err := ops.chmod(os.FileMode(want.mode)); err != nil {
			return err
		}
	}
	actual, err := ops.capture()
	if err != nil {
		return err
	}
	if !want.equal(actual) {
		return fmt.Errorf("new configuration cannot reproduce uid/gid/mode/ACL/labels")
	}
	return nil
}

func referenceLinuxLabelsEqual(a, b referenceFileSecurity) bool {
	for _, name := range []string{"security.selinux", "security.SMACK64"} {
		av, ap := a.attrs[name]
		bv, bp := b.attrs[name]
		if ap != bp || !bytes.Equal(av, bv) {
			return false
		}
	}
	return true
}
