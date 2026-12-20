package cli

import (
	"crypto/rand"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"unsafe"

	"golang.org/x/sys/windows"
)

type referenceFileSecurity struct {
	sd                        *windows.SECURITY_DESCRIPTOR
	owner, group, dacl, label string
	control                   windows.SECURITY_DESCRIPTOR_CONTROL
	mode                      os.FileMode
}

func referenceACLBytes(acl *windows.ACL) (string, error) {
	if acl == nil {
		return "null", nil
	}
	var result []byte
	for i := uint32(0); i < uint32(acl.AceCount); i++ {
		var ace *windows.ACCESS_ALLOWED_ACE
		if err := windows.GetAce(acl, i, &ace); err != nil {
			return "", err
		}
		if ace.Header.AceSize < uint16(unsafe.Sizeof(windows.ACE_HEADER{})) {
			return "", fmt.Errorf("invalid ACE size")
		}
		result = append(result, unsafe.Slice((*byte)(unsafe.Pointer(ace)), int(ace.Header.AceSize))...)
	}
	return "present:" + string(result), nil
}

func captureReferenceSecurity(f *os.File) (referenceFileSecurity, error) {
	var result referenceFileSecurity
	handle := windows.Handle(f.Fd())
	var fsFlags uint32
	if err := windows.GetVolumeInformationByHandle(handle, nil, 0, nil, nil, &fsFlags, nil, 0); err != nil {
		return result, err
	}
	if fsFlags&windows.FILE_PERSISTENT_ACLS == 0 {
		return result, fmt.Errorf("filesystem cannot verify persistent ACLs")
	}
	var attrs windows.ByHandleFileInformation
	if err := windows.GetFileInformationByHandle(handle, &attrs); err != nil {
		return result, err
	}
	if attrs.FileAttributes&(windows.FILE_ATTRIBUTE_ENCRYPTED|windows.FILE_ATTRIBUTE_READONLY) != 0 {
		return result, fmt.Errorf("encrypted or read-only configuration cannot be safely replaced")
	}
	info, err := f.Stat()
	if err != nil {
		return result, err
	}
	result.mode = info.Mode()
	const flags = windows.OWNER_SECURITY_INFORMATION | windows.GROUP_SECURITY_INFORMATION | windows.DACL_SECURITY_INFORMATION | windows.LABEL_SECURITY_INFORMATION
	sd, err := windows.GetSecurityInfo(handle, windows.SE_FILE_OBJECT, flags)
	if err != nil {
		return result, err
	}
	owner, _, err := sd.Owner()
	if err != nil || owner == nil {
		return result, fmt.Errorf("cannot read file owner: %v", err)
	}
	group, _, err := sd.Group()
	if err != nil || group == nil {
		return result, fmt.Errorf("cannot read file group: %v", err)
	}
	dacl, _, err := sd.DACL()
	if err != nil || dacl == nil {
		return result, fmt.Errorf("unsupported absent/null file DACL: %v", err)
	}
	result.dacl, err = referenceACLBytes(dacl)
	if err != nil {
		return result, err
	}
	sacl, _, err := sd.SACL()
	if err != nil && err != windows.ERROR_OBJECT_NOT_FOUND {
		return result, err
	}
	result.label = "absent"
	if err == nil {
		result.label, err = referenceACLBytes(sacl)
		if err != nil {
			return result, err
		}
	}
	control, _, err := sd.Control()
	if err != nil {
		return result, err
	}
	const controlMask = windows.SE_DACL_PRESENT | windows.SE_DACL_DEFAULTED | windows.SE_DACL_PROTECTED | windows.SE_DACL_AUTO_INHERITED | windows.SE_DACL_AUTO_INHERIT_REQ
	result.control = control & controlMask
	result.owner, result.group, result.sd = owner.String(), group.String(), sd
	return result, nil
}

func (s referenceFileSecurity) equal(other referenceFileSecurity) bool {
	return s.owner == other.owner && s.group == other.group && s.dacl == other.dacl && s.label == other.label && s.control == other.control && s.mode == other.mode
}

// The only permitted normalization is the creation-time loss of AI from an
// otherwise identical protected descriptor. The callback operates on the same
// empty handle and must recapture security; no data may precede this guard.
func (s referenceFileSecurity) restoreProtectedAI(actual referenceFileSecurity, restore func() (referenceFileSecurity, error)) (referenceFileSecurity, error) {
	if s.control != 0x1404 || actual.control != 0x1004 {
		return actual, nil
	}
	expected := s
	expected.control = actual.control
	if !expected.equal(actual) {
		return actual, nil
	}
	restored, err := restore()
	if err != nil {
		return actual, err
	}
	if !s.equal(restored) {
		return actual, fmt.Errorf("protected DACL normalization did not retain original security")
	}
	return restored, nil
}

func createReferenceWindowsFile(path string, sd *windows.SECURITY_DESCRIPTOR, extraAccess uint32) (*os.File, error) {
	name, err := windows.UTF16PtrFromString(path)
	if err != nil {
		return nil, err
	}
	attrs := windows.SecurityAttributes{Length: uint32(unsafe.Sizeof(windows.SecurityAttributes{})), SecurityDescriptor: sd}
	handle, err := windows.CreateFile(name, windows.GENERIC_WRITE|windows.READ_CONTROL|windows.FILE_READ_ATTRIBUTES|extraAccess, 0, &attrs, windows.CREATE_NEW, windows.FILE_ATTRIBUTE_NORMAL, 0)
	runtime.KeepAlive(sd)
	if err != nil {
		return nil, &os.PathError{Op: "create secure reference file", Path: path, Err: err}
	}
	return os.NewFile(uintptr(handle), path), nil
}

func createPrivateReferenceReview(path string) (*os.File, error) {
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		return nil, err
	}
	sid := user.User.Sid.String()
	sd, err := windows.SecurityDescriptorFromString("O:" + sid + "D:P(A;;FA;;;" + sid + ")")
	if err != nil {
		return nil, err
	}
	f, err := createReferenceWindowsFile(path, sd, 0)
	if err != nil {
		return nil, err
	}
	info, err := f.Stat()
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	security, err := captureReferenceSecurity(f)
	var dacl *windows.ACL
	if err == nil {
		dacl, _, err = security.sd.DACL()
	}
	if err == nil && (security.owner != sid || security.control&windows.SE_DACL_PROTECTED == 0 || dacl.AceCount != 1) {
		err = fmt.Errorf("private review DACL did not retain owner-only creation")
	}
	if err == nil {
		expected, _, aclErr := sd.DACL()
		if aclErr != nil {
			err = aclErr
		} else {
			encoded, aclErr := referenceACLBytes(expected)
			if aclErr != nil {
				err = aclErr
			} else if encoded != security.dacl {
				err = fmt.Errorf("private review ACE differs from current user full-access grant")
			}
		}
	}
	if err != nil {
		_ = f.Close()
		removeOwnedReferenceFile(path, info)
		return nil, err
	}
	return f, nil
}

func (s referenceFileSecurity) newSibling(path string) (*referenceOwnedFile, error) {
	var last referenceFileSecurity
	descriptors := []*windows.SECURITY_DESCRIPTOR{s.sd}
	if s.control&windows.SE_DACL_PROTECTED == 0 {
		dacl, _, err := s.sd.DACL()
		if err != nil {
			return nil, err
		}
		inheritedOnly := dacl != nil
		for i := uint32(0); inheritedOnly && i < uint32(dacl.AceCount); i++ {
			var ace *windows.ACCESS_ALLOWED_ACE
			if err := windows.GetAce(dacl, i, &ace); err != nil {
				return nil, err
			}
			inheritedOnly = ace.Header.AceFlags&windows.INHERITED_ACE != 0
		}
		// For a wholly inherited DACL, normal creation is a second candidate,
		// not a repair. Accept only an exact creation-time metadata match.
		if inheritedOnly {
			descriptors = append(descriptors, nil)
		}
	}
	for _, descriptor := range descriptors {
		for range 10 {
			var random [16]byte
			if _, err := rand.Read(random[:]); err != nil {
				return nil, err
			}
			target := filepath.Join(filepath.Dir(path), fmt.Sprintf(".xlflow-references-%x.tmp", random))
			// The descriptor is supplied at creation, never repaired after writing.
			var extraAccess uint32
			if s.control == 0x1404 {
				extraAccess = windows.WRITE_DAC
			}
			f, err := createReferenceWindowsFile(target, descriptor, extraAccess)
			if os.IsExist(err) {
				continue
			}
			if err != nil {
				return nil, err
			}
			info, err := f.Stat()
			if err != nil {
				_ = f.Close()
				return nil, err
			}
			actual, err := captureReferenceSecurity(f)
			last = actual
			if err == nil {
				actual, err = s.restoreProtectedAI(actual, func() (referenceFileSecurity, error) {
					dacl, _, aclErr := s.sd.DACL()
					if aclErr != nil || dacl == nil {
						return actual, fmt.Errorf("cannot restore non-null protected DACL: %v", aclErr)
					}
					if err := windows.SetSecurityInfo(windows.Handle(f.Fd()), windows.SE_FILE_OBJECT, windows.DACL_SECURITY_INFORMATION|windows.PROTECTED_DACL_SECURITY_INFORMATION, nil, nil, dacl, nil); err != nil {
						return actual, err
					}
					return captureReferenceSecurity(f)
				})
			}
			if err == nil && s.equal(actual) {
				return &referenceOwnedFile{File: f, owned: info}, nil
			}
			_ = f.Close()
			removeOwnedReferenceFile(target, info)
			if err != nil {
				return nil, err
			}
			break
		}
	}
	return nil, fmt.Errorf("new configuration cannot reproduce original security (owner=%t group=%t DACL=%t label=%t control=%#x/%#x mode=%t)", s.owner == last.owner, s.group == last.group, s.dacl == last.dacl, s.label == last.label, s.control, last.control, s.mode == last.mode)
}
