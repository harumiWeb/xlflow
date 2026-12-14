package coordination

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"unsafe"

	"golang.org/x/sys/windows"
)

// Win32 maps both delete-pending and actual ACL denial to Access Denied.
// Keep NT status until contention is classified; permission never falls back.
func createCommonMarker(path string) (*os.File, error) {
	abs, err := filepath.Abs(path)
	if err != nil {
		return nil, err
	}
	ntPath := `\??\` + strings.TrimPrefix(abs, `\\?\`)
	if strings.HasPrefix(abs, `\\`) && !strings.HasPrefix(abs, `\\?\`) {
		ntPath = `\??\UNC\` + abs[2:]
	}
	name, err := windows.NewNTUnicodeString(ntPath)
	if err != nil {
		return nil, err
	}
	attributes := windows.OBJECT_ATTRIBUTES{Length: uint32(unsafe.Sizeof(windows.OBJECT_ATTRIBUTES{})), ObjectName: name, Attributes: windows.OBJ_CASE_INSENSITIVE}
	var handle windows.Handle
	var status windows.IO_STATUS_BLOCK
	err = windows.NtCreateFile(&handle, windows.FILE_GENERIC_WRITE, &attributes, &status, nil, windows.FILE_ATTRIBUTE_NORMAL,
		windows.FILE_SHARE_READ|windows.FILE_SHARE_WRITE|windows.FILE_SHARE_DELETE, windows.FILE_CREATE,
		windows.FILE_NON_DIRECTORY_FILE|windows.FILE_SYNCHRONOUS_IO_NONALERT, 0, 0)
	if errors.Is(err, windows.STATUS_DELETE_PENDING) || errors.Is(err, windows.STATUS_SHARING_VIOLATION) {
		return nil, &CommonBusyError{Marker: path}
	}
	if ntStatus, ok := err.(windows.NTStatus); ok {
		err = ntStatus.Errno()
	}
	if err != nil {
		return nil, &os.PathError{Op: "create common marker", Path: path, Err: err}
	}
	return os.NewFile(uintptr(handle), path), nil
}

func validateCommonVolume(root string) error {
	value, err := windows.UTF16PtrFromString(root)
	if err != nil {
		return err
	}
	if windows.GetDriveType(value) != windows.DRIVE_FIXED {
		return fmt.Errorf("common coordination requires a fixed local Windows drive: %s", root)
	}
	return nil
}
