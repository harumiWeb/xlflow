package coordination

import (
	"errors"
	"os"
	"path/filepath"
	"testing"

	"golang.org/x/sys/windows"
)

func TestCommonDeletePendingIsContentionNotPermission(t *testing.T) {
	root := t.TempDir()
	key, _ := CommonKey(ResourceWorkbook, "book.xlsm")
	lease, err := AcquireCommon(t.Context(), root, key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	path, err := windows.UTF16PtrFromString(lease.Marker)
	if err != nil {
		t.Fatal(err)
	}
	handle, err := windows.CreateFile(path, windows.GENERIC_READ|windows.DELETE, windows.FILE_SHARE_READ|windows.FILE_SHARE_WRITE|windows.FILE_SHARE_DELETE, nil, windows.OPEN_EXISTING, windows.FILE_FLAG_DELETE_ON_CLOSE, 0)
	if err != nil {
		t.Fatal(err)
	}
	defer func() {
		if handle != windows.InvalidHandle {
			_ = windows.CloseHandle(handle)
		}
	}()
	lease.Retain()
	deleteFlag := byte(1)
	var iosb windows.IO_STATUS_BLOCK
	if err := windows.NtSetInformationFile(handle, &iosb, &deleteFlag, 1, windows.FileDispositionInformation); err != nil {
		t.Fatal(err)
	}
	// The last handle deliberately keeps the deleted name in delete-pending.
	if file, err := os.OpenFile(lease.Marker, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0600); file != nil {
		_ = file.Close()
		t.Fatal("fixture did not retain delete-pending")
	} else if !errors.Is(err, os.ErrPermission) {
		t.Fatalf("Win32 did not conflate error: %v", err)
	}
	for _, shared := range []bool{false, true} {
		if _, err := AcquireCommon(t.Context(), root, key, shared, false); !errors.Is(err, ErrWorkbookBusy) {
			t.Fatalf("delete-pending was operational failure (shared=%t): %v", shared, err)
		}
	}
	entries, err := os.ReadDir(filepath.Join(root, key, "readers"))
	if err != nil || len(entries) != 0 {
		t.Fatalf("rejected reader left an owner marker: %v %v", entries, err)
	}
	if err := windows.CloseHandle(handle); err != nil {
		t.Fatal(err)
	}
	handle = windows.InvalidHandle
	next, err := AcquireCommon(t.Context(), root, key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	if err := next.Release(); err != nil {
		t.Fatal(err)
	}
}

func TestCommonReaderProbePreservesACLFailureAndCleansOnlyItsOwnMarker(t *testing.T) {
	root := t.TempDir()
	key, _ := CommonKey(ResourceWorkbook, "Book.xlsm")
	writer, err := AcquireCommon(t.Context(), root, key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	original, err := windows.GetNamedSecurityInfo(writer.Marker, windows.SE_FILE_OBJECT, windows.DACL_SECURITY_INFORMATION)
	if err != nil {
		t.Fatal(err)
	}
	dacl, _, err := original.DACL()
	if err != nil {
		t.Fatal(err)
	}
	before, err := os.ReadFile(writer.Marker)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() {
		if err := windows.SetNamedSecurityInfo(writer.Marker, windows.SE_FILE_OBJECT, windows.DACL_SECURITY_INFORMATION, nil, nil, dacl, nil); err != nil {
			t.Error(err)
		}
		after, err := os.ReadFile(writer.Marker)
		if err != nil || string(after) != string(before) {
			t.Errorf("foreign writer was changed: %q %v", after, err)
		}
		if err := writer.Release(); err != nil {
			t.Error(err)
		}
	})
	// Deny SYNCHRONIZE, which the synchronous NT probe explicitly requests.
	deny, err := windows.SecurityDescriptorFromString("D:P(D;;0x00100000;;;WD)(A;;FA;;;WD)")
	if err != nil {
		t.Fatal(err)
	}
	denied, _, err := deny.DACL()
	if err != nil {
		t.Fatal(err)
	}
	if err := windows.SetNamedSecurityInfo(writer.Marker, windows.SE_FILE_OBJECT, windows.DACL_SECURITY_INFORMATION|windows.PROTECTED_DACL_SECURITY_INFORMATION, nil, nil, denied, nil); err != nil {
		t.Fatal(err)
	}
	for _, wait := range []bool{false, true} {
		if _, err := AcquireCommon(t.Context(), root, key, true, wait); !errors.Is(err, os.ErrPermission) || errors.Is(err, ErrWorkbookBusy) {
			t.Fatalf("writer probe denial was masked or retried (wait=%t): %v", wait, err)
		}
	}
	entries, err := os.ReadDir(filepath.Join(root, key, "readers"))
	if err != nil || len(entries) != 0 {
		t.Fatalf("denied reader left an owner marker: %v %v", entries, err)
	}
}

func TestCommonACLPermissionIsNeverRetryableContention(t *testing.T) {
	root := t.TempDir()
	original, err := windows.GetNamedSecurityInfo(root, windows.SE_FILE_OBJECT, windows.DACL_SECURITY_INFORMATION)
	if err != nil {
		t.Fatal(err)
	}
	dacl, _, err := original.DACL()
	if err != nil {
		t.Fatal(err)
	}
	deny, err := windows.SecurityDescriptorFromString("D:P(D;;0x00000002;;;WD)(A;;FA;;;WD)")
	if err != nil {
		t.Fatal(err)
	}
	denied, _, err := deny.DACL()
	if err != nil {
		t.Fatal(err)
	}
	if err := windows.SetNamedSecurityInfo(root, windows.SE_FILE_OBJECT, windows.DACL_SECURITY_INFORMATION|windows.PROTECTED_DACL_SECURITY_INFORMATION, nil, nil, denied, nil); err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() {
		if err := windows.SetNamedSecurityInfo(root, windows.SE_FILE_OBJECT, windows.DACL_SECURITY_INFORMATION, nil, nil, dacl, nil); err != nil {
			t.Error(err)
		}
	})
	file, err := createCommonMarker(filepath.Join(root, "writer.json"))
	if file != nil {
		_ = file.Close()
		t.Fatal("ACL denied create succeeded")
	}
	if !errors.Is(err, os.ErrPermission) || errors.Is(err, ErrWorkbookBusy) {
		t.Fatalf("ACL failure masked as contention: %v", err)
	}
}
