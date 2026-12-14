package coordination

import (
	"context"
	"encoding/json"
	"errors"
	"os"
	"path/filepath"
	"sync"
	"sync/atomic"
	"testing"
	"time"
)

// TestCommonInteropProcess is a developer-only cross-process harness. Ordinary
// tests never start another host, and production commands cannot invoke it.
func TestCommonInteropProcess(t *testing.T) {
	value := os.Getenv("XLFLOW_COMMON_PROBE")
	if value == "" {
		t.Skip("developer-only interop harness")
	}
	var options struct {
		Path, Scope, Ready, Stop, Gate string
		Shared, Hierarchy              bool
	}
	if err := json.Unmarshal([]byte(value), &options); err != nil {
		t.Fatal(err)
	}
	if options.Gate != "" {
		if err := os.WriteFile(options.Ready+".arrived", nil, 0o600); err != nil {
			t.Fatal(err)
		}
		deadline := time.Now().Add(30 * time.Second)
		for {
			if _, err := os.Stat(options.Gate); err == nil {
				break
			}
			if time.Now().After(deadline) {
				t.Fatal("interop admission gate timed out")
			}
			time.Sleep(time.Millisecond)
		}
	}
	base, err := os.Getwd()
	if err != nil {
		t.Fatal(err)
	}
	identity, err := NewWorkbookIdentity(base, options.Path)
	if err != nil {
		t.Fatal(err)
	}
	identities := []ResourceIdentity{identity}
	if options.Hierarchy {
		identity, err = NewSourceTreeIdentity(base, options.Path)
		if err != nil {
			t.Fatal(err)
		}
		identities = SourceTreeLockHierarchy(identity)
	}
	var held []*CommonLease
	defer func() {
		for i := len(held) - 1; i >= 0; i-- {
			_ = held[i].Release()
		}
	}()
	for i, item := range identities {
		namespace, key, err := commonLocation(item, ResourceScope(options.Scope))
		if err != nil {
			t.Fatal(err)
		}
		lease, err := AcquireCommon(t.Context(), namespace, key, options.Shared || (options.Hierarchy && i > 0), false)
		if errors.Is(err, ErrWorkbookBusy) {
			if err := os.WriteFile(options.Ready, []byte("busy"), 0o600); err != nil {
				t.Fatal(err)
			}
			return
		}
		if err != nil {
			t.Fatal(err)
		}
		if lease != nil {
			held = append(held, lease)
		}
	}
	if len(held) == 0 {
		t.Fatal("shared mapping did not acquire a common lease")
	}
	marker, _ := json.Marshal(held[0])
	if err := os.WriteFile(options.Ready, marker, 0o600); err != nil {
		t.Fatal(err)
	}
	if options.Stop != "" {
		deadline := time.Now().Add(30 * time.Second)
		for {
			if _, err := os.Stat(options.Stop); err == nil {
				break
			}
			if time.Now().After(deadline) {
				t.Fatal("interop harness release timed out")
			}
			time.Sleep(10 * time.Millisecond)
		}
	}
}

func TestCommonLeasesSharedExclusiveAndIndependent(t *testing.T) {
	root := t.TempDir()
	key, _ := CommonKey(ResourceWorkbook, "build/Book.xlsm")
	first, err := AcquireCommon(t.Context(), root, key, true, false)
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = first.Release() }()
	second, err := AcquireCommon(t.Context(), root, key, true, false)
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = second.Release() }()
	if _, err := AcquireCommon(t.Context(), root, key, false, false); !errors.Is(err, ErrWorkbookBusy) {
		t.Fatalf("writer bypassed readers: %v", err)
	}
	other, _ := CommonKey(ResourceWorkbook, "build/Other.xlsm")
	independent, err := AcquireCommon(t.Context(), root, other, false, false)
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = independent.Release() }()
	_ = first.Release()
	_ = second.Release()
	writer, err := AcquireCommon(t.Context(), root, key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = writer.Release() }()
	for _, shared := range []bool{false, true} {
		if _, err := AcquireCommon(t.Context(), root, key, shared, false); !errors.Is(err, ErrWorkbookBusy) {
			t.Fatalf("bypassed writer: %v", err)
		}
	}
}

func TestCommonConcurrentAdmissionNeverOverlaps(t *testing.T) {
	root := t.TempDir()
	key, _ := CommonKey(ResourceSourceTree, "project/src")
	var readers, writers atomic.Int32
	var workers sync.WaitGroup
	for i := 0; i < 8; i++ {
		workers.Add(1)
		go func(shared bool) {
			defer workers.Done()
			for j := 0; j < 25; j++ {
				lease, err := AcquireCommon(t.Context(), root, key, shared, false)
				if errors.Is(err, ErrWorkbookBusy) {
					continue
				}
				if err != nil {
					t.Error(err)
					return
				}
				if shared {
					readers.Add(1)
					if writers.Load() != 0 {
						t.Error("reader/writer overlap")
					}
					time.Sleep(time.Millisecond)
					readers.Add(-1)
				} else {
					if writers.Add(1) != 1 || readers.Load() != 0 {
						t.Error("exclusive overlap")
					}
					time.Sleep(time.Millisecond)
					writers.Add(-1)
				}
				if err := lease.Release(); err != nil {
					t.Error(err)
					return
				}
			}
		}(i%2 == 0)
	}
	workers.Wait()
}

func TestCommonCancellationDoesNotRemoveHolder(t *testing.T) {
	root := t.TempDir()
	key, _ := CommonKey(ResourceWorkbook, "Book.xlsm")
	lease, err := AcquireCommon(t.Context(), root, key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = lease.Release() }()
	ctx, cancel := context.WithTimeout(t.Context(), 50*time.Millisecond)
	defer cancel()
	if _, err := AcquireCommon(ctx, root, key, false, true); !errors.Is(err, context.DeadlineExceeded) {
		t.Fatalf("wait result: %v", err)
	}
	if _, err := os.Stat(lease.Marker); err != nil {
		t.Fatalf("holder lost its marker: %v", err)
	}
}

func TestCommonRetainedAndForeignTokensAreNeverReclaimed(t *testing.T) {
	root := t.TempDir()
	key, _ := CommonKey(ResourceWorkbook, "Book.xlsm")
	lease, err := AcquireCommon(t.Context(), root, key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	lease.Retain()
	if err := lease.Release(); err != nil {
		t.Fatal(err)
	}
	if _, err := AcquireCommon(t.Context(), root, key, false, false); !errors.Is(err, ErrWorkbookBusy) {
		t.Fatalf("retained token reclaimed: %v", err)
	}
	// Simulate explicit offline recovery after every writer has stopped.
	if err := os.Remove(lease.Marker); err != nil {
		t.Fatal(err)
	}
	next, err := AcquireCommon(t.Context(), root, key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = next.Release() }()
	foreign := &CommonLease{Marker: next.Marker, Key: key, Token: lease.Token}
	if err := foreign.Release(); err == nil {
		t.Fatal("foreign owner cleanup accepted")
	}
	if _, err := os.Stat(next.Marker); err != nil {
		t.Fatalf("foreign cleanup removed current owner: %v", err)
	}
}

func TestCommonPartialFailureAndInvalidStorageFailClosed(t *testing.T) {
	root := t.TempDir()
	key, _ := CommonKey(ResourceWorkbook, "Book.xlsm")
	readers := filepath.Join(root, key, "readers")
	if err := os.MkdirAll(readers, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(readers, "incomplete-orphan"), nil, 0o600); err != nil {
		t.Fatal(err)
	}
	if _, err := AcquireCommon(t.Context(), root, key, false, false); !errors.Is(err, ErrWorkbookBusy) {
		t.Fatalf("incomplete reader bypassed: %v", err)
	}
	if _, err := os.Stat(filepath.Join(root, key, "writer.json")); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("failed writer retained its token: %v", err)
	}
	fileRoot := filepath.Join(t.TempDir(), "not-a-directory")
	if err := os.WriteFile(fileRoot, nil, 0o600); err != nil {
		t.Fatal(err)
	}
	if _, err := AcquireCommon(t.Context(), fileRoot, key, false, false); err == nil {
		t.Fatal("invalid storage silently fell back")
	}
}

func TestCommonKeyScopeCaseAndUnicodeBoundaries(t *testing.T) {
	left, _ := CommonKey(ResourceWorkbook, `Project\build\Book.xlsm`)
	right, _ := CommonKey(ResourceWorkbook, "project/build/book.xlsm")
	if left != right {
		t.Fatal("Windows/WSL case or separator aliases differ")
	}
	source, _ := CommonKey(ResourceSourceTree, "project/build/book.xlsm")
	if source == left {
		t.Fatal("resource scopes conflated")
	}
	if _, err := CommonKey(ResourceWorkbook, "資料/Book.xlsm"); err != nil {
		t.Fatal(err)
	}
	if _, err := CommonKey(ResourceWorkbook, "Ä.xlsm"); err == nil {
		t.Fatal("unverified Unicode case alias accepted")
	}
}

func TestCommonMountVerificationNeverAssumesMapping(t *testing.T) {
	local := "1 0 8:1 / / rw - ext4 /dev/root rw\n"
	drive := "2 1 0:1 / /mnt/c rw - 9p C:\\134 rw,aname=drvfs;path=C:\\;uid=1000\n"
	root, key, err := commonLinuxLocation("/mnt/c/project/Book.xlsm", []byte(local+drive), ResourceWorkbook)
	want, _ := CommonKey(ResourceWorkbook, "project/Book.xlsm")
	if err != nil || root != filepath.Join("/mnt/c", commonNamespace) || key != want {
		t.Fatalf("verified mount: %s %s %v", root, key, err)
	}
	for _, fixture := range []string{
		"2 1 0:1 / /custom rw - 9p C:\\134 rw,aname=drvfs\n",
		"2 1 0:1 / /custom rw - cifs //server/share rw\n",
		"2 1 0:1 / /custom rw - 9p unknown rw\n",
	} {
		if _, _, err := commonLinuxLocation("/custom/Book.xlsm", []byte(local+fixture), ResourceWorkbook); err == nil {
			t.Fatalf("unverified mapping admitted: %s", fixture)
		}
	}
	if root, _, err := commonLinuxLocation("/home/dev/Book.xlsm", []byte(local+drive), ResourceWorkbook); root != "" || err != nil {
		t.Fatalf("local Linux depended on Windows: %s, %v", root, err)
	}
}
