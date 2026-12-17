package coordination

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"sync"
	"sync/atomic"
	"testing"
	"time"
)

func TestCommonRecoveryActionsKeepQuarantineDuringManualProcessShutdown(t *testing.T) {
	state := RecoveryState{Required: true, CommonMarker: "owned-writer.json", Metadata: &RecoveryMetadata{ExcelPID: 12345}}
	actions := strings.Join(RecoveryActions(state), "\n")
	if !strings.Contains(actions, "manually stop") || !strings.Contains(actions, state.CommonMarker) || strings.Contains(actions, "process cleanup") {
		t.Fatalf("unsafe recovery instruction: %s", actions)
	}
}

func TestCommonRecoveryDistinguishesTemporaryInspectionFromRetainedQuarantine(t *testing.T) {
	if runtime.GOOS != "windows" {
		t.Skip("Windows shared namespace")
	}
	m, err := NewDefaultManager()
	if err != nil {
		t.Fatal(err)
	}
	id, err := NewWorkbookIdentity(t.TempDir(), "Book.xlsm")
	if err != nil {
		t.Fatal(err)
	}
	lease, err := m.Acquire(t.Context(), AcquireRequest{Identity: id, Command: "run", OperationKind: OperationExecute, ResourceScope: ResourceWorkbook})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = os.Remove(lease.CommonMarker()); _ = os.Remove(m.recoveryPath(id)) })
	if _, err := lease.PublishRecovery(RecoveryPublication{Reason: "test uncertain", Operation: "run"}); err != nil {
		t.Fatal(err)
	}
	state, err := lease.RecoveryState()
	if err != nil || state.CommonMarker != "" {
		t.Fatalf("temporary marker treated as retained: %+v %v", state, err)
	}
	lease.RetainCommon()
	if err := lease.Release(); err != nil {
		t.Fatal(err)
	}
	state, err = m.readRecovery(id)
	if err != nil || state.CommonMarker != lease.CommonMarker() {
		t.Fatalf("retained marker missing: %+v %v", state, err)
	}
}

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

func TestCommonWriterProbeDoesNotCreateWriteOrBypassExistingNames(t *testing.T) {
	marker := filepath.Join(t.TempDir(), "writer.json")
	if err := probeCommonWriter(marker); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Lstat(marker); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("probe created a marker: %v", err)
	}
	before := "existing quarantine"
	if err := os.WriteFile(marker, []byte(before), 0600); err != nil {
		t.Fatal(err)
	}
	if err := probeCommonWriter(marker); !errors.Is(err, ErrWorkbookBusy) {
		t.Fatalf("existing writer admitted: %v", err)
	}
	after, err := os.ReadFile(marker)
	if err != nil || string(after) != before {
		t.Fatalf("probe changed writer: %q %v", after, err)
	}
	if err := os.Remove(marker); err != nil {
		t.Fatal(err)
	}
	if err := os.Mkdir(marker, 0700); err != nil {
		t.Fatal(err)
	}
	if err := probeCommonWriter(marker); !errors.Is(err, ErrWorkbookBusy) {
		t.Fatalf("directory quarantine bypassed: %v", err)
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

func TestCommonIncompleteMarkersRequireExactOfflineCleanup(t *testing.T) {
	for _, reader := range []bool{false, true} {
		for _, body := range []string{"", `{"key":`} {
			t.Run(fmt.Sprintf("reader=%t/body=%q", reader, body), func(t *testing.T) {
				root := t.TempDir()
				key, _ := CommonKey(ResourceWorkbook, "Book.xlsm")
				readers := filepath.Join(root, key, "readers")
				if err := os.MkdirAll(readers, 0o700); err != nil {
					t.Fatal(err)
				}
				marker := filepath.Join(root, key, "writer.json")
				if reader {
					marker = filepath.Join(readers, "interrupted-owner.json")
				}
				// Inject the durable state of a crash before JSON publication.
				if err := os.WriteFile(marker, []byte(body), 0o600); err != nil {
					t.Fatal(err)
				}
				_, err := AcquireCommon(t.Context(), root, key, false, false)
				var busy *CommonBusyError
				if !errors.As(err, &busy) {
					t.Fatalf("incomplete marker bypassed: %v", err)
				}
				want := marker
				if reader {
					want = readers
				}
				if busy.Marker != want {
					t.Fatalf("diagnostic path %q, want %q", busy.Marker, want)
				}
				if got, err := os.ReadFile(marker); err != nil || string(got) != body {
					t.Fatalf("incomplete evidence changed: %q %v", got, err)
				}
				otherKey, _ := CommonKey(ResourceWorkbook, "Other.xlsm")
				other, err := AcquireCommon(t.Context(), root, otherKey, false, false)
				if err != nil {
					t.Fatal(err)
				}
				t.Cleanup(func() {
					if err := other.Release(); err != nil {
						t.Error(err)
					}
				})
				// All writers for key are stopped; remove only the known injected orphan.
				if err := os.Remove(marker); err != nil {
					t.Fatal(err)
				}
				next, err := AcquireCommon(t.Context(), root, key, false, false)
				if err != nil {
					t.Fatal(err)
				}
				t.Cleanup(func() {
					if err := next.Release(); err != nil {
						t.Error(err)
					}
				})
				if _, err := os.Stat(other.Marker); err != nil {
					t.Fatalf("unrelated owner lost: %v", err)
				}
				if _, err := os.Stat(readers); err != nil {
					t.Fatalf("reader namespace lost: %v", err)
				}
			})
		}
	}
}

func TestCommonOfflineRecoveryNeedsEverySourceAndAncestorKey(t *testing.T) {
	for _, excel := range []bool{false, true} {
		t.Run(fmt.Sprintf("excel=%t", excel), func(t *testing.T) {
			root := t.TempDir()
			var retained []*CommonLease
			paths := []string{"project/src/modules", "project/src/classes", "project/src", "project", ""}
			for index, path := range paths {
				key, err := CommonKey(ResourceSourceTree, path)
				if err != nil {
					t.Fatal(err)
				}
				lease, err := AcquireCommon(t.Context(), root, key, index >= 2, false)
				if err != nil {
					t.Fatal(err)
				}
				retained = append(retained, lease)
			}
			if excel {
				key, _ := CommonKey(ResourceWorkbook, "project/Book.xlsm")
				lease, err := AcquireCommon(t.Context(), root, key, false, false)
				if err != nil {
					t.Fatal(err)
				}
				retained = append(retained, lease)
			}
			// Model crash residue, or Excel quarantine retaining the entire lease set.
			for _, lease := range retained {
				lease.Retain()
				if err := lease.Release(); err != nil {
					t.Fatal(err)
				}
			}
			// Cleaning the first reported source/workbook conflict is insufficient.
			if err := os.Remove(retained[len(retained)-1].Marker); err != nil {
				t.Fatal(err)
			}
			for _, lease := range retained[:len(retained)-1] {
				if _, err := AcquireCommon(t.Context(), root, lease.Key, false, false); !errors.Is(err, ErrWorkbookBusy) {
					t.Fatalf("unreported root/ancestor no longer blocked: %s %v", lease.Marker, err)
				}
				if _, err := os.Stat(lease.Marker); err != nil {
					t.Fatalf("unreported evidence removed: %v", err)
				}
			}
			// Only known fixture owners are removed, with all affected operations stopped.
			for _, lease := range retained[:len(retained)-1] {
				if err := os.Remove(lease.Marker); err != nil {
					t.Fatal(err)
				}
			}
			for _, lease := range retained {
				next, err := AcquireCommon(t.Context(), root, lease.Key, false, false)
				if err != nil {
					t.Fatal(err)
				}
				if err := next.Release(); err != nil {
					t.Fatal(err)
				}
			}
		})
	}
}

func TestCommonCrashMarkerWithoutIndependentTokenRecord(t *testing.T) {
	const namespaceEnv = "XLFLOW_TEST_CRASH_MARKER_NAMESPACE"
	if namespace := os.Getenv(namespaceEnv); namespace != "" {
		key, err := CommonKey(ResourceWorkbook, "project/Book.xlsm")
		if err != nil {
			os.Exit(2)
		}
		if _, err := AcquireCommon(t.Context(), namespace, key, false, false); err != nil {
			os.Exit(3)
		}
		// Crash after full JSON publication, without release or exporting the token.
		os.Exit(23)
	}
	root := t.TempDir()
	key, err := CommonKey(ResourceWorkbook, "project/Book.xlsm")
	if err != nil {
		t.Fatal(err)
	}
	child := exec.CommandContext(t.Context(), os.Args[0], "-test.run=^TestCommonCrashMarkerWithoutIndependentTokenRecord$")
	child.Env = append(os.Environ(), namespaceEnv+"="+root)
	var exit *exec.ExitError
	if err := child.Run(); !errors.As(err, &exit) || exit.ExitCode() != 23 {
		t.Fatalf("controlled holder exit was not confirmed: %v", err)
	}
	marker := filepath.Join(root, key, "writer.json")
	body, err := os.ReadFile(marker)
	if err != nil {
		t.Fatal(err)
	}
	var owner commonOwner
	if err := json.Unmarshal(body, &owner); err != nil || owner.Key != key || owner.Token == "" {
		t.Fatalf("complete crash evidence missing: %+v %v", owner, err)
	}
	if _, err := AcquireCommon(t.Context(), root, key, false, false); !errors.Is(err, ErrWorkbookBusy) {
		t.Fatalf("crash marker was reclaimed automatically: %v", err)
	}
	// Independent evidence is the fixture's known resource, only participant and
	// confirmed process exit, not its stored PID or an independently copied token.
	if current, err := os.ReadFile(marker); err != nil || string(current) != string(body) {
		t.Fatalf("offline evidence changed: %q %v", current, err)
	}
	if err := os.Remove(marker); err != nil {
		t.Fatal(err)
	}
	next, err := AcquireCommon(t.Context(), root, key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	if err := next.Release(); err != nil {
		t.Fatal(err)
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
	for _, vector := range []struct {
		scope      ResourceScope
		path, want string
	}{
		{ResourceWorkbook, "project/build/book.xlsm", "3cf5a7045ce2ca7e4ff841d3450741e834a4211c5ba5357c2a59bc183d0adfa2"},
		{ResourceSourceTree, "資料/部品", "57203d7f6b9771fdbe77419f8fd4aca7649fd4e1ce0f2e41d50ffb8e70cec72a"},
	} {
		got, err := CommonKey(vector.scope, vector.path)
		if err != nil || got != vector.want {
			t.Fatalf("protocol vector %q: %s %v", vector.path, got, err)
		}
	}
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
		"2 1 0:1 /subtree /mnt/c rw - 9p C:\\134 rw,aname=drvfs\n",
		"2 1 0:1 / /custom rw - 9p C:\\134 rw,aname=drvfs\n",
		"2 1 0:1 / /custom rw - cifs //server/share rw\n",
		"2 1 0:1 / /custom rw - 9p unknown rw\n",
	} {
		path := "/custom/Book.xlsm"
		if strings.Contains(fixture, "/mnt/c") {
			path = "/mnt/c/Book.xlsm"
		}
		if _, _, err := commonLinuxLocation(path, []byte(local+fixture), ResourceWorkbook); err == nil {
			t.Fatalf("unverified mapping admitted: %s", fixture)
		}
	}
	if root, _, err := commonLinuxLocation("/home/dev/Book.xlsm", []byte(local+drive), ResourceWorkbook); root != "" || err != nil {
		t.Fatalf("local Linux depended on Windows: %s, %v", root, err)
	}
}

func TestCommonCleanupFailureStopsWaitingAndPreservesHolder(t *testing.T) {
	root := t.TempDir()
	key, _ := CommonKey(ResourceWorkbook, "Book.xlsm")
	writer, err := AcquireCommon(t.Context(), root, key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	defer func() { _ = writer.Release() }()
	remove := removeCommonMarker
	t.Cleanup(func() { removeCommonMarker = remove })
	var attempts int
	removeCommonMarker = func(path string) error { attempts++; return os.ErrPermission }
	ctx, cancel := context.WithTimeout(t.Context(), time.Second)
	defer cancel()
	_, err = AcquireCommon(ctx, root, key, true, true)
	var cleanup *CleanupError
	if !errors.As(err, &cleanup) || errors.Is(err, ErrWorkbookBusy) || attempts != 1 {
		t.Fatalf("retried cleanup failure: %v, attempts=%d", err, attempts)
	}
	if cleanup.Marker == writer.Marker {
		t.Fatal("cleanup targeted another owner")
	}
	if _, err := os.Stat(writer.Marker); err != nil {
		t.Fatal(err)
	}
	entries, err := os.ReadDir(filepath.Join(root, key, "readers"))
	if err != nil || len(entries) != 1 {
		t.Fatalf("orphan evidence: %v %v", entries, err)
	}
	removeCommonMarker = remove
}

func TestCommonReleaseFailureIsAvailableToResultRenderer(t *testing.T) {
	manager, err := NewManager(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	id, err := NewWorkbookIdentity(t.TempDir(), "Book.xlsm")
	if err != nil {
		t.Fatal(err)
	}
	lease, err := manager.Acquire(t.Context(), AcquireRequest{Identity: id, Command: "pack", OperationKind: OperationMutate, ResourceScope: ResourceWorkbook})
	if err != nil {
		t.Fatal(err)
	}
	key, _ := CommonKey(ResourceWorkbook, "Book.xlsm")
	lease.common, err = AcquireCommon(t.Context(), t.TempDir(), key, false, false)
	if err != nil {
		t.Fatal(err)
	}
	// A successor/foreign token must be retained, and its diagnostic must survive Release.
	if err := os.WriteFile(lease.common.Marker, []byte(`{"token":"foreign","key":"foreign"}`), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := lease.Release(); err == nil {
		t.Fatal("foreign marker cleanup succeeded")
	}
	warnings := manager.CleanupWarnings()
	if len(warnings) != 1 || warnings[0]["marker"] != lease.common.Marker || warnings[0]["code"] != "coordination_cleanup_failed" {
		t.Fatalf("warnings: %#v", warnings)
	}
	if len(manager.DrainCleanupWarnings()) != 1 || len(manager.DrainCleanupWarnings()) != 0 {
		t.Fatal("warning drain lost or repeated result")
	}
	if _, err := os.Stat(lease.common.Marker); err != nil {
		t.Fatal("foreign marker removed", err)
	}
}
