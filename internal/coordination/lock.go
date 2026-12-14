package coordination

import (
	"context"
	"crypto/rand"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"sync"
	"time"
)

const (
	WorkbookBusyCode          = "workbook_busy"
	WorkbookBusyTimeoutCode   = "workbook_busy_timeout"
	WorkbookBusyCancelledCode = "workbook_busy_cancelled"
	SourceTreeBusyCode        = "source_tree_busy"
	ownerSchemaV1             = 1
	operationByte             = int64(0)
	publicationByte           = int64(1)
)

var (
	ErrWorkbookBusy   = errors.New(WorkbookBusyCode)
	ErrSourceTreeBusy = errors.New(SourceTreeBusyCode)
	validLockID       = regexp.MustCompile(`^[a-z0-9-]+$`)
	validGeneration   = regexp.MustCompile(`^[0-9a-f]{32}$`)
)

// OwnerMetadata describes the xlflow process that currently owns a resource
// lease. It is diagnostic only: the operating-system byte-range lock remains
// the authority for ownership.
type OwnerMetadata struct {
	SchemaVersion int           `json:"schema_version"`
	Generation    string        `json:"generation"`
	Workbook      string        `json:"workbook,omitempty"`
	ResourcePath  string        `json:"resource_path,omitempty"`
	PID           int           `json:"pid"`
	Command       CommandID     `json:"command"`
	OperationKind OperationKind `json:"operation_kind"`
	ResourceScope ResourceScope `json:"resource_scope"`
	StartedAt     time.Time     `json:"started_at"`
}

// AcquireRequest identifies the filesystem operation to coordinate. Wait=false
// performs one authoritative acquisition attempt. Wait=true retries until the
// context is canceled.
type AcquireRequest struct {
	Identity      WorkbookIdentity
	Command       CommandID
	OperationKind OperationKind
	ResourceScope ResourceScope
	Shared        bool
	Wait          bool
}

// BusyError reports authoritative lock contention. Owner may be nil when the
// owner crashed while publishing metadata or the metadata is unavailable.
type BusyError struct {
	CommonMarker  string
	Identity      WorkbookIdentity
	ResourceScope ResourceScope
	Owner         *OwnerMetadata
}

func (e *BusyError) Error() string {
	if e.CommonMarker != "" {
		return (&CommonBusyError{Marker: e.CommonMarker}).Error()
	}
	if e.ResourceScope == ResourceSourceTree {
		return fmt.Sprintf("%s: source tree %q is in use", SourceTreeBusyCode, e.Identity.CanonicalPath)
	}
	return fmt.Sprintf("%s: workbook %q is in use", WorkbookBusyCode, e.Identity.CanonicalPath)
}

func (e *BusyError) Unwrap() error {
	if e.ResourceScope == ResourceSourceTree {
		return ErrSourceTreeBusy
	}
	return ErrWorkbookBusy
}

func (e *BusyError) Code() string {
	if e.ResourceScope == ResourceSourceTree {
		return SourceTreeBusyCode
	}
	return WorkbookBusyCode
}

// ProbeResult is a point-in-time view of authoritative workbook ownership.
type ProbeResult struct {
	Busy  bool
	Owner *OwnerMetadata
}

// Manager owns the filesystem namespace used for OS lock handles and
// diagnostic ownership metadata.
type Manager struct {
	cleanupMu     sync.Mutex
	cleanupErrors []*CleanupError
	dir           string
	pollInterval  time.Duration
	common        bool
}

// NewManager creates a manager rooted at stateDir. A single shared directory
// must be used by all xlflow processes that need to coordinate.
func NewManager(stateDir string) (*Manager, error) {
	if stateDir == "" {
		return nil, fmt.Errorf("coordination state directory is required")
	}
	abs, err := filepath.Abs(stateDir)
	if err != nil {
		return nil, fmt.Errorf("resolve coordination state directory: %w", err)
	}
	if err := os.MkdirAll(abs, 0o700); err != nil {
		return nil, fmt.Errorf("create coordination state directory: %w", err)
	}
	return &Manager{dir: abs, pollInterval: 25 * time.Millisecond}, nil
}

// NewDefaultManager creates the per-user coordination manager.
func NewDefaultManager() (*Manager, error) {
	base, err := os.UserCacheDir()
	if err != nil {
		return nil, fmt.Errorf("locate user cache directory: %w", err)
	}
	manager, err := NewManager(filepath.Join(base, "xlflow", "coordination"))
	if err == nil {
		manager.common = true
	}
	return manager, err
}

// StateDir returns the shared state directory used by the manager.
func (m *Manager) StateDir() string { return m.dir }

// Acquire obtains the authoritative exclusive resource lease and publishes
// ownership metadata before returning it to the caller.
func (m *Manager) Acquire(ctx context.Context, req AcquireRequest) (*Lease, error) {
	if err := validateRequest(req); err != nil {
		return nil, err
	}
	var common *CommonLease
	if m.common {
		namespace, key, err := commonLocation(req.Identity, req.ResourceScope)
		if err != nil {
			return nil, err
		}
		common, err = AcquireCommon(ctx, namespace, key, req.Shared, req.Wait)
		m.recordCleanup(err)
		var busy *CommonBusyError
		if errors.As(err, &busy) {
			return nil, &BusyError{Identity: req.Identity, ResourceScope: req.ResourceScope, CommonMarker: busy.Marker}
		}
		if err != nil {
			return nil, err
		}
	}
	lease, err := m.acquireLocal(ctx, req)
	if err != nil {
		if cleanupErr := common.Release(); cleanupErr != nil {
			failure := &CleanupError{Marker: common.Marker, Cause: cleanupErr, During: err}
			m.recordCleanup(failure)
			return nil, failure
		}
		return nil, err
	}
	lease.common = common
	return lease, nil
}

func (m *Manager) acquireLocal(ctx context.Context, req AcquireRequest) (*Lease, error) {
	if err := validateRequest(req); err != nil {
		return nil, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}

	file, err := m.openLock(req.Identity)
	if err != nil {
		return nil, err
	}
	keepFile := false
	defer func() {
		if !keepFile {
			_ = file.Close()
		}
	}()
	if req.Shared {
		return m.acquireShared(ctx, file, req, &keepFile)
	}

	for {
		// Observe the operation byte before entering the publication handshake.
		// A free observation is released immediately; authoritative acquisition
		// is then repeated while holding the publication guard so readers can
		// never see a new owner paired with stale metadata.
		observedFree, observeErr := platformTryLock(file, operationByte, false)
		if observeErr != nil {
			return nil, fmt.Errorf("observe resource lock: %w", observeErr)
		}
		if observedFree {
			if err := platformUnlock(file, operationByte); err != nil {
				return nil, fmt.Errorf("release resource lock observation: %w", err)
			}
		}
		if req.Wait {
			if err := m.lockContext(ctx, file, publicationByte, false); err != nil {
				return nil, err
			}
		} else {
			guardAcquired, guardErr := platformTryLock(file, publicationByte, false)
			if guardErr != nil {
				return nil, fmt.Errorf("acquire metadata publication guard: %w", guardErr)
			}
			if !guardAcquired {
				return nil, &BusyError{Identity: req.Identity, ResourceScope: req.ResourceScope}
			}
		}

		acquired, lockErr := platformTryLock(file, operationByte, false)
		if lockErr != nil {
			_ = platformUnlock(file, publicationByte)
			return nil, fmt.Errorf("acquire resource lock: %w", lockErr)
		}
		if acquired {
			owner, metadataErr := newOwnerMetadata(req)
			if metadataErr == nil {
				metadataErr = m.writeOwner(req.Identity, owner)
			}
			guardErr := platformUnlock(file, publicationByte)
			if metadataErr != nil || guardErr != nil {
				_ = platformUnlock(file, operationByte)
				return nil, errors.Join(metadataErr, guardErr)
			}
			keepFile = true
			return &Lease{manager: m, file: file, identity: req.Identity, generation: owner.Generation}, nil
		}

		owner := m.readOwnerBestEffort(req.Identity)
		guardErr := platformUnlock(file, publicationByte)
		if guardErr != nil {
			return nil, fmt.Errorf("release metadata publication guard: %w", guardErr)
		}
		if !req.Wait {
			return nil, &BusyError{Identity: req.Identity, ResourceScope: req.ResourceScope, Owner: owner}
		}
		if err := waitContext(ctx, m.pollInterval); err != nil {
			return nil, err
		}
	}
}

func (m *Manager) acquireShared(ctx context.Context, file *os.File, req AcquireRequest, keepFile *bool) (*Lease, error) {
	for {
		acquired, err := platformTryLock(file, operationByte, true)
		if err != nil {
			return nil, fmt.Errorf("acquire shared resource lock: %w", err)
		}
		if acquired {
			*keepFile = true
			return &Lease{manager: m, file: file, identity: req.Identity, shared: true}, nil
		}
		if !req.Wait {
			return nil, &BusyError{Identity: req.Identity, ResourceScope: req.ResourceScope}
		}
		if err := waitContext(ctx, m.pollInterval); err != nil {
			return nil, err
		}
	}
}

// Probe reports whether identity is currently locked. Stale metadata is
// removed only after successfully acquiring the authoritative operation byte.
func (m *Manager) Probe(ctx context.Context, identity WorkbookIdentity) (ProbeResult, error) {
	if err := validateIdentity(identity); err != nil {
		return ProbeResult{}, err
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if m.common {
		namespace, key, err := commonLocation(identity, ResourceWorkbook)
		if err != nil {
			return ProbeResult{}, err
		}
		probe, err := AcquireCommon(ctx, namespace, key, false, false)
		if errors.Is(err, ErrWorkbookBusy) {
			return ProbeResult{Busy: true}, nil
		}
		if err != nil {
			return ProbeResult{}, err
		}
		if err := probe.Release(); err != nil {
			return ProbeResult{}, err
		}
	}
	if err := ctx.Err(); err != nil {
		return ProbeResult{}, err
	}
	file, err := m.openLock(identity)
	if err != nil {
		return ProbeResult{}, err
	}
	defer func() { _ = file.Close() }()

	if err := m.lockContext(ctx, file, publicationByte, false); err != nil {
		return ProbeResult{}, err
	}
	defer func() { _ = platformUnlock(file, publicationByte) }()

	acquired, err := platformTryLock(file, operationByte, false)
	if err != nil {
		return ProbeResult{}, fmt.Errorf("probe workbook lock: %w", err)
	}
	if !acquired {
		return ProbeResult{Busy: true, Owner: m.readOwnerBestEffort(identity)}, nil
	}
	defer func() { _ = platformUnlock(file, operationByte) }()
	_ = m.removeOwnerIfMatches(identity, "")
	return ProbeResult{}, nil
}

// ReadCurrentOwner returns ownership metadata only when the authoritative lock
// is currently held. Metadata left behind by a crashed process is not reported.
func (m *Manager) ReadCurrentOwner(ctx context.Context, identity WorkbookIdentity) (*OwnerMetadata, error) {
	result, err := m.Probe(ctx, identity)
	if err != nil {
		return nil, err
	}
	if !result.Busy {
		return nil, nil
	}
	return result.Owner, nil
}

// Lease is an acquired workbook operation lock. Release is idempotent.
type Lease struct {
	common     *CommonLease
	manager    *Manager
	file       *os.File
	identity   WorkbookIdentity
	generation string
	shared     bool
	once       sync.Once
	err        error
}

func (l *Lease) Identity() WorkbookIdentity { return l.identity }

type LeaseSet struct {
	leases map[string]*Lease
}

func NewLeaseSet(leases ...*Lease) *LeaseSet {
	set := &LeaseSet{leases: make(map[string]*Lease, len(leases))}
	for _, lease := range leases {
		set.Add(lease)
	}
	return set
}

func (s *LeaseSet) Add(lease *Lease) {
	if s == nil || lease == nil {
		return
	}
	if s.leases == nil {
		s.leases = map[string]*Lease{}
	}
	s.leases[lease.identity.LockID] = lease
}

func (s *LeaseSet) Lease(identity WorkbookIdentity) *Lease {
	if s == nil {
		return nil
	}
	return s.leases[identity.LockID]
}

func (l *Lease) Release() error {
	if l == nil {
		return nil
	}
	l.once.Do(func() {
		l.err = errors.Join(l.release(), l.common.Release())
		l.manager.recordCleanup(l.err)
	})
	return l.err
}

func (l *Lease) release() error {
	if l.shared {
		return errors.Join(platformUnlock(l.file, operationByte), l.file.Close())
	}
	ctx, cancel := context.WithTimeout(context.Background(), 5*time.Second)
	defer cancel()
	guardErr := l.manager.lockContext(ctx, l.file, publicationByte, false)
	if guardErr != nil {
		unlockErr := platformUnlock(l.file, operationByte)
		closeErr := l.file.Close()
		return errors.Join(guardErr, unlockErr, closeErr)
	}
	// Metadata is diagnostic and may be stale after a crash. Failure to clean it
	// must not turn a successfully completed workbook operation into a failure;
	// the next acquisition atomically replaces it and Probe removes it when free.
	_ = l.manager.removeOwnerIfMatches(l.identity, l.generation)
	unlockErr := platformUnlock(l.file, operationByte)
	guardReleaseErr := platformUnlock(l.file, publicationByte)
	closeErr := l.file.Close()
	return errors.Join(unlockErr, guardReleaseErr, closeErr)
}

func validateRequest(req AcquireRequest) error {
	if err := validateIdentity(req.Identity); err != nil {
		return err
	}
	if req.Command == "" {
		return fmt.Errorf("coordination command is required")
	}
	if !req.OperationKind.Valid() {
		return fmt.Errorf("invalid operation kind %q", req.OperationKind)
	}
	if req.ResourceScope != ResourceWorkbook && req.ResourceScope != ResourceSourceTree {
		return fmt.Errorf("filesystem lock requires resource scope %q or %q, got %q", ResourceWorkbook, ResourceSourceTree, req.ResourceScope)
	}
	if req.Shared && req.ResourceScope != ResourceSourceTree {
		return fmt.Errorf("shared filesystem locks require resource scope %q", ResourceSourceTree)
	}
	return nil
}

func validateIdentity(identity WorkbookIdentity) error {
	if identity.CanonicalPath == "" {
		return fmt.Errorf("canonical resource path is required")
	}
	if identity.LockID == "" || !validLockID.MatchString(identity.LockID) {
		return fmt.Errorf("invalid resource lock ID %q", identity.LockID)
	}
	return nil
}

func (m *Manager) openLock(identity WorkbookIdentity) (*os.File, error) {
	path := filepath.Join(m.dir, identity.LockID+".lock")
	file, err := os.OpenFile(path, os.O_CREATE|os.O_RDWR, 0o600)
	if err != nil {
		return nil, fmt.Errorf("open resource lock file: %w", err)
	}
	return file, nil
}

func (m *Manager) lockContext(ctx context.Context, file *os.File, offset int64, shared bool) error {
	for {
		if err := ctx.Err(); err != nil {
			return err
		}
		acquired, err := platformTryLock(file, offset, shared)
		if err != nil {
			return err
		}
		if acquired {
			return nil
		}
		if err := waitContext(ctx, m.pollInterval); err != nil {
			return err
		}
	}
}

func waitContext(ctx context.Context, delay time.Duration) error {
	timer := time.NewTimer(delay)
	defer timer.Stop()
	select {
	case <-ctx.Done():
		return ctx.Err()
	case <-timer.C:
		return nil
	}
}

func newOwnerMetadata(req AcquireRequest) (*OwnerMetadata, error) {
	generation, err := newGeneration()
	if err != nil {
		return nil, err
	}
	owner := &OwnerMetadata{
		SchemaVersion: ownerSchemaV1,
		Generation:    generation,
		PID:           os.Getpid(),
		Command:       req.Command,
		OperationKind: req.OperationKind,
		ResourceScope: req.ResourceScope,
		StartedAt:     time.Now().UTC(),
	}
	if req.ResourceScope == ResourceSourceTree {
		owner.ResourcePath = req.Identity.CanonicalPath
	} else {
		owner.Workbook = req.Identity.CanonicalPath
	}
	return owner, nil
}

func (m *Manager) ownerPath(identity WorkbookIdentity) string {
	return filepath.Join(m.dir, identity.LockID+".owner.json")
}

func (m *Manager) writeOwner(identity WorkbookIdentity, owner *OwnerMetadata) error {
	return writeJSONAtomic(m.dir, m.ownerPath(identity), identity.LockID+".owner-", owner)
}

func newGeneration() (string, error) {
	var token [16]byte
	if _, err := io.ReadFull(rand.Reader, token[:]); err != nil {
		return "", fmt.Errorf("generate metadata token: %w", err)
	}
	return hex.EncodeToString(token[:]), nil
}

func (m *Manager) readOwnerBestEffort(identity WorkbookIdentity) *OwnerMetadata {
	data, err := os.ReadFile(m.ownerPath(identity))
	if err != nil {
		return nil
	}
	var owner OwnerMetadata
	if json.Unmarshal(data, &owner) != nil ||
		owner.SchemaVersion != ownerSchemaV1 ||
		!validGeneration.MatchString(owner.Generation) ||
		owner.PID <= 0 ||
		owner.Command == "" ||
		!owner.OperationKind.Valid() ||
		(owner.ResourceScope != ResourceWorkbook && owner.ResourceScope != ResourceSourceTree) ||
		owner.StartedAt.IsZero() {
		return nil
	}
	resourcePath := owner.Workbook
	if owner.ResourceScope == ResourceSourceTree {
		resourcePath = owner.ResourcePath
	}
	if !SamePath(resourcePath, identity.CanonicalPath) {
		return nil
	}
	return &owner
}

// removeOwnerIfMatches removes metadata for generation. An empty generation is
// used only after proving the operation byte is free and therefore removes any
// stale metadata.
func (m *Manager) removeOwnerIfMatches(identity WorkbookIdentity, generation string) error {
	if generation != "" {
		owner := m.readOwnerBestEffort(identity)
		if owner == nil || owner.Generation != generation {
			return nil
		}
	}
	err := os.Remove(m.ownerPath(identity))
	if err != nil && !errors.Is(err, os.ErrNotExist) {
		return fmt.Errorf("remove owner metadata: %w", err)
	}
	return nil
}
