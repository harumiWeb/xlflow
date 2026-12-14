package coordination

import (
	"context"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"sync"
	"time"
	"unicode"
)

const commonNamespace = ".xlflow-coordination-v1"

// CommonLease supplements native OS leases on filesystems shared by Windows
// and WSL. Owner markers are persistent quarantine after an owner crashes.
// They must never be reclaimed using a PID or expiry time.
type CommonLease struct {
	Marker   string `json:"marker"`
	Token    string `json:"token"`
	Key      string `json:"key"`
	once     sync.Once
	err      error
	retained bool
}

type commonOwner struct {
	Token string `json:"token"`
	Key   string `json:"key"`
	Host  string `json:"host"`
	PID   int    `json:"pid"`
}

type CommonBusyError struct{ Marker string }

func (e *CommonBusyError) Error() string {
	return fmt.Sprintf("common resource is busy or quarantined: %s; after a crash, stop writers on both hosts and inspect this marker before offline recovery", e.Marker)
}
func (e *CommonBusyError) Unwrap() error { return ErrWorkbookBusy }

// CommonKey is the language-neutral key used by Go and the Windows bridge.
// Cased non-ASCII characters fail closed: runtime Unicode tables must not
// silently produce different keys for the same case-insensitive Windows name.
func CommonKey(scope ResourceScope, relative string) (string, error) {
	var folded strings.Builder
	for _, r := range strings.ReplaceAll(relative, `\`, "/") {
		if r > 127 && unicode.ToUpper(r) != unicode.ToLower(r) {
			return "", fmt.Errorf("common coordination does not support non-ASCII case aliases: %q", relative)
		}
		if r >= 'A' && r <= 'Z' {
			r += 'a' - 'A'
		}
		folded.WriteRune(r)
	}
	sum := sha256.Sum256([]byte("xlflow/common/v1\x00" + string(scope) + "\x00" + folded.String()))
	return hex.EncodeToString(sum[:]), nil
}

func commonLocation(identity ResourceIdentity, scope ResourceScope) (string, string, error) {
	canonical := identity.CanonicalPath
	if runtime.GOOS == "windows" {
		volume := filepath.VolumeName(canonical)
		if len(volume) != 2 || volume[1] != ':' {
			return "", "", fmt.Errorf("common coordination requires a local Windows drive path; UNC and WSL network aliases are unsupported: %s", canonical)
		}
		if err := validateCommonVolume(volume + `\`); err != nil {
			return "", "", err
		}
		key, err := CommonKey(scope, strings.TrimLeft(canonical[len(volume):], `/\`))
		return filepath.Join(volume+`\`, commonNamespace), key, err
	}
	if runtime.GOOS != "linux" {
		return "", "", nil
	}
	// Read only Linux mount metadata. Never invoke a Windows process or wslpath.
	body, err := os.ReadFile("/proc/self/mountinfo")
	if err != nil {
		return "", "", fmt.Errorf("verify common coordination mount: %w", err)
	}
	return commonLinuxLocation(canonical, body, scope)
}

func commonLinuxLocation(canonical string, body []byte, scope ResourceScope) (string, string, error) {
	var mount, mountRoot, source, filesystem, options string
	for _, line := range strings.Split(string(body), "\n") {
		parts := strings.SplitN(line, " - ", 2)
		if len(parts) != 2 {
			continue
		}
		before, after := strings.Fields(parts[0]), strings.Fields(parts[1])
		if len(before) < 5 || len(after) < 3 {
			continue
		}
		candidate := unescapeMountPath(before[4])
		if (canonical == candidate || strings.HasPrefix(canonical, strings.TrimSuffix(candidate, "/")+"/")) && len(candidate) > len(mount) {
			mount, source, filesystem, options = candidate, unescapeMountPath(after[1]), after[0], after[2]
			mountRoot = unescapeMountPath(before[3])
		}
	}
	switch filesystem {
	case "cifs", "smb3", "nfs", "nfs4":
		return "", "", fmt.Errorf("unverified shared filesystem for common coordination: %s", canonical)
	}
	if filesystem != "9p" && filesystem != "drvfs" {
		return "", "", nil
	}
	if filesystem == "9p" && !strings.Contains(options, "aname=drvfs") {
		return "", "", fmt.Errorf("unverified shared filesystem for common coordination: %s", canonical)
	}
	if mountRoot != "/" || len(mount) != len("/mnt/c") || !strings.HasPrefix(mount, "/mnt/") || mount[5] < 'a' || mount[5] > 'z' ||
		!strings.EqualFold(source, mount[5:]+`:\`) {
		return "", "", fmt.Errorf("common coordination requires a verified /mnt/<drive> root mount; unsupported alias: %s", canonical)
	}
	relative := strings.TrimPrefix(strings.TrimPrefix(canonical, mount), "/")
	key, err := CommonKey(scope, relative)
	return filepath.Join(mount, commonNamespace), key, err
}

func unescapeMountPath(value string) string {
	return strings.NewReplacer(`\040`, " ", `\011`, "\t", `\012`, "\n", `\134`, `\`).Replace(value)
}

// AcquireCommon uses create-new markers, not host-specific file locks. Empty
// namespaces mean a purely local filesystem with no cross-host mapping.
func AcquireCommon(ctx context.Context, namespace, key string, shared, wait bool) (*CommonLease, error) {
	if namespace == "" {
		return nil, nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if len(key) != 64 {
		return nil, errors.New("invalid common coordination key")
	}
	if _, err := hex.DecodeString(key); err != nil {
		return nil, err
	}
	for {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		lease, err := tryCommon(namespace, key, shared)
		if err == nil {
			return lease, nil
		}
		if !wait || !errors.Is(err, ErrWorkbookBusy) {
			return nil, err
		}
		if err := waitContext(ctx, 25*time.Millisecond); err != nil {
			return nil, err
		}
	}
}

func tryCommon(namespace, key string, shared bool) (*CommonLease, error) {
	root := filepath.Join(namespace, key)
	readers := filepath.Join(root, "readers")
	if err := os.MkdirAll(readers, 0o700); err != nil {
		return nil, fmt.Errorf("initialize common coordination (no host-only fallback): %w", err)
	}
	token, err := newGeneration()
	if err != nil {
		return nil, err
	}
	marker := filepath.Join(root, "writer.json")
	if shared {
		marker = filepath.Join(readers, token+".json")
	}
	file, err := os.OpenFile(marker, os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
	if errors.Is(err, os.ErrExist) {
		return nil, &CommonBusyError{Marker: marker}
	}
	if err != nil {
		return nil, err
	}
	lease := &CommonLease{Marker: marker, Token: token, Key: key}
	body, _ := json.Marshal(commonOwner{Token: token, Key: key, Host: runtime.GOOS, PID: os.Getpid()})
	_, writeErr := file.Write(body)
	closeErr := file.Close()
	if err := errors.Join(writeErr, closeErr); err != nil {
		// This process created the marker, and no successor can enter until
		// it is removed. Do not infer ownership from foreign or partial JSON.
		if cleanupErr := removeCommonMarker(marker); cleanupErr != nil {
			return nil, &CleanupError{Marker: marker, Cause: cleanupErr, During: err}
		}
		return nil, err
	}
	var checkErr error
	if shared {
		_, checkErr = os.Lstat(filepath.Join(root, "writer.json"))
		if checkErr == nil {
			checkErr = &CommonBusyError{Marker: filepath.Join(root, "writer.json")}
		} else if errors.Is(checkErr, os.ErrNotExist) {
			checkErr = nil
		}
	} else {
		var entries []os.DirEntry
		entries, checkErr = os.ReadDir(readers)
		if checkErr == nil && len(entries) != 0 {
			checkErr = &CommonBusyError{Marker: readers}
		}
	}
	if checkErr != nil {
		if cleanupErr := lease.Release(); cleanupErr != nil {
			return nil, &CleanupError{Marker: marker, Cause: cleanupErr, During: checkErr}
		}
		return nil, checkErr
	}
	return lease, nil
}

// Retain leaves the token as a common quarantine after uncertain Excel cleanup.
func (l *CommonLease) Retain() {
	if l != nil {
		l.retained = true
	}
}

func (l *CommonLease) Release() error {
	if l == nil {
		return nil
	}
	l.once.Do(func() {
		if l.retained {
			return
		}
		body, err := os.ReadFile(l.Marker)
		var owner commonOwner
		if err == nil {
			err = json.Unmarshal(body, &owner)
		}
		if err == nil && (owner.Token != l.Token || owner.Key != l.Key) {
			err = errors.New("common coordination ownership changed; refusing foreign-token cleanup")
		}
		if err == nil {
			err = removeCommonMarker(l.Marker)
		}
		if err != nil {
			l.err = &CleanupError{Marker: l.Marker, Cause: err}
		}
	})
	return l.err
}

var removeCommonMarker = os.Remove

func (l *Lease) CommonGrant() string {
	if l == nil || l.common == nil {
		return ""
	}
	body, _ := json.Marshal(l.common)
	return string(body)
}

func (l *Lease) CommonMarker() string {
	if l == nil || l.common == nil {
		return ""
	}
	return l.common.Marker
}

func (l *Lease) RetainCommon() {
	if l != nil {
		l.common.Retain()
	}
}

func (s *LeaseSet) CommonGrants() []json.RawMessage {
	var grants []json.RawMessage
	if s != nil {
		for _, lease := range s.leases {
			if grant := lease.CommonGrant(); grant != "" {
				grants = append(grants, json.RawMessage(grant))
			}
		}
	}
	return grants
}

func (s *LeaseSet) RetainCommon() {
	if s != nil {
		for _, lease := range s.leases {
			lease.RetainCommon()
		}
	}
}
