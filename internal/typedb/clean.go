package typedb

import (
	"bytes"
	"context"
	"crypto/sha256"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/coordination"
)

var ErrGenerationChanged = errors.New("type_db_generation_changed")

func CleanContext(ctx context.Context, dir string) (cleaned string, err error) {
	return cleanWithLease(ctx, dir, func(path string) (func() error, error) {
		lease, e := coordination.AcquireTypeDB(ctx, path, false)
		if e != nil {
			return nil, e
		}
		return lease.Release, nil
	})
}

func cleanWithLease(ctx context.Context, dir string, acquire func(string) (func() error, error)) (cleaned string, err error) {
	if err = ctx.Err(); err != nil {
		return
	}
	resolved, e := ResolveDir(dir)
	if e != nil {
		return "", e
	}
	if unsafeCleanTarget(resolved) {
		return "", fmt.Errorf("refusing unsafe type DB clean target %q", resolved)
	}
	if e = validateCleanSelection(resolved); e != nil {
		return "", e
	}
	canonical, _, _, e := coordination.TypeDBLocation(resolved)
	if e != nil {
		return "", e
	}
	if unsafeCleanTarget(canonical) {
		return "", fmt.Errorf("refusing unsafe canonical type DB target")
	}
	before, e := cleanIdentity(canonical)
	if e != nil {
		return "", e
	}
	release, e := acquire(canonical)
	if e != nil {
		return "", e
	}
	defer func() {
		if e := release(); e != nil {
			err = errors.Join(err, fmt.Errorf("coordination cleanup requires offline recovery: %w", e))
		}
	}()
	if err = ctx.Err(); err != nil {
		return
	}
	if e = validateCleanSelection(resolved); e != nil {
		return "", e
	}
	after, e := cleanIdentity(canonical)
	if e != nil {
		return "", e
	}
	if !bytes.Equal(before, after) {
		return "", ErrGenerationChanged
	}
	if e = validateCleanTarget(canonical); e != nil {
		return "", e
	}
	if e = os.RemoveAll(canonical); e != nil {
		return "", e
	}
	return resolved, nil
}

// Canonical lease identity does not authorize recursively deleting a directory
// selected through a final symlink/junction. Windows junctions may be reported
// by Lstat as irregular, rather than ModeSymlink, so require a real directory.
func validateCleanSelection(dir string) error {
	info, err := os.Lstat(dir)
	if os.IsNotExist(err) {
		return nil
	}
	if err != nil {
		return err
	}
	if !info.IsDir() || info.Mode()&os.ModeSymlink != 0 {
		return fmt.Errorf("refusing final alias or nondirectory TypeDB clean target %q; select the canonical directory explicitly", dir)
	}
	return nil
}

func cleanIdentity(dir string) ([]byte, error) {
	entries, err := os.ReadDir(dir)
	if os.IsNotExist(err) {
		return []byte("missing"), nil
	}
	if err != nil {
		return nil, err
	}
	hash := sha256.New()
	hash.Write([]byte("directory\x00"))
	for _, entry := range entries {
		if !entry.Type().IsRegular() {
			return nil, fmt.Errorf("refusing nonregular TypeDB clean member %s", entry.Name())
		}
		hash.Write([]byte(entry.Name()))
		hash.Write([]byte{0})
		info, e := entry.Info()
		if e != nil {
			return nil, e
		}
		_, _ = fmt.Fprintf(hash, "%d/%d/%d\x00", info.Size(), info.ModTime().UnixNano(), info.Mode())
		// The immutable generation's manifest is its commit point. Payload bytes
		// are not an additional read-permission prerequisite for retirement.
		if entry.Name() == "manifest.json" {
			body, e := os.ReadFile(filepath.Join(dir, entry.Name()))
			if e != nil {
				return nil, e
			}
			digest := sha256.Sum256(body)
			hash.Write(digest[:])
		}
	}
	return hash.Sum(nil), nil
}

func ownedPublicationFile(name string) bool {
	if name == "reference-inventory.json" || strings.HasSuffix(strings.ToLower(name), ".generated.json") {
		return true
	}
	if strings.HasPrefix(name, "reference-inventory.") && strings.HasSuffix(name, ".json") {
		return validGeneration(strings.TrimSuffix(strings.TrimPrefix(name, "reference-inventory."), ".json"))
	}
	if strings.HasPrefix(name, ".manifest.") && strings.HasSuffix(name, ".tmp") {
		return validGeneration(strings.TrimSuffix(strings.TrimPrefix(name, ".manifest."), ".tmp"))
	}
	return false
}
