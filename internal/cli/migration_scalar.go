package cli

import (
	"bytes"
	"context"
	"errors"
	"fmt"
	"io"
	"os"

	"github.com/BurntSushi/toml"

	"github.com/harumiWeb/xlflow/internal/config"
)

type migrationConfigFile interface {
	io.ReaderAt
	io.WriterAt
	Stat() (os.FileInfo, error)
	Truncate(int64) error
	Sync() error
	Close() error
}

func openMigrationConfigFile(path string) (migrationConfigFile, error) {
	return os.OpenFile(path, os.O_RDWR, 0)
}

// Check the existing switch prerequisite without creating, truncating or writing.
// The caller holds admission; opening now does not promise a later open succeeds.
func openMigrationConfig(path string, open func(string) (migrationConfigFile, error)) (migrationConfigFile, os.FileInfo, error) {
	info, err := os.Lstat(path)
	if err != nil {
		return nil, nil, err
	}
	if !info.Mode().IsRegular() {
		return nil, nil, errors.New("migration config must be a regular non-symlink file")
	}
	f, err := open(path)
	if err != nil {
		return nil, nil, err
	}
	current, statErr := f.Stat()
	entry, pathErr := os.Lstat(path)
	if statErr != nil || pathErr != nil || current.Mode() != info.Mode() || entry.Mode() != info.Mode() || !os.SameFile(info, current) || !os.SameFile(info, entry) {
		return nil, nil, errors.Join(errors.New("migration config identity or mode changed"), statErr, pathErr, f.Close())
	}
	return f, info, nil
}

func checkMigrationConfigPrerequisites(path string) error {
	f, _, err := openMigrationConfig(path, openMigrationConfigFile)
	if err != nil {
		return err
	}
	return f.Close()
}

func switchMigrationConfig(ctx context.Context, path string) error {
	return switchMigrationConfigWithOpen(ctx, path, openMigrationConfigFile)
}

type migrationConfigObservation uint8

const (
	migrationUnknown migrationConfigObservation = iota
	migrationOriginal
	migrationSidecar
)

type migrationConfigFailure struct {
	cause    error
	observed migrationConfigObservation
}

func (e *migrationConfigFailure) Error() string { return e.cause.Error() }
func (e *migrationConfigFailure) Unwrap() error { return e.cause }

// A read after recovery describes visible state, never durability or commit.
func observeMigrationConfig(path string, before, after, image []byte, pathMatches func() bool, same func(migrationConfigFile) bool) migrationConfigObservation {
	if !pathMatches() {
		return migrationUnknown
	}
	reader, e := os.Open(path)
	if e != nil {
		return migrationUnknown
	}
	if !same(reader) {
		_ = reader.Close()
		return migrationUnknown
	}
	body, e := io.ReadAll(io.NewSectionReader(reader, 0, int64(len(image))+1))
	verified := e == nil && same(reader)
	if reader.Close() != nil || !verified || !pathMatches() {
		return migrationUnknown
	}
	original := bytes.Equal(body, before)
	rendered := bytes.Equal(body, after) || bytes.Equal(body, image)
	if !original && !rendered {
		return migrationUnknown
	}
	cfg := config.Default()
	if _, e = toml.Decode(string(body), &cfg); e != nil {
		return migrationUnknown
	}
	if original && cfg.UserForm.CodeSource == "frm" {
		return migrationOriginal
	}
	if rendered && cfg.UserForm.CodeSource == "sidecar" {
		return migrationSidecar
	}
	return migrationUnknown
}

// Recovery never creates a pathname or overwrites an unverified generation.
// Admission belongs to the caller; successful close is the commit boundary.
func switchMigrationConfigWithOpen(ctx context.Context, path string, open func(string) (migrationConfigFile, error)) (result error) {
	f, info, err := openMigrationConfig(path, open)
	if err != nil {
		return err
	}
	pathMatches := func() bool {
		current, e := os.Lstat(path)
		return e == nil && current.Mode() == info.Mode() && os.SameFile(info, current)
	}
	same := func(f migrationConfigFile) bool {
		current, e := f.Stat()
		return e == nil && current.Mode() == info.Mode() && os.SameFile(info, current) && pathMatches()
	}
	finishUnchanged := func(cause error) error { return errors.Join(cause, f.Close()) }
	if !same(f) {
		return finishUnchanged(errors.New("migration config identity or mode changed"))
	}
	if info.Size() < 0 || info.Size() == int64(^uint64(0)>>1) {
		return finishUnchanged(errors.New("invalid migration config size"))
	}
	before, err := io.ReadAll(io.NewSectionReader(f, 0, info.Size()+1))
	if err != nil {
		return finishUnchanged(err)
	}
	if int64(len(before)) != info.Size() || !same(f) {
		return finishUnchanged(errors.New("migration config changed during read"))
	}
	after := config.WithSidecarCodeSource(before)
	// A completed write must not leave a stale TOML suffix before truncate.
	// The padding is part of the known write image, including on short writes.
	image := after
	if gap := len(before) - len(after); gap > 0 {
		image = append(image, bytes.Repeat([]byte{' '}, gap)...)
	}
	defer func() {
		if result != nil {
			result = &migrationConfigFailure{cause: result, observed: observeMigrationConfig(path, before, after, image, pathMatches, same)}
		}
	}()
	if err = ctx.Err(); err != nil {
		return finishUnchanged(err)
	}
	n, cause := f.WriteAt(image, 0)
	if n < 0 || n > len(image) {
		cause = errors.Join(cause, errors.New("invalid config write count"))
	}
	if cause == nil && n != len(image) {
		cause = io.ErrShortWrite
	}
	truncateAttempted := false
	if cause == nil {
		truncateAttempted = true
		cause = f.Truncate(int64(len(after)))
	}
	if cause == nil {
		cause = f.Sync()
	}
	limit := max(len(before), len(after))
	readImage := func() ([]byte, error) { return io.ReadAll(io.NewSectionReader(f, 0, int64(limit)+1)) }
	if cause == nil {
		current, e := readImage()
		if e != nil {
			cause = e
		} else if !same(f) || !bytes.Equal(current, after) {
			cause = errors.New("migration config changed after write")
		}
	}
	if cause == nil {
		cause = f.Close()
		if cause == nil {
			return nil
		}
		// Close may have closed the descriptor despite returning an error.
		if e := f.Close(); e != nil && !errors.Is(e, os.ErrClosed) {
			cause = errors.Join(cause, e)
		}
		if !pathMatches() {
			return errors.Join(cause, errors.New("config rollback refused: identity or mode changed"))
		}
		f, err = open(path)
		if err != nil {
			return errors.Join(cause, fmt.Errorf("config rollback failed: %w", err))
		}
	}
	rollback := func() error {
		if n < 0 || n > len(image) || !same(f) {
			return errors.New("config rollback refused: identity or mode changed")
		}
		current, e := readImage()
		if e != nil {
			return e
		}
		if bytes.Equal(current, before) {
			return nil
		}
		written := bytes.Clone(before)
		if n > len(written) {
			written = append(written, make([]byte, n-len(written))...)
		}
		copy(written, image[:n])
		if !bytes.Equal(current, written) && (!truncateAttempted || !bytes.Equal(current, after)) {
			return errors.New("config rollback refused: unknown contents")
		}
		count, e := f.WriteAt(before, 0)
		if e != nil {
			return e
		}
		if count != len(before) {
			return io.ErrShortWrite
		}
		if e = f.Truncate(int64(len(before))); e != nil {
			return e
		}
		if e = f.Sync(); e != nil {
			return e
		}
		current, e = readImage()
		if e != nil {
			return e
		}
		if !same(f) || !bytes.Equal(current, before) {
			return errors.New("config identity or contents changed during rollback")
		}
		return nil
	}
	if recovery := errors.Join(rollback(), f.Close()); recovery != nil {
		return errors.Join(cause, fmt.Errorf("config rollback failed: %w", recovery))
	}
	return cause
}
