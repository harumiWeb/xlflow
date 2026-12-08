package project

import (
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"slices"
)

// PublishStagedScaffold installs a completed project scaffold without replacing
// existing source or workbook files. The caller holds a project-wide source
// tree lease so competing scaffolding operations cannot interleave.
func PublishStagedScaffold(cwd, stage string, scaffold InitResult, skillPath string) (err error) {
	target, err := os.OpenRoot(cwd)
	if err != nil {
		return err
	}
	defer func() { _ = target.Close() }()
	// Legacy helper aliases are protected even though staging does not create them.
	protected := slices.Concat(scaffold.protectedPaths, scaffold.Created, []string{skillPath})
	for _, path := range protected {
		if path == "" || path == ".gitignore" {
			continue
		}
		if err := checkScaffoldParents(target, filepath.Dir(path)); err != nil {
			return err
		}
		// Paths removed by the bootstrap pull are still protected by the
		// original scaffold collision rules.
		staged, _ := os.Lstat(filepath.Join(stage, path))
		existing, err := target.Lstat(path)
		if errors.Is(err, os.ErrNotExist) {
			continue
		}
		if err != nil {
			return err
		}
		if staged == nil || !staged.IsDir() || !existing.IsDir() || path == skillPath {
			return scaffoldCollision(path)
		}
	}

	var created []string
	defer func() {
		if err == nil {
			return
		}
		for i := len(created) - 1; i >= 0; i-- {
			if removeErr := target.Remove(created[i]); removeErr != nil && !errors.Is(removeErr, os.ErrNotExist) {
				err = errors.Join(err, fmt.Errorf("roll back %s: %w", created[i], removeErr))
			}
		}
	}()
	err = filepath.WalkDir(stage, func(path string, entry fs.DirEntry, walkErr error) error {
		if walkErr != nil {
			return walkErr
		}
		name, err := filepath.Rel(stage, path)
		if err != nil {
			return err
		}
		switch name {
		case ".", ".gitignore", scaffold.ConfigPath:
			return nil
		}
		if entry.IsDir() {
			if err := target.Mkdir(name, 0o755); err != nil {
				if errors.Is(err, os.ErrExist) {
					if existing, statErr := target.Lstat(name); statErr == nil && existing.IsDir() {
						return nil
					}
					return scaffoldCollision(name)
				}
				return err
			}
			created = append(created, name)
			return nil
		}
		return copyStagedScaffoldFile(target, stage, name, &created)
	})
	if err != nil {
		return err
	}
	if err := copyStagedScaffoldFile(target, stage, scaffold.ConfigPath, &created); err != nil {
		return err
	}

	// .gitignore is the only existing file scaffolding may augment. Publish it last
	// so an unsuccessful append cannot leave the scaffold half-installed.
	info, err := target.Lstat(".gitignore")
	if errors.Is(err, os.ErrNotExist) {
		return copyStagedScaffoldFile(target, stage, ".gitignore", &created)
	}
	if err != nil {
		return err
	}
	if !info.Mode().IsRegular() {
		return scaffoldCollision(".gitignore")
	}
	body, err := target.ReadFile(".gitignore")
	if err != nil {
		return err
	}
	if addition := gitignoreAddition(string(body)); addition != "" {
		file, err := target.OpenFile(".gitignore", os.O_WRONLY|os.O_APPEND, 0)
		if err != nil {
			return err
		}
		_, writeErr := file.WriteString(addition)
		return errors.Join(writeErr, file.Close())
	}
	return nil
}

func checkScaffoldParents(target *os.Root, path string) error {
	if path == "." {
		return nil
	}
	if err := checkScaffoldParents(target, filepath.Dir(path)); err != nil {
		return err
	}
	info, err := target.Lstat(path)
	if errors.Is(err, os.ErrNotExist) {
		return nil
	}
	if err != nil {
		return err
	}
	if !info.IsDir() {
		return scaffoldCollision(path)
	}
	return nil
}

func copyStagedScaffoldFile(target *os.Root, stage, name string, created *[]string) error {
	in, err := os.Open(filepath.Join(stage, name))
	if err != nil {
		return err
	}
	defer func() { _ = in.Close() }()
	out, err := target.OpenFile(name, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o644)
	if errors.Is(err, os.ErrExist) {
		return scaffoldCollision(name)
	}
	if err != nil {
		return err
	}
	*created = append(*created, name)
	_, copyErr := io.Copy(out, in)
	return errors.Join(copyErr, out.Close())
}

func scaffoldCollision(path string) error {
	return fmt.Errorf("%w: refusing to overwrite existing path %s", ErrScaffoldExists, path)
}
