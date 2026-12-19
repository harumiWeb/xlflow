package coordination

import (
	"context"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
)

// TypeDBLocation returns the existing common-protocol namespace/key outside the
// destination. Strict canonicalization has no lexical fallback on failed probes.
func TypeDBLocation(path string) (canonical, namespace, key string, err error) {
	canonical, err = filepath.Abs(path)
	if err != nil {
		return
	}
	canonical = normalizePlatformPath(canonical)
	if runtime.GOOS == "windows" {
		volume := filepath.VolumeName(canonical)
		if len(volume) != 2 || volume[1] != ':' {
			return "", "", "", fmt.Errorf("TypeDB common coordination requires a local drive; UNC aliases are unsupported")
		}
		if err = validateCommonVolume(volume + `\`); err != nil {
			return "", "", "", err
		}
	}
	canonical, err = resolveTypeDBAncestor(canonical, resolvePlatformPath)
	if err != nil {
		return
	}
	canonical = normalizePlatformPath(filepath.Clean(canonical))
	scope := ResourceTypeDBDirectory
	namespace, key, err = commonLocation(ResourceIdentity{CanonicalPath: canonical}, scope)
	if err != nil {
		return
	}
	if namespace == "" {
		namespace = filepath.Join(filepath.Dir(canonical), ".xlflow-typedb-coordination-v1")
		key, err = CommonKey(scope, strings.TrimLeft(filepath.ToSlash(canonical), "/"))
	}
	if filepath.Clean(namespace) == filepath.Clean(canonical) {
		err = fmt.Errorf("coordination marker cannot be inside TypeDB destination")
	}
	return
}

func resolveTypeDBAncestor(path string, resolve func(string) (string, error)) (string, error) {
	candidate := path
	var tail []string
	for {
		resolved, err := resolve(candidate)
		if err == nil {
			if len(tail) > 0 {
				info, e := os.Stat(resolved)
				if e != nil {
					return "", e
				}
				if !info.IsDir() {
					return "", fmt.Errorf("TypeDB ancestor is not a directory: %s", resolved)
				}
			}
			for i := len(tail) - 1; i >= 0; i-- {
				resolved = filepath.Join(resolved, tail[i])
			}
			return resolved, nil
		}
		if !errors.Is(err, os.ErrNotExist) {
			return "", err
		}
		parent := filepath.Dir(candidate)
		if parent == candidate {
			return "", err
		}
		tail = append(tail, filepath.Base(candidate))
		candidate = parent
	}
}

func AcquireTypeDB(ctx context.Context, path string, wait bool) (*CommonLease, error) {
	_, namespace, key, err := TypeDBLocation(path)
	if err != nil {
		return nil, err
	}
	return AcquireCommon(ctx, namespace, key, false, wait)
}
