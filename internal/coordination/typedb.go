package coordination

import (
	"context"
	"fmt"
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
	canonical, err = resolveNearestExistingAncestor(canonical)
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

func AcquireTypeDB(ctx context.Context, path string, wait bool) (*CommonLease, error) {
	_, namespace, key, err := TypeDBLocation(path)
	if err != nil {
		return nil, err
	}
	return AcquireCommon(ctx, namespace, key, false, wait)
}
