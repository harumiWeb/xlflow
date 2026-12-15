//go:build darwin

package sourceedit

import (
	"os"
	"strings"
)

// Darwin's standard root aliases are OS-managed links. Rewrite only these
// exact, verified aliases before the strict no-links walk, then retain the
// physical path for every subsequent identity check and publication. Never
// EvalSymlinks on the user-controlled remainder of the source path.
func platformCapturePath(path string) string {
	for _, alias := range []string{"/var", "/tmp", "/etc"} {
		if path != alias && !strings.HasPrefix(path, alias+"/") {
			continue
		}
		target, err := os.Readlink(alias)
		if err == nil && (target == "private"+alias || target == "/private"+alias) {
			return "/private" + path
		}
	}
	return path
}
