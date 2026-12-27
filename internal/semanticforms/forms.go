// Package semanticforms prepares positive control facts from the configured
// canonical source producer. It performs no host or reference-profile discovery.
package semanticforms

import (
	"strings"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/sourceinventory"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
)

// Controls prepares request-owned positives. Complete describes syntax only;
// it is never an exhaustive implicit member or external namespace assertion.
func Controls(root string, cfg config.Config, path, source, kind string, read func(string) ([]byte, error)) userforms.Form {
	if !strings.EqualFold(kind, "form") {
		return userforms.Form{}
	}
	for _, line := range strings.Split(source, "\n") {
		if strings.HasPrefix(strings.TrimSpace(line), "#") {
			return userforms.Form{}
		}
	}
	parsed, err := ast.ParseDocument(path, []byte(source))
	if err != nil {
		return userforms.Form{}
	}
	defer parsed.Close()
	complete := false
	_ = parsed.Read(func(view ast.ParsedView) error {
		complete = !view.HasError && !view.HasMissing
		return nil
	})
	if !complete {
		return userforms.Form{}
	}
	form := sourceinventory.FormControlProjection(root, cfg, path, source, read)
	count := 0
	for _, line := range strings.Split(source, "\n") {
		left, right, assigned := strings.Cut(line, "=")
		if assigned && strings.EqualFold(strings.TrimSpace(left), "Attribute VB_Name") {
			count++
			if count > 1 || !strings.EqualFold(strings.TrimSpace(right), `"`+form.Name+`"`) {
				return userforms.Form{}
			}
		}
	}
	return form
}
