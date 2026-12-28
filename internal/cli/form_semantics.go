package cli

import (
	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/lint"
	"github.com/harumiWeb/xlflow/internal/semanticforms"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
)

func (a *app) linter(cfg config.Config, filter func(string) bool) lint.Linter {
	return lint.Linter{RootDir: a.cwd, Config: cfg, PathFilter: filter,
		FormControls: func(path, source, kind string) userforms.Form {
			return semanticforms.Controls(a.cwd, cfg, path, source, kind, nil)
		},
	}
}
