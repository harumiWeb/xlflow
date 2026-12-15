package project

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/analyze"
	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/lint"
)

func TestNewPlainScaffold(t *testing.T) {
	t.Setenv("XLFLOW_TYPE_DB_DIR", t.TempDir())
	for _, name := range []string{"Book", "Addin.xlam", "Binary.xlsb"} {
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			_, err := NewWithOptions(dir, name, func(path string) error { return os.WriteFile(path, nil, 0o644) }, NewOptions{Plain: true})
			if err != nil {
				t.Fatal(err)
			}
			for _, path := range []string{"src/modules/Tests", "src/classes", "src/forms", "src/workbook", "build", ".xlflow", ".gitignore"} {
				if _, err := os.Stat(filepath.Join(dir, path)); err != nil {
					t.Fatal(err)
				}
			}
			var sources []string
			if err := filepath.WalkDir(filepath.Join(dir, "src"), func(path string, d os.DirEntry, err error) error {
				if err != nil {
					return err
				}
				if d.IsDir() {
					return nil
				}
				body, err := os.ReadFile(path)
				if err != nil {
					return err
				}
				if strings.Contains(string(body), "Xlflow") {
					t.Errorf("helper reference in %s", path)
				}
				sources = append(sources, filepath.Base(path))
				return nil
			}); err != nil {
				t.Fatal(err)
			}
			if len(sources) != 3 {
				t.Fatalf("unexpected sources: %v", sources)
			}
			cfg, err := config.Load(dir)
			if err != nil {
				t.Fatal(err)
			}
			if cfg.Project.Entry != "Main.Run" || len(cfg.Build.Exclude) != 1 {
				t.Fatalf("config: %+v", cfg)
			}
			body, err := os.ReadFile(filepath.Join(dir, config.FileName))
			if err != nil {
				t.Fatal(err)
			}
			if strings.Contains(string(body), "plain =") || strings.Contains(string(body), "XlflowAssert.bas") {
				t.Fatalf("unexpected persisted policy: %s", body)
			}
			linted, err := (lint.Linter{RootDir: dir, Config: cfg}).RunResult()
			if err != nil || len(linted.Issues) != 0 || len(linted.Warnings) != 0 {
				t.Fatalf("lint: %+v %v", linted, err)
			}
			analyzed, err := (analyze.Analyzer{RootDir: dir, Config: cfg}).RunResult()
			if err != nil || len(analyzed.Findings) != 0 {
				t.Fatalf("analysis: %+v %v", analyzed, err)
			}
			for _, warning := range analyzed.Warnings {
				if warning["code"] != "type_db_load_warning" {
					t.Fatalf("unexpected analysis warning: %+v", warning)
				}
			}
			installed, err := InstallHelperModules(dir, cfg.Src)
			if err != nil || len(installed.Created) != 4 {
				t.Fatalf("explicit install: %+v %v", installed, err)
			}
		})
	}
}
