package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/typedb"
)

func TestTypeDBCaptureRequiresExplicitDestination(t *testing.T) {
	for _, name := range []string{"init", "refresh"} {
		t.Run(name, func(t *testing.T) {
			var output bytes.Buffer
			a := &app{json: true, stdout: &output, stderr: &bytes.Buffer{}}
			command := a.typeDBInitCommand()
			if name == "refresh" {
				command = a.typeDBRefreshCommand()
			}
			if err := command.Flags().Set("reference-workbook", "private.xlsm"); err != nil {
				t.Fatal(err)
			}
			if err := command.RunE(command, nil); err == nil || !strings.Contains(output.String(), "requires an explicit --dir") {
				t.Fatalf("capture did not reject before bridge: %v %s", err, output.String())
			}
		})
	}
}

func TestTypeDBInitFreshCacheExplainsSkippedCapture(t *testing.T) {
	dir := t.TempDir()
	if err := os.WriteFile(filepath.Join(dir, "existing.generated.json"), []byte(`{}`), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := typedb.WriteManifest(dir, typedb.Manifest{GeneratorVersion: "dev", Libraries: []typedb.ManifestLibrary{{Name: "Excel", Output: "existing.generated.json"}}}); err != nil {
		t.Fatal(err)
	}
	var output bytes.Buffer
	a := &app{json: true, stdout: &output, stderr: &bytes.Buffer{}}
	cmd := a.typeDBInitCommand()
	if err := cmd.Flags().Set("dir", dir); err != nil {
		t.Fatal(err)
	}
	if err := cmd.Flags().Set("reference-workbook", "not-opened.xlsm"); err != nil {
		t.Fatal(err)
	}
	if err := cmd.RunE(cmd, nil); err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(output.String(), "workbook capture skipped; use type db refresh --reference-workbook") {
		t.Fatal(output.String())
	}
}
