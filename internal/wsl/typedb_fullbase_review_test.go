package wsl

import (
	"context"
	"strings"
	"testing"
)

func TestCaptureDestinationTranslationForBothCommandsAndFlagForms(t *testing.T) {
	for _, command := range []string{"init", "refresh"} {
		for _, args := range [][]string{{"--dir=/mnt/c/meta"}, {"--dir", "/mnt/c/meta"}} {
			input := append([]string{"type", "db", command, "--reference-workbook=/mnt/c/input.xlsm"}, args...)
			got, err := TranslateArgsWith(context.Background(), input, func(_ context.Context, path string) (string, error) {
				return `C:\` + strings.TrimPrefix(path, "/mnt/c/"), nil
			})
			if err != nil {
				t.Fatal(err)
			}
			for _, value := range got {
				if strings.Contains(value, "/mnt/c/") {
					t.Errorf("untranslated capture path: %v", got)
				}
			}
		}
	}
}
