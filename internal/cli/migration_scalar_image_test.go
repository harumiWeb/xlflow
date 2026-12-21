package cli

import (
	"bytes"
	"errors"
	"io"
	"os"
	"path/filepath"
	"reflect"
	"testing"

	"github.com/BurntSushi/toml"
	"github.com/harumiWeb/xlflow/internal/config"
)

type migrationImageProbe struct {
	*os.File
	image   []byte
	writes  int
	stage   string
	fault   error
	foreign os.FileInfo
}

func (f *migrationImageProbe) Stat() (os.FileInfo, error) {
	if f.writes == 1 && f.stage == "identity" {
		return f.foreign, nil
	}
	info, err := f.File.Stat()
	if err == nil && f.writes == 1 && f.stage == "mode" {
		return changedScalarMode{info}, nil
	}
	return info, err
}

type changedScalarMode struct{ os.FileInfo }

func (i changedScalarMode) Mode() os.FileMode { return i.FileInfo.Mode() ^ 0200 }

func (f *migrationImageProbe) WriteAt(b []byte, off int64) (int, error) {
	f.writes++
	if f.writes != 1 {
		return f.File.WriteAt(b, off)
	}
	if f.stage == "partial-pad" || f.stage == "short-pad" {
		b = b[:len(b)-1]
	}
	n, err := f.File.WriteAt(b, off)
	if err != nil {
		return n, err
	}
	f.image, err = io.ReadAll(io.NewSectionReader(f.File, 0, 4096))
	if err != nil {
		return n, err
	}
	if f.stage == "unknown-pad" {
		if _, err = f.File.WriteAt([]byte("!"), int64(len(b)-1)); err != nil {
			return n, err
		}
	}
	if f.stage == "short-pad" {
		return n, nil
	}
	if f.stage == "invalid-count" {
		return len(b) + 1, f.fault
	}
	if f.stage != "" {
		return n, f.fault
	}
	return n, nil
}

func TestMigrationScalarCompleteImage(t *testing.T) {
	for _, suffix := range []string{"\n", "\r\n", ""} {
		for _, stage := range []string{"", "full-error", "partial-pad", "short-pad", "unknown-pad", "identity", "mode", "invalid-count"} {
			label := stage
			if label == "" {
				label = "success"
			}
			t.Run(map[string]string{"\n": "lf", "\r\n": "crlf", "": "unterminated"}[suffix]+"/"+label, func(t *testing.T) {
				root := t.TempDir()
				path := filepath.Join(root, config.FileName)
				nl := suffix
				if nl == "" {
					nl = "\n"
				}
				before := []byte("[userform]" + nl + "code_source = \"frm\" # long trailing comment on scalar" + nl + "[excel]" + nl + "path = \"retained-example.xlsm\"" + suffix)
				after := config.WithSidecarCodeSource(before)
				if len(after) >= len(before) {
					t.Fatal("expected shrink")
				}
				if err := os.WriteFile(path, before, 0600); err != nil {
					t.Fatal(err)
				}
				original, err := os.Stat(path)
				if err != nil {
					t.Fatal(err)
				}
				foreign, err := os.Stat(root)
				if err != nil {
					t.Fatal(err)
				}
				f := &migrationImageProbe{stage: stage, foreign: foreign, fault: errors.New("write fault")}
				err = switchMigrationConfigWithOpen(t.Context(), path, func(p string) (migrationConfigFile, error) {
					file, e := os.OpenFile(p, os.O_RDWR, 0)
					f.File = file
					return f, e
				})
				got, e := os.ReadFile(path)
				if e != nil {
					t.Fatal(e)
				}
				final, e := os.Stat(path)
				if e != nil || !os.SameFile(original, final) || final.Mode() != original.Mode() {
					t.Fatal("original identity or mode changed", e)
				}
				if stage != "partial-pad" && stage != "short-pad" {
					var decoded struct {
						Userform struct {
							Source string `toml:"code_source"`
						}
						Excel struct{ Path string }
					}
					_, e = toml.Decode(string(f.image), &decoded)
					t.Logf("before=%d after=%d observed=%q parse=%v", len(before), len(after), f.image, e)
					if e != nil || decoded.Userform.Source != "sidecar" || decoded.Excel.Path != "retained-example.xlsm" {
						t.Fatal("invalid intermediate image", e)
					}
					if !bytes.HasPrefix(f.image, after) || len(bytes.Trim(f.image[len(after):], " ")) != 0 {
						t.Fatal("unexpected suffix after complete write")
					}
					var fields map[string]map[string]any
					if _, e = toml.Decode(string(f.image), &fields); e != nil || !reflect.DeepEqual(fields, map[string]map[string]any{
						"userform": {"code_source": "sidecar"},
						"excel":    {"path": "retained-example.xlsm"},
					}) {
						t.Fatal("extra or changed TOML fields in completed image", e, fields)
					}
				}
				if stage == "" {
					if err != nil || !bytes.Equal(got, after) || f.writes != 1 {
						t.Fatal(err, f.writes)
					}
					return
				}
				if stage == "short-pad" {
					if !errors.Is(err, io.ErrShortWrite) {
						t.Fatal("short padding write lost", err)
					}
				} else if !errors.Is(err, f.fault) {
					t.Fatal("lost failure", err)
				}
				if stage == "partial-pad" || stage == "short-pad" || stage == "full-error" {
					if !bytes.Equal(got, before) || f.writes != 2 {
						t.Fatal("did not restore known image", err)
					}
				} else {
					if stage == "unknown-pad" {
						f.image[len(f.image)-1] = '!'
					}
					if !bytes.Equal(got, f.image) || f.writes != 1 {
						t.Fatal("overwrote unknown state", err)
					}
				}
			})
		}
	}
}
