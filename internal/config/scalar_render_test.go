package config

import (
	"bytes"
	"testing"
)

func TestWithSidecarCodeSourceFormatting(t *testing.T) {
	for _, tt := range []struct{ name, before, after string }{
		{"crlf", "# authored\r\n[userform]\r\ncode_source = \"frm\"\r\n[keep]\r\nzero = 0\r\n", "# authored\r\n[userform]\r\ncode_source = \"sidecar\"\r\n[keep]\r\nzero = 0\r\n"},
		{"missing-key", "[userform]\nvalue = false", "[userform]\nvalue = false\ncode_source = \"sidecar\""},
		{"missing-table", "# head\n[keep]\nzero=0\n", "# head\n[keep]\nzero=0\n\n[userform]\ncode_source = \"sidecar\"\n"},
		{"quoted-key", "[ userform ] # table\n\"code_source\" = \"frm\" # old\n[keep]\nempty = \"\"\n", "[ userform ] # table\ncode_source = \"sidecar\"\n[keep]\nempty = \"\"\n"},
		{"empty-preserves-existing-format", "", "\n[userform]\ncode_source = \"sidecar\"\n"},
	} {
		t.Run(tt.name, func(t *testing.T) {
			before := []byte(tt.before)
			copyBefore := bytes.Clone(before)
			got := WithSidecarCodeSource(before)
			if !bytes.Equal(got, []byte(tt.after)) || !bytes.Equal(before, copyBefore) {
				t.Fatalf("format/input changed: %q", got)
			}
		})
	}
}
