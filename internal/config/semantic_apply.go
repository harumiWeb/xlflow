package config

import (
	"bytes"
	"fmt"
	"reflect"
	"regexp"
	"strings"

	"github.com/BurntSushi/toml"
)

var semanticTableHeader = regexp.MustCompile(`^\[[ \t]*semantic[ \t]*\]$|^\[\[[ \t]*semantic[ \t]*\.[ \t]*references[ \t]*\]\]$`)

// RenderSemanticReferences produces reviewable TOML with the existing schema.
func RenderSemanticReferences(cfg SemanticConfig) (string, error) {
	if err := cfg.Validate(); err != nil {
		return "", err
	}
	text := renderSemanticConfig(cfg)
	var check map[string]any
	if _, err := toml.Decode(text, &check); err != nil {
		return "", fmt.Errorf("reference identity cannot be rendered as TOML: %w", err)
	}
	return text, nil
}

// WithSemanticReferences preserves all unrelated authored bytes. Replacement
// supports standalone [semantic]/[[semantic.references]] tables. Alternate TOML
// spellings fail closed unless the parsed before/after nonsemantic maps match.
// The caller owns publication and must protect against concurrent config edits.
func WithSemanticReferences(original []byte, cfg SemanticConfig, replace bool) ([]byte, error) {
	text, err := RenderSemanticReferences(cfg)
	if err != nil {
		return nil, err
	}
	var before map[string]any
	if _, err := toml.Decode(string(original), &before); err != nil {
		return nil, err
	}
	if _, exists := before["semantic"]; exists && !replace {
		return nil, fmt.Errorf("authored semantic settings exist; review the preview and use --replace-semantic explicitly")
	}
	var kept bytes.Buffer
	// A trailing comment run can document the next nonsemantic table.
	var pending bytes.Buffer
	skipping := false
	for _, line := range strings.SplitAfter(string(original), "\n") {
		header := strings.TrimSpace(strings.SplitN(line, "#", 2)[0])
		if strings.HasPrefix(header, "[") {
			semantic := semanticTableHeader.MatchString(header)
			if skipping && !semantic {
				kept.Write(pending.Bytes())
			}
			pending.Reset()
			skipping = semantic
		}
		if skipping {
			trimmed := strings.TrimSpace(line)
			if trimmed == "" || strings.HasPrefix(trimmed, "#") {
				pending.WriteString(line)
			} else {
				pending.Reset()
			}
		} else {
			kept.WriteString(line)
		}
	}
	kept.Write(pending.Bytes())
	newline := "\n"
	if bytes.Contains(original, []byte("\r\n")) {
		newline = "\r\n"
	}
	kept.WriteString(newline)
	kept.WriteString(strings.ReplaceAll(text, "\n", newline))
	result := kept.Bytes()
	var after map[string]any
	if _, err := toml.Decode(string(result), &after); err != nil {
		return nil, fmt.Errorf("cannot safely update semantic table: %w", err)
	}
	var wanted map[string]any
	if _, err := toml.Decode(text, &wanted); err != nil {
		return nil, err
	}
	if !reflect.DeepEqual(after["semantic"], wanted["semantic"]) {
		return nil, fmt.Errorf("unsupported semantic table layout; edit the reviewed TOML manually")
	}
	delete(before, "semantic")
	delete(after, "semantic")
	if !reflect.DeepEqual(before, after) {
		return nil, fmt.Errorf("semantic update would change unrelated authored settings; edit the reviewed TOML manually")
	}
	return result, nil
}
