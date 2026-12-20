package typedb

import (
	"crypto/sha256"
	"encoding/hex"
	"fmt"
	"path/filepath"
	"strings"
)

func runtimeOutputPath(dir, output string) string {
	return filepath.Join(dir, strings.TrimSpace(output))
}

// Selection and validation must agree on normalization. No selected manifest
// output may reach the decoder merely because its entry lookup found nothing.
func validateSelectedOutput(manifest Manifest, dir, path string, body []byte) error {
	matched := false
	for _, entry := range manifest.Libraries {
		if runtimeOutputPath(dir, entry.Output) == filepath.Clean(path) {
			matched = true
			if err := validateOutputDigest(manifest, entry, body); err != nil {
				return err
			}
		}
	}
	if !matched && len(manifest.Libraries) > 0 {
		return fmt.Errorf("selected output has no manifest binding: %s", path)
	}
	return nil // Missing-manifest legacy files have no supplied digest.
}

// Legacy outputs may lack digests. A generation commit always binds its bytes;
// any supplied digest, including on a legacy manifest, must be valid and match.
func validateOutputDigest(manifest Manifest, entry ManifestLibrary, body []byte) error {
	digest := ""
	if entry.NamespaceCoverage != nil {
		digest = entry.NamespaceCoverage.SHA256
	}
	if digest == "" {
		if manifest.Publication == "generation-v1" {
			return fmt.Errorf("generation output digest is missing: %s", entry.Output)
		}
		return nil
	}
	if !validDigest(digest) {
		return fmt.Errorf("output digest is invalid: %s", entry.Output)
	}
	sum := sha256.Sum256(body)
	if !strings.EqualFold(digest, hex.EncodeToString(sum[:])) {
		return fmt.Errorf("output digest does not match manifest: %s", entry.Output)
	}
	return nil
}
