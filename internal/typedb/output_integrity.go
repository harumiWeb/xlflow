package typedb

import (
	"crypto/sha256"
	"encoding/hex"
	"fmt"
	"strings"
)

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
