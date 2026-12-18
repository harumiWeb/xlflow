package typedb

import (
	"bytes"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"
)

var ErrCaptureInventoryUnavailable = errors.New("capture inventory unavailable")
var ErrCapturedSnapshotInvalid = errors.New("captured snapshot invalid or changed")

type ManifestInventory struct {
	Output string `json:"output"`
	SHA256 string `json:"sha256"`
}

// CapturedSnapshot owns its returned bytes and declarations. Inventory is read
// from the inventory payload, never inferred from manifest libraries.
type CapturedSnapshot struct {
	Generation    string
	InventoryJSON []byte
	Inventory     ReferenceInventory
	Metadata      LoadResult
}

func LoadCapturedSnapshot(dir string) (CapturedSnapshot, error) {
	return loadCapturedSnapshot(dir, os.ReadFile)
}

func loadCapturedSnapshot(dir string, read func(string) ([]byte, error)) (CapturedSnapshot, error) {
	invalid := func(reason string) (CapturedSnapshot, error) {
		return CapturedSnapshot{}, fmt.Errorf("%w: %s", ErrCapturedSnapshotInvalid, reason)
	}
	resolved, err := ResolveDir(dir)
	if err != nil {
		return invalid(err.Error())
	}
	manifestPath := ManifestPath(resolved)
	info, err := os.Lstat(manifestPath)
	if err != nil || !info.Mode().IsRegular() {
		return invalid("manifest is missing or not a regular file")
	}
	first, err := read(manifestPath)
	if err != nil {
		return invalid(err.Error())
	}
	var manifest Manifest
	if err = json.Unmarshal(first, &manifest); err != nil {
		return invalid(err.Error())
	}
	if len(manifestCompatibilityWarnings(manifest)) != 0 || manifest.CatalogRevision != 6 || manifest.Publication != "generation-v1" || !validGeneration(manifest.Generation) {
		return invalid("unsupported publication contract")
	}
	if manifest.ReferenceInventory == nil {
		return CapturedSnapshot{}, ErrCaptureInventoryUnavailable
	}
	cached := map[string][]byte{manifestPath: first}
	readPayload := func(name, digest string) ([]byte, error) {
		if filepath.Base(name) != name || strings.ContainsAny(name, `/\`) || name == "." || !validDigest(digest) {
			return nil, fmt.Errorf("invalid payload path or digest")
		}
		path := filepath.Join(resolved, name)
		if _, duplicate := cached[path]; duplicate {
			return nil, fmt.Errorf("duplicate payload path")
		}
		info, e := os.Lstat(path)
		if e != nil {
			return nil, e
		}
		if !info.Mode().IsRegular() {
			return nil, fmt.Errorf("payload is not a regular file")
		}
		body, e := read(path)
		if e != nil {
			return nil, e
		}
		sum := sha256.Sum256(body)
		if !strings.EqualFold(digest, hex.EncodeToString(sum[:])) {
			return nil, fmt.Errorf("payload digest mismatch")
		}
		cached[path] = body
		return body, nil
	}
	inv := manifest.ReferenceInventory
	if inv.Output != "reference-inventory."+manifest.Generation+".json" {
		return invalid("inventory generation mismatch")
	}
	body, err := readPayload(inv.Output, inv.SHA256)
	if err != nil {
		return invalid(err.Error())
	}
	inventory, err := parseCapturedInventory(body)
	if err != nil {
		return invalid(err.Error())
	}
	for _, entry := range manifest.Libraries {
		if !strings.HasSuffix(entry.Output, "."+manifest.Generation+".generated.json") || entry.NamespaceCoverage == nil {
			return invalid("output generation or digest missing")
		}
		if _, err = readPayload(entry.Output, entry.NamespaceCoverage.SHA256); err != nil {
			return invalid(err.Error())
		}
	}
	metadata, err := loadForProject(resolved, inventory, func(path string) ([]byte, error) {
		b, ok := cached[path]
		if !ok {
			return nil, os.ErrNotExist
		}
		return b, nil
	})
	if err != nil {
		return invalid(err.Error())
	}
	last, err := read(manifestPath)
	if err != nil || !bytes.Equal(first, last) {
		return invalid("manifest changed during snapshot loading")
	}
	return CapturedSnapshot{Generation: manifest.Generation, InventoryJSON: append([]byte(nil), body...), Inventory: inventory, Metadata: metadata}, nil
}

func validGeneration(value string) bool {
	return len(value) == 32 && value == strings.ToLower(value) && validHex(value)
}
func validDigest(value string) bool { return len(value) == 64 && validHex(value) }
func validHex(value string) bool    { _, err := hex.DecodeString(value); return err == nil }

func parseCapturedInventory(body []byte) (ReferenceInventory, error) {
	var raw struct {
		Complete   bool `json:"complete"`
		References []struct {
			Name        string `json:"name"`
			LibID       string `json:"libid"`
			Major       *int   `json:"major"`
			Minor       *int   `json:"minor"`
			LCID        *int   `json:"lcid"`
			Broken      bool   `json:"broken"`
			Unavailable bool   `json:"source_unavailable"`
		} `json:"references"`
	}
	if err := json.Unmarshal(body, &raw); err != nil {
		return ReferenceInventory{}, err
	}
	result := ReferenceInventory{Complete: raw.Complete}
	if raw.References == nil {
		result.Complete = false
	}
	for _, ref := range raw.References {
		if ref.Broken || ref.Unavailable || ref.Major == nil || ref.Minor == nil || ref.LCID == nil || *ref.Major <= 0 || *ref.Minor < 0 || *ref.LCID < 0 || strings.TrimSpace(ref.Name) == "" || !validReferenceGUID(ref.LibID) {
			result.Complete = false
			continue
		}
		result.References = append(result.References, Reference{Name: ref.Name, LibID: ref.LibID, Major: *ref.Major, Minor: *ref.Minor, LCID: *ref.LCID})
	}
	return result, nil
}

func validReferenceGUID(value string) bool {
	value = strings.TrimSpace(value)
	if len(value) == 38 && value[0] == '{' && value[37] == '}' {
		value = value[1:37]
	}
	return len(value) == 36 && value[8] == '-' && value[13] == '-' && value[18] == '-' && value[23] == '-' && len(strings.ReplaceAll(value, "-", "")) == 32 && validHex(strings.ReplaceAll(value, "-", ""))
}
