package main

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"reflect"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"unicode/utf8"

	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
	"github.com/harumiWeb/xlflow/internal/semanticrefs"
)

const savedProfileMode = "bounded-canonical-selected-files-saved-incomplete"

var (
	savedDigest    = regexp.MustCompile(`^[0-9a-f]{64}$`)
	savedRevision  = regexp.MustCompile(`^[0-9a-f]{40}$`)
	savedProfileID = regexp.MustCompile(`^[A-Za-z0-9_-]{1,64}$`)
)

type savedFile struct {
	Path   string `json:"path"`
	SHA256 string `json:"sha256"`
}

type savedProfileManifest struct {
	SchemaVersion   int    `json:"schema_version"`
	ProfileID       string `json:"profile_id"`
	CohortRevision  string `json:"cohort_revision"`
	SelectionSHA256 string `json:"selection_sha256"`
	Cohort          struct {
		ProjectID         string      `json:"project_id"`
		Assertion         string      `json:"assertion"`
		SelectedDocuments []savedFile `json:"selected_documents"`
	} `json:"cohort"`
	Inventory struct {
		Path             string    `json:"path"`
		SHA256           string    `json:"sha256"`
		Origin           string    `json:"origin"`
		ProvenanceRecord savedFile `json:"provenance_record"`
	} `json:"inventory"`
}

type savedProvenance struct {
	SchemaVersion int `json:"schema_version"`
	Producer      struct {
		Name     string `json:"name"`
		Revision string `json:"revision"`
	} `json:"producer"`
	Fixture struct {
		Revision string `json:"revision"`
		SHA256   string `json:"sha256"`
	} `json:"fixture"`
	OwnershipAssertion string      `json:"ownership_assertion"`
	SourceRole         string      `json:"source_role"`
	LicenseEvidence    []savedFile `json:"license_evidence"`
	Modifications      string      `json:"modifications"`
}

// This is the entire public measurement descriptor. Raw reference strings,
// free-form provenance/warnings and local input paths never enter it.
type savedProfileEvidence struct {
	SchemaVersion           int               `json:"schema_version"`
	Name                    string            `json:"name"`
	ProjectID               string            `json:"project_id"`
	Role                    string            `json:"role"`
	Origin                  string            `json:"origin"`
	CohortRevision          string            `json:"cohort_revision"`
	ManifestSHA256          string            `json:"manifest_sha256"`
	InventorySHA256         string            `json:"inventory_sha256"`
	ProvenanceSHA256        string            `json:"provenance_sha256"`
	LicenseSHA256           []string          `json:"license_sha256"`
	SelectionSHA256         string            `json:"selection_sha256"`
	SelectedSourceSHA256    map[string]string `json:"selected_source_sha256"`
	SelectedInventorySHA256 string            `json:"selected_inventory_sha256"`
	ReferenceListComplete   bool              `json:"reference_list_complete"`
	SelectedReferenceCount  int               `json:"selected_reference_count"`
	DecodedReferenceCount   int               `json:"decoded_reference_count"`
	ExcludedReferenceCount  int               `json:"excluded_reference_count"`
	HasSelectionWarnings    bool              `json:"has_selection_warnings"`
	IncompleteReasons       []string          `json:"incomplete_reasons"`
}

// Reject duplicate keys at every depth before decoding the typed schema.
func strictSavedJSON(data []byte, value any) error {
	if !utf8.Valid(data) {
		return fmt.Errorf("invalid UTF-8")
	}
	d := json.NewDecoder(bytes.NewReader(data))
	var visit func() error
	visit = func() error {
		t, err := d.Token()
		if err != nil {
			return err
		}
		if delim, ok := t.(json.Delim); ok {
			switch delim {
			case '{':
				keys := map[string]bool{}
				for d.More() {
					key, err := d.Token()
					if err != nil {
						return err
					}
					s, ok := key.(string)
					if !ok || keys[s] {
						return fmt.Errorf("duplicate JSON field")
					}
					keys[s] = true
					if err := visit(); err != nil {
						return err
					}
				}
			case '[':
				for d.More() {
					if err := visit(); err != nil {
						return err
					}
				}
			default:
				return fmt.Errorf("unexpected JSON delimiter")
			}
			_, err = d.Token()
			return err
		}
		return nil
	}
	if err := visit(); err != nil {
		return err
	}
	if _, err := d.Token(); err != io.EOF {
		return fmt.Errorf("trailing JSON")
	}
	d = json.NewDecoder(bytes.NewReader(data))
	d.DisallowUnknownFields()
	if err := savedJSONFields(data, reflect.TypeOf(value).Elem()); err != nil {
		return err
	}
	return d.Decode(value)
}

func savedJSONFields(data []byte, typ reflect.Type) error {
	switch typ.Kind() {
	case reflect.Struct:
		var fields map[string]json.RawMessage
		if err := json.Unmarshal(data, &fields); err != nil {
			return err
		}
		allowed := map[string]reflect.Type{}
		for i := 0; i < typ.NumField(); i++ {
			f := typ.Field(i)
			allowed[f.Tag.Get("json")] = f.Type
		}
		for key, raw := range fields {
			field, ok := allowed[key]
			if !ok {
				return fmt.Errorf("unknown JSON field")
			}
			if err := savedJSONFields(raw, field); err != nil {
				return err
			}
		}
	case reflect.Slice:
		var items []json.RawMessage
		if err := json.Unmarshal(data, &items); err != nil {
			return err
		}
		for _, item := range items {
			if err := savedJSONFields(item, typ.Elem()); err != nil {
				return err
			}
		}
	}
	return nil
}

func readSavedInput(path string, limit int64) (data []byte, resultErr error) {
	info, err := os.Lstat(path)
	if err != nil || !info.Mode().IsRegular() || info.Size() > limit {
		return nil, fmt.Errorf("invalid saved-profile input file")
	}
	f, err := os.Open(path)
	if err != nil {
		return nil, fmt.Errorf("saved-profile input open failed")
	}
	defer func() {
		if err := f.Close(); resultErr == nil {
			resultErr = err
		}
	}()
	data, err = io.ReadAll(io.LimitReader(f, limit+1))
	if err != nil || int64(len(data)) > limit {
		return nil, fmt.Errorf("saved-profile input read failed or exceeded limit")
	}
	return data, nil
}

func readPinnedSavedInput(parent string, input savedFile, limit int64) ([]byte, error) {
	if !savedDigest.MatchString(input.SHA256) || requireCanonicalSelectedFile(parent, input.Path) != nil {
		return nil, fmt.Errorf("invalid saved-profile file identity")
	}
	body, err := readSavedInput(filepath.Join(parent, filepath.FromSlash(input.Path)), limit)
	if err != nil {
		return nil, err
	}
	if digest(body) != input.SHA256 {
		return nil, fmt.Errorf("saved-profile input digest mismatch")
	}
	return body, nil
}

func loadSavedProfile(root, manifestPath string, selection []byte, inputs []selectedDocument) (profile, savedProfileEvidence, error) {
	var mode profile
	var evidence savedProfileEvidence
	fail := func(field string) (profile, savedProfileEvidence, error) {
		return mode, evidence, fmt.Errorf("invalid saved profile: %s", field)
	}
	body, err := readSavedInput(manifestPath, 64<<10)
	if err != nil {
		return fail("manifest file")
	}
	var m savedProfileManifest
	if strictSavedJSON(body, &m) != nil || m.SchemaVersion != 1 || !savedProfileID.MatchString(m.ProfileID) || !savedRevision.MatchString(m.CohortRevision) || m.SelectionSHA256 != digest(selection) || m.Cohort.Assertion != "explicit-owner-asserted-saved-pair" || m.Inventory.Origin != "source-owned-synthetic" {
		return fail("manifest schema or identity")
	}
	if len(inputs) == 0 || len(m.Cohort.SelectedDocuments) != len(inputs) {
		return fail("source cohort")
	}
	objectType, err := exec.Command("git", "--no-replace-objects", "-C", root, "cat-file", "-t", m.CohortRevision).Output()
	if err != nil || strings.TrimSpace(string(objectType)) != "commit" {
		return fail("cohort revision must identify a commit")
	}
	declared := map[string]string{}
	for _, document := range m.Cohort.SelectedDocuments {
		if !savedDigest.MatchString(document.SHA256) || declared[document.Path] != "" {
			return fail("source cohort")
		}
		declared[document.Path] = document.SHA256
	}
	selected := map[string]string{}
	for _, input := range inputs {
		if input.project.ID != m.Cohort.ProjectID || declared[input.path] != digest(input.body) {
			return fail("source cohort")
		}
		// Read the exact cohort commit blob, not the working-tree file or a
		// trimmed textual git helper. Runtime and cohort revisions may differ.
		path := filepath.ToSlash(filepath.Join("testdata/static-analysis-corpus", input.project.Path, input.path))
		spec := m.CohortRevision + ":" + path
		objectType, err := exec.Command("git", "--no-replace-objects", "-C", root, "cat-file", "-t", spec).Output()
		if err != nil || strings.TrimSpace(string(objectType)) != "blob" {
			return fail("cohort commit blob")
		}
		size, err := exec.Command("git", "--no-replace-objects", "-C", root, "cat-file", "-s", spec).Output()
		if err != nil || strings.TrimSpace(string(size)) != strconv.Itoa(len(input.body)) {
			return fail("cohort commit blob size")
		}
		blob, err := exec.Command("git", "--no-replace-objects", "-C", root, "show", spec).Output()
		if err != nil || digest(blob) != digest(input.body) {
			return fail("cohort commit blob")
		}
		selected[input.project.ID+"/"+input.path] = digest(input.body)
	}
	parent := filepath.Dir(manifestPath)
	invBody, err := readPinnedSavedInput(parent, savedFile{m.Inventory.Path, m.Inventory.SHA256}, 192<<20)
	if err != nil {
		return fail("inventory file or digest")
	}
	inv, err := vbaproject.DecodeReviewedInventory(invBody)
	if err != nil {
		return fail("inventory schema or projection")
	}
	provenanceBody, err := readPinnedSavedInput(parent, m.Inventory.ProvenanceRecord, 64<<10)
	if err != nil {
		return fail("provenance file or digest")
	}
	var provenance savedProvenance
	if strictSavedJSON(provenanceBody, &provenance) != nil || provenance.SchemaVersion != 1 || provenance.Producer.Name == "" || !savedRevision.MatchString(provenance.Producer.Revision) || !savedRevision.MatchString(provenance.Fixture.Revision) || !savedDigest.MatchString(provenance.Fixture.SHA256) || provenance.OwnershipAssertion != "caller-provided; not authenticated" || provenance.SourceRole != "synthetic-stored-reference-snapshot" || provenance.Modifications == "" || len(provenance.LicenseEvidence) == 0 || len(provenance.LicenseEvidence) > 8 {
		return fail("provenance schema")
	}
	licenses := []string{}
	seen := map[string]bool{}
	for _, notice := range provenance.LicenseEvidence {
		if seen[notice.Path] {
			return fail("duplicate license evidence")
		}
		seen[notice.Path] = true
		b, err := readPinnedSavedInput(filepath.Dir(filepath.Join(parent, m.Inventory.ProvenanceRecord.Path)), notice, 256<<10)
		if err != nil || len(b) == 0 {
			return fail("license evidence")
		}
		licenses = append(licenses, digest(b))
	}
	sort.Strings(licenses)
	cfg, warnings, err := semanticrefs.ConfigFromSavedInventory(inv)
	if err != nil {
		return fail("inventory selection")
	}
	inventory := semanticrefs.Inventory(cfg)
	if inventory.Complete {
		return fail("reference completeness")
	}
	mode = profile{Name: "saved-incomplete:" + m.ProfileID, Evidence: "owner-asserted-stored-incomplete", Inventory: inventory}
	serialized, err := json.Marshal(inventory)
	if err != nil {
		return fail("selected inventory")
	}
	evidence = savedProfileEvidence{SchemaVersion: 1, Name: mode.Name, ProjectID: m.Cohort.ProjectID, Role: mode.Evidence, Origin: m.Inventory.Origin, CohortRevision: m.CohortRevision, ManifestSHA256: digest(body), InventorySHA256: digest(invBody), ProvenanceSHA256: digest(provenanceBody), LicenseSHA256: licenses, SelectionSHA256: digest(selection), SelectedSourceSHA256: selected, SelectedInventorySHA256: digest(serialized), SelectedReferenceCount: len(inventory.References), DecodedReferenceCount: len(inv.References), ExcludedReferenceCount: len(inv.References) - len(inventory.References), HasSelectionWarnings: len(warnings) > 0, IncompleteReasons: []string{"effective-identity-and-installed-availability-unknown", "reference-list-incomplete", "selected-project-incomplete"}}
	return mode, evidence, nil
}
