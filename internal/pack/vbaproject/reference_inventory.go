package vbaproject

import (
	"archive/zip"
	"bytes"
	"encoding/binary"
	"encoding/json"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"strconv"
	"strings"

	"github.com/harumiWeb/xlflow/internal/pack/cfb"
	"github.com/harumiWeb/xlflow/internal/pack/ovba"
)

// SavedIdentity is an on-disk identity, never an observed/effective identity.
// Pointers distinguish unknown from explicitly stored zero, including LCID 0.
type SavedIdentity struct {
	LibID            string  `json:"libid"`
	Major            *uint32 `json:"major"`
	Minor            *uint32 `json:"minor"`
	LCID             *uint32 `json:"lcid"`
	Path             string  `json:"path"`
	RegistrationName string  `json:"registration_name"`
}

type SavedReference struct {
	Order           int            `json:"order"`
	Name            string         `json:"name"`
	Kind            string         `json:"kind"`
	Raw             []byte         `json:"raw"`
	Stored          *SavedIdentity `json:"stored"`
	Effective       *SavedIdentity `json:"effective"`
	Broken          *bool          `json:"broken"`
	UnknownReasons  []string       `json:"unknown_reasons"`
	Original        *SavedIdentity `json:"original,omitempty"`
	Twiddled        *SavedIdentity `json:"twiddled,omitempty"`
	OriginalTypeLib string         `json:"original_type_lib,omitempty"`
	ExtendedName    string         `json:"extended_name,omitempty"`
	ProjectAbsolute string         `json:"project_absolute,omitempty"`
	ProjectRelative string         `json:"project_relative,omitempty"`
	ProjectMajor    *uint32        `json:"project_major,omitempty"`
	ProjectMinor    *uint16        `json:"project_minor,omitempty"`
}

// SavedReferenceInventory intentionally cannot establish live completeness.
// ReferencesRaw is the lossless authoritative span, including unsupported data.
type SavedReferenceInventory struct {
	SchemaVersion int              `json:"schema_version"`
	Source        string           `json:"source"`
	CodePage      uint16           `json:"code_page"`
	Complete      bool             `json:"complete"`
	ReferencesRaw []byte           `json:"references_raw"`
	References    []SavedReference `json:"references"`
	Warnings      []string         `json:"warnings"`
}

func savedIdentity(libid string) *SavedIdentity {
	if libid == "" {
		return nil
	}
	// ParseProjectReferences already validates the encoded MS-OVBA grammar.
	parts := strings.SplitN(libid, "#", 5)
	major, minor, _ := strings.Cut(parts[1], ".")
	parse := func(s string) *uint32 { n, _ := strconv.ParseUint(s, 16, 32); v := uint32(n); return &v }
	return &SavedIdentity{LibID: strings.ToUpper(parts[0][3:]), Major: parse(major), Minor: parse(minor), LCID: parse(parts[2]), Path: parts[3], RegistrationName: parts[4]}
}

func storedGUID(raw [16]byte) string {
	return fmt.Sprintf("{%08X-%04X-%04X-%02X%02X-%02X%02X%02X%02X%02X%02X}", binary.LittleEndian.Uint32(raw[:4]), binary.LittleEndian.Uint16(raw[4:6]), binary.LittleEndian.Uint16(raw[6:8]), raw[8], raw[9], raw[10], raw[11], raw[12], raw[13], raw[14], raw[15])
}

// ReferenceInventory does not resolve paths, inspect registrations or load libraries.
// An invalid group retains the entire raw span and a warning; no partial identity
// list is certified. Existing Project.ReferencesRaw is never modified.
func (p *Project) ReferenceInventory() SavedReferenceInventory {
	i := SavedReferenceInventory{SchemaVersion: 1, Source: "saved-workbook", CodePage: p.Props.CodePage, ReferencesRaw: bytes.Clone(p.ReferencesRaw), References: []SavedReference{}, Warnings: []string{"saved records do not establish implicit host references, effective versions or installed availability; project reference inventory is incomplete"}}
	if i.ReferencesRaw == nil {
		i.ReferencesRaw = []byte{}
	}
	refs, err := ovba.ParseProjectReferences(p.ReferencesRaw, p.Props.CodePage)
	if err != nil {
		i.Warnings = append(i.Warnings, err.Error())
		return i
	}
	for n, ref := range refs {
		r := SavedReference{Order: n, Name: ref.Name, Raw: bytes.Clone(ref.Raw), UnknownReasons: []string{"effective identity is not observed", "installed availability and broken status are unknown"}}
		switch ref.Kind {
		case 0x000D:
			r.Kind, r.Stored = "REGISTERED", savedIdentity(ref.LibID)
		case 0x000E:
			r.Kind, r.ProjectAbsolute, r.ProjectRelative = "PROJECT", ref.ProjectAbsolute, ref.ProjectRelative
			r.ProjectMajor, r.ProjectMinor = &ref.ProjectMajor, &ref.ProjectMinor
			r.UnknownReasons = append(r.UnknownReasons, "project paths and project versions do not identify a registered COM library")
		case 0x002F:
			r.Kind = "CONTROL"
			if ref.OriginalLibID != "" {
				r.Kind = "ORIGINAL/CONTROL"
			}
			r.Stored, r.Original, r.Twiddled = savedIdentity(ref.LibID), savedIdentity(ref.OriginalLibID), savedIdentity(ref.TwiddledLibID)
			r.OriginalTypeLib, r.ExtendedName = storedGUID(ref.OriginalTypeLib), ref.ExtendedName
			r.UnknownReasons = append(r.UnknownReasons, "extended/control identity is not the original library; automatic semantic selection is unsupported")
		}
		i.References = append(i.References, r)
	}
	return i
}

// ReadReferenceInventory reads only VBA/dir from vbaProject.bin. Module source,
// protection records and Designer data are irrelevant to saved references.
func ReadReferenceInventory(data []byte) (SavedReferenceInventory, error) {
	c, err := cfb.Open(data)
	if err != nil {
		return SavedReferenceInventory{}, err
	}
	raw, ok := c.Stream("VBA/dir")
	if !ok {
		return SavedReferenceInventory{}, fmt.Errorf("missing VBA/dir")
	}
	plain, err := ovba.Decompress(raw)
	if err != nil {
		return SavedReferenceInventory{}, err
	}
	di, err := ovba.ParseDir(plain)
	if err != nil {
		return SavedReferenceInventory{}, err
	}
	// ParseDir also supports partial metadata callers. An absent boundary cannot
	// certify that the saved reference span is empty, even when parsing succeeds.
	if !di.HasProjectModules {
		return SavedReferenceInventory{}, fmt.Errorf("saved references: missing PROJECTMODULES boundary")
	}
	references, err := ovba.SavedProjectReferences(plain)
	if err != nil {
		return SavedReferenceInventory{}, err
	}
	p := &Project{Props: ProjectProps{CodePage: di.CodePage}, ReferencesRaw: references}
	return p.ReferenceInventory(), nil
}

const MaxSavedProjectBytes = 64 << 20

// ReadWorkbookReferenceInventory supports the conventional xl/vbaProject.bin
// package layout only. Duplicate, missing and oversized parts fail closed.
func ReadWorkbookReferenceInventory(path string) (SavedReferenceInventory, error) {
	f, err := os.Open(path)
	if err != nil {
		return SavedReferenceInventory{}, err
	}
	defer func() { _ = f.Close() }()
	stat, err := f.Stat()
	if err != nil {
		return SavedReferenceInventory{}, err
	}
	if !stat.Mode().IsRegular() {
		return SavedReferenceInventory{}, fmt.Errorf("workbook must be a regular saved file")
	}
	z, err := zip.NewReader(f, stat.Size())
	if err != nil {
		return SavedReferenceInventory{}, err
	}
	// An orphan conventional-named part is not evidence for the selected root.
	// Refuse alternate layouts rather than reporting another project's bytes.
	for _, rel := range []struct{ part, kind, target string }{
		{"_rels/.rels", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "xl/workbook.xml"},
		{"xl/_rels/workbook.xml.rels", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin"},
	} {
		body, err := readSavedPart(z, rel.part, 1<<20)
		if err != nil {
			return SavedReferenceInventory{}, err
		}
		var relationships struct {
			XMLName xml.Name `xml:"http://schemas.openxmlformats.org/package/2006/relationships Relationships"`
			Items   []struct {
				Type   string `xml:"Type,attr"`
				Target string `xml:"Target,attr"`
				Mode   string `xml:"TargetMode,attr"`
			} `xml:"http://schemas.openxmlformats.org/package/2006/relationships Relationship"`
		}
		if err := xml.Unmarshal(body, &relationships); err != nil {
			return SavedReferenceInventory{}, err
		}
		count := 0
		for _, item := range relationships.Items {
			if item.Type != rel.kind {
				continue
			}
			count++
			if item.Target != rel.target || item.Mode != "" && item.Mode != "Internal" {
				return SavedReferenceInventory{}, fmt.Errorf("unsupported saved workbook relationship in %s", rel.part)
			}
		}
		if count != 1 {
			return SavedReferenceInventory{}, fmt.Errorf("missing or ambiguous saved workbook relationship in %s", rel.part)
		}
	}
	// Presence/uniqueness only: do not expand this inventory adapter into a
	// workbook XML validator or load the selected workbook's body.
	if _, err := savedPart(z, "xl/workbook.xml"); err != nil {
		return SavedReferenceInventory{}, err
	}
	body, err := readSavedPart(z, "xl/vbaProject.bin", MaxSavedProjectBytes)
	if err != nil {
		return SavedReferenceInventory{}, err
	}
	return ReadReferenceInventory(body)
}

func readSavedPart(z *zip.Reader, name string, limit int64) ([]byte, error) {
	part, err := savedPart(z, name)
	if err != nil {
		return nil, err
	}
	if part.UncompressedSize64 > uint64(limit) {
		return nil, fmt.Errorf("%s exceeds %d bytes", name, limit)
	}
	r, err := part.Open()
	if err != nil {
		return nil, err
	}
	defer func() { _ = r.Close() }()
	body, err := io.ReadAll(io.LimitReader(r, limit+1))
	if err != nil {
		return nil, err
	}
	if int64(len(body)) > limit {
		return nil, fmt.Errorf("%s exceeds %d bytes", name, limit)
	}
	return body, nil
}

func savedPart(z *zip.Reader, name string) (*zip.File, error) {
	var part *zip.File
	for _, entry := range z.File {
		if entry.Name != name {
			continue
		}
		if part != nil {
			return nil, fmt.Errorf("duplicate %s", name)
		}
		part = entry
	}
	if part == nil {
		return nil, fmt.Errorf("missing %s; no saved VBA reference evidence", name)
	}
	return part, nil
}

// DecodeReviewedInventory accepts only this adapter's deterministic projection.
// Reparse retained bytes, never trust editable identity/completeness assertions.
func DecodeReviewedInventory(body []byte) (SavedReferenceInventory, error) {
	var input SavedReferenceInventory
	d := json.NewDecoder(bytes.NewReader(body))
	d.DisallowUnknownFields()
	if err := d.Decode(&input); err != nil {
		return input, err
	}
	if err := d.Decode(new(any)); err != io.EOF {
		return input, fmt.Errorf("trailing inventory JSON")
	}
	if input.SchemaVersion != 1 || input.Source != "saved-workbook" || input.ReferencesRaw == nil || len(input.ReferencesRaw) > MaxSavedProjectBytes {
		return input, fmt.Errorf("unsupported saved reference inventory")
	}
	if _, err := ovba.DecodeMBCS(nil, input.CodePage); err != nil {
		return input, err
	}
	p := &Project{Props: ProjectProps{CodePage: input.CodePage}, ReferencesRaw: input.ReferencesRaw}
	actual := p.ReferenceInventory()
	a, _ := json.Marshal(actual)
	b, _ := json.Marshal(input)
	if !bytes.Equal(a, b) {
		return input, fmt.Errorf("inventory differs from retained saved bytes; inspect again before applying")
	}
	return actual, nil
}
