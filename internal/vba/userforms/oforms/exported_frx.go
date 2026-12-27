package oforms

import (
	"bytes"
	"crypto/sha256"
	"encoding/binary"
	"fmt"
	"path"
	"regexp"
	"strconv"
	"strings"

	"github.com/harumiWeb/xlflow/internal/pack/cfb"
	"github.com/harumiWeb/xlflow/internal/pack/ovba"
)

// ExportedFRXInput explicitly selects an LB-v8 exported FRX object. Designer is
// the original exported frm, including its root and VB_Name identity. Pins bind
// exact bytes; SourceRevision is optional caller provenance, not authenticated.
// Offset must equal the hexadecimal OleObjectBlob offset in Designer. No paths
// are opened and no basename association or format fallback is performed.
type ExportedFRXInput struct {
	Designer       []byte
	FRX            []byte
	DesignerSHA256 string
	FRXSHA256      string
	ReferencePath  string
	Component      string
	Offset         uint32
	CodePage       uint16
	SourceRevision string
}

// ExportedFRXBinding describes byte lineage, not legal ownership or a B1 pair.
type ExportedFRXBinding struct {
	DesignerSHA256     string
	FRXSHA256          string
	ReferencePath      string
	Component          string
	FRXOffset          uint32
	CFBOffset          uint64
	CFBBytes           uint32
	CodePage           uint16
	CodePageAuthority  string
	SourceRevision     string
	OwnershipAuthority string
}

// ExportedControlContainment binds one decoded site to its serialized parent.
// Typed is false for opaque/unknown records, even if a class index has a name.
type ExportedControlContainment struct {
	Name           string
	SiteID         int32
	OwnerComponent string
	ParentControl  string
	Kind           string
	Typed          bool
}

// ExportedFRX owns detached persistence copies. Its lifetime is the caller's
// ordinary Go value lifetime; it holds no file, parser lease, COM or host state.
// This read-only result is deliberately not a named-storage Form accepted by
// SerializeForm. It supplies no diagnostic, receiver or absence authority.
type ExportedFRX struct {
	Controls    []*Control
	Levels      []*Level
	CompObj     CompObj
	Containment []ExportedControlContainment
	Binding     ExportedFRXBinding
}

var exportedRootRE = regexp.MustCompile(`(?im)^\s*Begin\s+(?:VB\.UserForm|\{C62A69F0-16DC-11CE-9E98-00AA00574A4F\})\s+([A-Za-z_][A-Za-z0-9_]*)\s*$`)
var exportedNameRE = regexp.MustCompile(`(?im)^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"\s*$`)
var exportedNameCandidateRE = regexp.MustCompile(`(?i)^\s*Attribute\s+VB_Name\b`)
var exportedBlobRE = regexp.MustCompile(`(?im)^\s*OleObjectBlob\s*=\s*"([^"]+)":([0-9a-f]{4,8})\s*$`)
var exportedIdentifierRE = regexp.MustCompile(`^[A-Za-z_][A-Za-z0-9_]*$`)

func storagePrefix(p string) string {
	if p == "" {
		return ""
	}
	return p + "/"
}

// ReadExportedFRX reads only the explicitly selected exported-root format. The
// existing ReadForm API continues to require a named storage and VBFrame.
func ReadExportedFRX(in ExportedFRXInput) (*ExportedFRX, error) {
	fail := func(detail string) (*ExportedFRX, error) {
		return nil, parseError(in.Component, "", 0, "exported FRX", "%s", detail)
	}
	if len(in.Designer) == 0 || len(in.Designer) > 1<<20 || len(in.FRX) > 64<<20 {
		return fail("input exceeds size limits or Designer is empty")
	}
	if fmt.Sprintf("%x", sha256.Sum256(in.Designer)) != in.DesignerSHA256 || fmt.Sprintf("%x", sha256.Sum256(in.FRX)) != in.FRXSHA256 {
		return fail("input digest mismatch")
	}
	if in.Component == "" || strings.TrimSpace(in.Component) != in.Component || in.ReferencePath == "" || path.Clean(in.ReferencePath) != in.ReferencePath || path.IsAbs(in.ReferencePath) || strings.ContainsAny(in.ReferencePath, "\\:\x00") || strings.HasPrefix(in.ReferencePath, "../") || !strings.EqualFold(path.Ext(in.ReferencePath), ".frx") {
		return fail("noncanonical component/reference identity")
	}
	ref, offset, err := exportedRootReference(in.Designer, in.Component)
	if err != nil || ref != in.ReferencePath || offset != uint64(in.Offset) || offset >= uint64(len(in.FRX)) {
		return fail("frm reference path/offset mismatch")
	}
	if _, err := ovba.DecodeMBCS(nil, in.CodePage); err != nil {
		return fail("unsupported caller codepage")
	}
	blob := in.FRX[offset:]
	if len(blob) < 8 || string(blob[:2]) != "LB" || binary.LittleEndian.Uint16(blob[2:4]) != 8 {
		return fail("expected LB-v8 exported object")
	}
	header := blob
	if len(header) > 64 {
		header = header[:64]
	}
	sig := []byte{0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1}
	start := bytes.Index(header, sig)
	size := binary.LittleEndian.Uint32(blob[4:8])
	if start < 8 || size == 0 || uint64(start)+uint64(size) > uint64(len(blob)) {
		return fail("invalid embedded CFB bounds")
	}
	container, err := cfb.Open(blob[start : uint64(start)+uint64(size)])
	if err != nil {
		return fail("invalid embedded CFB: " + err.Error())
	}
	if _, _, found := directStream(container, "", "\x03VBFrame"); found {
		return fail("exported-root mode does not accept a VBFrame stream")
	}
	form := &Form{Name: in.Component}
	state := readState{container: container, codePage: in.CodePage, form: form, exportedRoot: true}
	controls, level, err := state.readLevel("", 0, true)
	if err != nil {
		return nil, err
	}
	containment, err := exportedContainment(in.Component, controls)
	if err != nil {
		return fail(err.Error())
	}
	return &ExportedFRX{Controls: controls, Levels: form.Levels, CompObj: *level.CompObj, Containment: containment, Binding: ExportedFRXBinding{DesignerSHA256: in.DesignerSHA256, FRXSHA256: in.FRXSHA256, ReferencePath: ref, Component: in.Component, FRXOffset: in.Offset, CFBOffset: offset + uint64(start), CFBBytes: size, CodePage: in.CodePage, CodePageAuthority: "caller-supplied-unverified", SourceRevision: in.SourceRevision, OwnershipAuthority: "serialized-containment-only"}}, nil
}

// exportedRootReference scans only the Designer block structure, not VBA code.
// A child object's or BeginProperty block's declaration cannot supply the root
// reference. Quoted strings and comments cannot change block depth.
func exportedRootReference(source []byte, component string) (string, uint64, error) {
	var stack []string
	started, closed := false, false
	names, blobs := 0, 0
	ref := ""
	var offset uint64
	invalid := func() (string, uint64, error) {
		return "", 0, fmt.Errorf("missing, malformed or conflicting root Designer reference")
	}
	text := strings.ReplaceAll(strings.ReplaceAll(string(source), "\r\n", "\n"), "\r", "\n")
	for _, raw := range strings.Split(text, "\n") {
		if closed {
			// Source-language statements after the header are outside this reader.
			trimmed := strings.TrimSpace(raw)
			fields := strings.Fields(trimmed)
			if len(fields) >= 2 && strings.EqualFold(fields[0], "Begin") &&
				(strings.EqualFold(fields[1], "VB.UserForm") || strings.EqualFold(fields[1], "{C62A69F0-16DC-11CE-9E98-00AA00574A4F}")) {
				return invalid()
			}
			if len(fields) == 0 || !strings.EqualFold(fields[0], "Attribute") {
				if names == 0 && strings.EqualFold(trimmed, "End") {
					return invalid()
				}
				continue
			}
			if !exportedNameCandidateRE.MatchString(trimmed) {
				continue
			}
			line, err := exportedDesignerLine(raw)
			if err != nil {
				return invalid()
			}
			if !exportedNameCandidateRE.MatchString(line) {
				continue
			}
			m := exportedNameRE.FindStringSubmatch(line)
			if len(m) != 2 {
				return invalid()
			}
			names++
			if m[1] != component || names != 1 {
				return invalid()
			}
			continue
		}
		line, err := exportedDesignerLine(raw)
		if err != nil {
			return invalid()
		}
		if line == "" {
			continue
		}
		if !started {
			if strings.EqualFold(line, "VERSION 5.00") {
				continue
			}
			m := exportedRootRE.FindStringSubmatch(line)
			if len(m) != 2 || m[1] != component {
				return invalid()
			}
			started = true
			stack = append(stack, "object")
			continue
		}
		fields := strings.Fields(line)
		switch strings.ToLower(fields[0]) {
		case "begin":
			if len(fields) != 3 || strings.ContainsAny(fields[1], "\"'") || !exportedIdentifierRE.MatchString(fields[2]) || exportedRootRE.MatchString(line) {
				return invalid()
			}
			stack = append(stack, "object")
		case "beginproperty":
			if len(fields) < 2 || len(fields) > 3 || !exportedIdentifierRE.MatchString(fields[1]) {
				return invalid()
			}
			stack = append(stack, "property")
		case "end", "endproperty":
			kind := "object"
			if strings.EqualFold(fields[0], "EndProperty") {
				kind = "property"
			}
			if len(fields) != 1 || len(stack) == 0 || stack[len(stack)-1] != kind {
				return invalid()
			}
			stack = stack[:len(stack)-1]
			closed = len(stack) == 0
		default:
			key, _, assignment := strings.Cut(line, "=")
			if !assignment {
				return invalid()
			}
			if !strings.EqualFold(strings.TrimSpace(key), "OleObjectBlob") {
				continue
			}
			m := exportedBlobRE.FindStringSubmatch(line)
			if len(m) != 3 {
				return invalid()
			}
			if len(stack) != 1 {
				continue
			}
			blobs++
			if blobs != 1 {
				return invalid()
			}
			ref = m[1]
			offset, err = strconv.ParseUint(m[2], 16, 32)
			if err != nil {
				return invalid()
			}
		}
	}
	if !started || !closed || len(stack) != 0 || names != 1 || blobs != 1 {
		return invalid()
	}
	return ref, offset, nil
}

func exportedDesignerLine(raw string) (string, error) {
	initialFields := strings.Fields(raw)
	if len(initialFields) > 0 && strings.EqualFold(initialFields[0], "Rem") {
		return "", nil
	}
	quoted := false
	for i := 0; i < len(raw); i++ {
		switch raw[i] {
		case '"':
			if quoted && i+1 < len(raw) && raw[i+1] == '"' {
				i++
				continue
			}
			quoted = !quoted
		case '\'':
			if !quoted {
				raw = raw[:i]
				i = len(raw)
			}
		}
	}
	if quoted {
		return "", fmt.Errorf("unterminated Designer string")
	}
	line := strings.TrimSpace(raw)
	fields := strings.Fields(line)
	if len(fields) > 0 && strings.EqualFold(fields[0], "Rem") {
		return "", nil
	}
	return line, nil
}

func exportedContainment(component string, controls []*Control) ([]ExportedControlContainment, error) {
	rows := []ExportedControlContainment{}
	names := map[string]bool{}
	seen := map[*Control]bool{}
	var walk func([]*Control, *Control) error
	walk = func(cs []*Control, parent *Control) error {
		for _, c := range cs {
			if c == nil || seen[c] {
				return fmt.Errorf("ambiguous exported control ownership")
			}
			seen[c] = true
			// readLevel/bindMultiPage already validated the internal TabStrip,
			// its anonymous name, record and x-stream ownership. Retain its row
			// and raw data, but do not place it in the named-control namespace.
			internal := c.Name == "" && parent != nil && parent.CLSIDCacheIndex == 57 && parent.Level != nil && parent.MultiPage != nil && parent.MultiPage.Hidden == c && c.CLSIDCacheIndex == 18 && c.Site != nil && c.Record != nil && c.Record.Type == "TabStrip" && c.TabStrip != nil
			key := strings.ToLower(c.Name)
			if !internal && (key == "" || names[key] || strings.EqualFold(c.Name, component)) {
				return fmt.Errorf("ambiguous exported control identity")
			}
			if !internal {
				names[key] = true
			}
			typed := (c.Record != nil || c.Level != nil) && strings.HasPrefix(c.Kind, "MSForms.") && c.Kind != "MSForms.Control"
			kind := "unknown"
			if typed {
				kind = c.Kind
			}
			parentName := ""
			if parent != nil {
				parentName = parent.Name
			}
			rows = append(rows, ExportedControlContainment{Name: c.Name, SiteID: c.ID, OwnerComponent: component, ParentControl: parentName, Kind: kind, Typed: typed})
			if err := walk(c.Children, c); err != nil {
				return err
			}
		}
		return nil
	}
	if err := walk(controls, nil); err != nil {
		return nil, err
	}
	return rows, nil
}
