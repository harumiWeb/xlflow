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
var exportedBlobRE = regexp.MustCompile(`(?im)^\s*OleObjectBlob\s*=\s*"([^"]+)":([0-9a-f]{4,8})\s*$`)
var exportedEndRE = regexp.MustCompile(`(?im)^[\t ]*End[\t ]*\r?$`)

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
	roots := exportedRootRE.FindAllSubmatchIndex(in.Designer, -1)
	names := exportedNameRE.FindAllSubmatch(in.Designer, -1)
	blobs := exportedBlobRE.FindAllSubmatchIndex(in.Designer, -1)
	if len(roots) != 1 || len(names) != 1 || len(blobs) != 1 || string(in.Designer[roots[0][2]:roots[0][3]]) != in.Component || string(names[0][1]) != in.Component {
		return fail("missing or conflicting original frm identity")
	}
	// The blob declaration belongs to the Designer header, never the code section.
	headerEnd := exportedEndRE.FindIndex(in.Designer[roots[0][1]:])
	if headerEnd == nil || blobs[0][0] < roots[0][1] || blobs[0][1] > roots[0][1]+headerEnd[0] {
		return fail("blob reference is outside the root Designer header")
	}
	ref := string(in.Designer[blobs[0][2]:blobs[0][3]])
	offset, err := strconv.ParseUint(string(in.Designer[blobs[0][4]:blobs[0][5]]), 16, 32)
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

func exportedContainment(component string, controls []*Control) ([]ExportedControlContainment, error) {
	rows := []ExportedControlContainment{}
	names := map[string]bool{}
	var walk func([]*Control, string) error
	walk = func(cs []*Control, parent string) error {
		for _, c := range cs {
			key := strings.ToLower(c.Name)
			if key == "" || names[key] || strings.EqualFold(c.Name, component) {
				return fmt.Errorf("ambiguous exported control identity")
			}
			names[key] = true
			typed := (c.Record != nil || c.Level != nil) && strings.HasPrefix(c.Kind, "MSForms.") && c.Kind != "MSForms.Control"
			kind := "unknown"
			if typed {
				kind = c.Kind
			}
			rows = append(rows, ExportedControlContainment{Name: c.Name, SiteID: c.ID, OwnerComponent: component, ParentControl: parent, Kind: kind, Typed: typed})
			if err := walk(c.Children, c.Name); err != nil {
				return err
			}
		}
		return nil
	}
	if err := walk(controls, ""); err != nil {
		return nil, err
	}
	return rows, nil
}
