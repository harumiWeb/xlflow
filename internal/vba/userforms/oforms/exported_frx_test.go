package oforms

import (
	"bytes"
	"crypto/sha256"
	"encoding/binary"
	"fmt"
	"strings"
	"testing"

	"github.com/harumiWeb/xlflow/internal/pack/cfb"
)

// Synthetic exported root, derived from the existing synthetic OFORMS fixture.
// This does not assert an Office project, recovered codepage or owned B1 pair.
func exportedInput(t *testing.T, overrides map[string][]byte) ExportedFRXInput {
	return exportedFixtureInput(t, "p4_form.bin", overrides)
}

func exportedFixtureInput(t *testing.T, fixture string, overrides map[string][]byte) ExportedFRXInput {
	t.Helper()
	old := openFixture(t, fixture)
	w := cfb.NewWriter()
	for _, p := range old.Paths() {
		rel, ok := strings.CutPrefix(p, "UserForm1/")
		if !ok || rel == "\x03VBFrame" {
			continue
		}
		body, _ := old.Stream(p)
		if replacement, found := overrides[rel]; found {
			body = replacement
			if body == nil {
				continue
			}
		}
		w.AddStream(strings.Split(rel, "/"), body)
	}
	for _, p := range old.StoragePaths() {
		if rel, ok := strings.CutPrefix(p, "UserForm1/"); ok && rel != "" {
			meta, _ := old.Storage(p)
			w.AddStorage(strings.Split(rel, "/"), meta)
		}
	}
	if _, found := overrides["unclaimed-storage"]; found {
		w.AddStorage([]string{"i99"}, cfb.StorageMeta{})
	}
	data, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	header := make([]byte, 24)
	copy(header, "LB")
	binary.LittleEndian.PutUint16(header[2:], 8)
	binary.LittleEndian.PutUint32(header[4:], uint32(len(data)))
	in := ExportedFRXInput{Designer: []byte("VERSION 5.00\nBegin VB.UserForm UserForm1\n OleObjectBlob = \"UserForm1.frx\":0000\nEnd\nAttribute VB_Name = \"UserForm1\"\n"), FRX: append(header, data...), ReferencePath: "UserForm1.frx", Component: "UserForm1", CodePage: 932, SourceRevision: "test-synthetic-revision"}
	pinExported(&in)
	return in
}
func pinExported(in *ExportedFRXInput) {
	in.DesignerSHA256 = fmt.Sprintf("%x", sha256.Sum256(in.Designer))
	in.FRXSHA256 = fmt.Sprintf("%x", sha256.Sum256(in.FRX))
}

func opaqueExportedSites(ids []uint32, names []string) []byte {
	data := make([]byte, 0)
	for index, id := range ids {
		site := make([]byte, 24)
		binary.LittleEndian.PutUint32(site[4:], (1<<0)|(1<<2)|(1<<5)|(1<<7))
		binary.LittleEndian.PutUint32(site[8:], 0x80000000|uint32(len(names[index])))
		binary.LittleEndian.PutUint32(site[12:], id)
		binary.LittleEndian.PutUint32(site[16:], 4)
		binary.LittleEndian.PutUint16(site[20:], 99)
		site = append(site, []byte(names[index])...)
		for len(site)%4 != 0 {
			site = append(site, 0)
		}
		binary.LittleEndian.PutUint16(site[2:], uint16(len(site)-4))
		data = append(data, site...)
	}
	depths := make([]byte, 0)
	for range ids {
		depths = append(depths, 0, 1)
	}
	for len(depths)%4 != 0 {
		depths = append(depths, 0)
	}
	f := []byte{0, 4, 4, 0, 0, 0, 0, 0, 0, 0}
	counts := make([]byte, 8)
	binary.LittleEndian.PutUint32(counts, uint32(len(ids)))
	binary.LittleEndian.PutUint32(counts[4:], uint32(len(data)+len(depths)))
	f = append(f, counts...)
	f = append(f, depths...)
	return append(f, data...)
}
func TestReadExportedFRX(t *testing.T) {
	t.Run("01-positive-detached-typed-owner", func(t *testing.T) {
		in := exportedInput(t, nil)
		before := bytes.Clone(in.FRX)
		got, err := ReadExportedFRX(in)
		if err != nil {
			t.Fatal(err)
		}
		if len(got.Controls) == 0 || got.Controls[0].Record == nil || !got.Containment[0].Typed || got.Containment[0].OwnerComponent != "UserForm1" {
			t.Fatalf("typed containment missing: %+v", got.Containment)
		}
		if !bytes.Equal(before, in.FRX) {
			t.Fatal("input changed")
		}
		raw := bytes.Clone(got.Levels[0].FRaw)
		for i := range in.FRX {
			in.FRX[i] = 0
		}
		if !bytes.Equal(raw, got.Levels[0].FRaw) {
			t.Fatal("returned raw aliases input")
		}
		if got.Binding.CodePageAuthority != "caller-supplied-unverified" || got.Binding.SourceRevision != "test-synthetic-revision" {
			t.Fatal(got.Binding)
		}
		rows, err := exportedContainment("UserForm1", []*Control{{Name: "Frame", Kind: "MSForms.Frame", Level: &Level{}, Children: []*Control{{Name: "Child", Kind: "MSForms.Label", Record: &Record{Type: "Label"}}}}})
		if err != nil || len(rows) != 2 || rows[1].ParentControl != "Frame" {
			t.Fatalf("nested containment missing: %+v %v", rows, err)
		}
	})
	t.Run("02-old-named-reader", func(t *testing.T) {
		f, err := ReadForm(openFixture(t, "p4_form.bin"), "UserForm1", 932)
		if err != nil || f.Name != "UserForm1" || f.DesignerSource.Text == "" {
			t.Fatalf("%v %+v", err, f)
		}
	})
	t.Run("03-old-empty-path-rejected", func(t *testing.T) {
		if f, err := ReadForm(openFixture(t, "p4_form.bin"), "", 932); err == nil || f != nil {
			t.Fatal("old root guard changed")
		}
	})
	t.Run("04-reference-component-offset", func(t *testing.T) {
		for _, mutate := range []func(*ExportedFRXInput){func(i *ExportedFRXInput) { i.ReferencePath = "other.frx" }, func(i *ExportedFRXInput) { i.Component = "Other" }, func(i *ExportedFRXInput) { i.Offset = 16 }, func(i *ExportedFRXInput) { i.ReferencePath = "../UserForm1.frx" }} {
			in := exportedInput(t, nil)
			mutate(&in)
			if _, err := ReadExportedFRX(in); err == nil {
				t.Fatal("accepted mismatch")
			}
		}
		in := exportedInput(t, nil)
		in.Designer = bytes.ReplaceAll(in.Designer, []byte("End\n"), []byte("end\n"))
		pinExported(&in)
		if _, err := ReadExportedFRX(in); err != nil {
			t.Fatal(err)
		}
	})
	t.Run("05-wrapper-cfb-boundaries", func(t *testing.T) {
		for _, mutate := range []func(*ExportedFRXInput){func(i *ExportedFRXInput) { i.FRX[0] = 'X' }, func(i *ExportedFRXInput) { binary.LittleEndian.PutUint32(i.FRX[4:], 0xffffffff) }, func(i *ExportedFRXInput) { i.FRX = i.FRX[:30] }, func(i *ExportedFRXInput) { i.FRX[24] = 0 }} {
			in := exportedInput(t, nil)
			mutate(&in)
			pinExported(&in)
			if _, err := ReadExportedFRX(in); err == nil {
				t.Fatal("accepted malformed wrapper")
			}
		}
	})
	t.Run("06-required-streams-and-VBFrame", func(t *testing.T) {
		for _, name := range []string{"f", "o", "\x01CompObj"} {
			if _, err := ReadExportedFRX(exportedInput(t, map[string][]byte{name: nil})); err == nil {
				t.Fatalf("accepted missing %q", name)
			}
		}
		old := rewriteContainer(t, openFixture(t, "p4_form.bin"), map[string][]byte{"UserForm1/\x03VBFrame": nil}, nil)
		if _, err := ReadForm(old, "UserForm1", 932); err == nil {
			t.Fatal("old VBFrame guard changed")
		}
	})
	t.Run("07-duplicate-control-identity", func(t *testing.T) {
		in := exportedInput(t, nil)
		got, err := ReadExportedFRX(in)
		if err != nil {
			t.Fatal(err)
		}
		controls := append(got.Controls, got.Controls[0])
		if _, err := exportedContainment("UserForm1", controls); err == nil {
			t.Fatal("accepted duplicate name")
		}
		for _, tc := range []struct {
			ids   []uint32
			names []string
		}{{[]uint32{1, 1}, []string{"One", "Two"}}, {[]uint32{1, 2}, []string{"Same", "Same"}}} {
			if _, err := ReadExportedFRX(exportedInput(t, map[string][]byte{"f": opaqueExportedSites(tc.ids, tc.names), "o": make([]byte, 8)})); err == nil {
				t.Fatal("accepted duplicate serialized identity")
			}
		}
		if _, err := ReadExportedFRX(exportedInput(t, map[string][]byte{"unclaimed-storage": {}})); err == nil {
			t.Fatal("accepted unclaimed child storage")
		}
	})
	t.Run("08-object-consumption", func(t *testing.T) {
		old := openFixture(t, "p4_form.bin")
		b, _ := old.Stream("UserForm1/o")
		if _, err := ReadExportedFRX(exportedInput(t, map[string][]byte{"o": append(bytes.Clone(b), 0)})); err == nil {
			t.Fatal("accepted extra object byte")
		}
	})
	t.Run("09-opaque-not-positive", func(t *testing.T) {
		rows, err := exportedContainment("UserForm1", []*Control{{Name: "Opaque", Kind: "MSForms.Label", ID: 1, OpaqueRaw: []byte{1}}})
		if err != nil || rows[0].Typed || rows[0].Kind != "unknown" {
			t.Fatalf("%+v %v", rows, err)
		}
		got, err := ReadExportedFRX(exportedInput(t, map[string][]byte{"f": opaqueExportedSites([]uint32{1}, []string{"Opaque"}), "o": make([]byte, 4)}))
		if err != nil {
			t.Fatal(err)
		}
		if len(got.Containment) != 1 || got.Containment[0].Typed || got.Containment[0].Kind != "unknown" {
			t.Fatal(got.Containment)
		}
	})
	t.Run("10-codepage", func(t *testing.T) {
		in := exportedInput(t, nil)
		in.CodePage = 42
		if _, err := ReadExportedFRX(in); err == nil {
			t.Fatal("accepted unsupported codepage")
		}
	})
	t.Run("11-pins-provenance-unknown", func(t *testing.T) {
		in := exportedInput(t, nil)
		in.FRXSHA256 = strings.Repeat("0", 64)
		if _, err := ReadExportedFRX(in); err == nil {
			t.Fatal("accepted digest mismatch")
		}
		in = exportedInput(t, nil)
		in.SourceRevision = ""
		got, err := ReadExportedFRX(in)
		if err != nil || got.Binding.SourceRevision != "" || got.Binding.OwnershipAuthority != "serialized-containment-only" {
			t.Fatalf("%v %+v", err, got)
		}
	})
	t.Run("12-nonzero-explicit-offset", func(t *testing.T) {
		in := exportedInput(t, nil)
		in.Designer = bytes.ReplaceAll(in.Designer, []byte(":0000"), []byte(":0010"))
		in.FRX = append(make([]byte, 16), in.FRX...)
		in.Offset = 16
		pinExported(&in)
		got, err := ReadExportedFRX(in)
		if err != nil || got.Binding.CFBOffset != 40 || got.Binding.FRXOffset != 16 {
			t.Fatalf("%v %+v", err, got)
		}
	})
}

func TestReadExportedFRXMultiPage(t *testing.T) {
	got, err := ReadExportedFRX(exportedFixtureInput(t, "p6_nested_form.bin", nil))
	if err != nil {
		t.Fatal(err)
	}
	// ReadForm already binds the internal TabStrip to its MultiPage through the
	// x stream. It must remain in raw controls and containment, not named lookup.
	internal := 0
	rawControls := 0
	parents := map[string]*Control{}
	var walk func([]*Control)
	walk = func(cs []*Control) {
		for _, c := range cs {
			rawControls++
			if c.MultiPage != nil {
				parents[c.Name] = c
			}
			walk(c.Children)
		}
	}
	walk(got.Controls)
	for _, row := range got.Containment {
		if row.Name == "" {
			internal++
			if !row.Typed || row.Kind != "MSForms.TabStrip" || row.ParentControl == "" {
				t.Fatalf("unbound anonymous row: %+v", row)
			}
			parent := parents[row.ParentControl]
			if parent == nil || parent.MultiPage.Hidden.ID != row.SiteID {
				t.Fatalf("anonymous row lost validated parent: %+v", row)
			}
		}
	}
	if internal == 0 {
		t.Fatal("validated internal TabStrip was lost")
	}
	if rawControls != len(got.Containment) {
		t.Fatal("raw controls were silently dropped")
	}
	for _, parent := range parents {
		hidden := parent.MultiPage.Hidden
		parent.MultiPage.Hidden = &Control{CLSIDCacheIndex: 18}
		if _, err := exportedContainment("UserForm1", got.Controls); err == nil {
			t.Fatal("accepted unbound anonymous child")
		}
		parent.MultiPage.Hidden = hidden
		parent.Children = append(parent.Children, hidden)
		if _, err := exportedContainment("UserForm1", got.Controls); err == nil {
			t.Fatal("accepted repeated hidden ownership")
		}
		parent.Children = parent.Children[:len(parent.Children)-1]
	}
}

func TestReadExportedFRXRejectsMalformedMultiPage(t *testing.T) {
	old := openFixture(t, "p6_nested_form.bin")
	x := ""
	for _, p := range old.Paths() {
		if strings.HasSuffix(p, "/x") {
			x = strings.TrimPrefix(p, "UserForm1/")
			break
		}
	}
	if x == "" {
		t.Fatal("fixture lacks MultiPage x ownership")
	}
	if _, err := ReadExportedFRX(exportedFixtureInput(t, "p6_nested_form.bin", map[string][]byte{x: nil})); err == nil {
		t.Fatal("accepted missing MultiPage ownership stream")
	}
}

func TestExportedFRXRejectsUnvalidatedAnonymousControl(t *testing.T) {
	for _, controls := range [][]*Control{
		{{Name: "", Kind: "MSForms.Label", Record: &Record{Type: "Label"}}},
		{{Name: "", Kind: "MSForms.TabStrip", CLSIDCacheIndex: 18, Record: &Record{Type: "TabStrip"}, TabStrip: &TabStrip{}}},
		{{Name: "Frame", Kind: "MSForms.Frame", Children: []*Control{{Name: "", Kind: "MSForms.Label", Record: &Record{Type: "Label"}}}}},
		{{Name: "Multi", Kind: "MSForms.MultiPage", CLSIDCacheIndex: 57, Children: []*Control{{Name: "", Kind: "MSForms.TabStrip", CLSIDCacheIndex: 18}}}},
	} {
		if _, err := exportedContainment("UserForm1", controls); err == nil {
			t.Fatal("accepted unvalidated anonymous control")
		}
	}
	if _, err := ReadExportedFRX(exportedInput(t, map[string][]byte{"f": opaqueExportedSites([]uint32{1}, []string{""}), "o": make([]byte, 4)})); err == nil {
		t.Fatal("accepted unnamed user-visible opaque site")
	}
}

func TestReadExportedFRXLeadingWhitespace(t *testing.T) {
	const name = "Attribute VB_Name = \"UserForm1\"\n"
	for _, prefix := range []string{"\v", "\u00a0"} {
		t.Run(fmt.Sprintf("prefix-%x", []byte(prefix)), func(t *testing.T) {
			for _, tc := range []struct {
				name, tail string
				valid      bool
			}{
				{"sole-valid", prefix + name, true},
				{"conflicting", name + prefix + "Attribute VB_Name = \"Other\"\n", false},
				{"malformed", name + prefix + "Attribute VB_Name = \"Other\" trailing\n", false},
				{"punctuation", name + prefix + "Attribute VB_Name:\"Other\"\n", false},
				{"unrelated", name + prefix + "Attribute VB_Description = \"unterminated\n", true},
				{"empty-name", name + prefix + "Attribute VB_Name = \"\"\n", false},
			} {
				t.Run(tc.name, func(t *testing.T) {
					in := exportedInput(t, nil)
					in.Designer = []byte("VERSION 5.00\nBegin VB.UserForm UserForm1\n OleObjectBlob = \"UserForm1.frx\":0000\nEnd\n" + tc.tail)
					pinExported(&in)
					t.Logf("variant 0 designer_sha256=%s frx_sha256=%s", in.DesignerSHA256, in.FRXSHA256)
					got, err := ReadExportedFRX(in)
					if tc.valid && (err != nil || got == nil) {
						t.Fatalf("valid tail rejected: %v", err)
					}
					if !tc.valid && (err == nil || got != nil) {
						t.Fatal("accepted conflicting or malformed identity")
					}
				})
			}
		})
	}
}

func TestReadExportedFRXIdentityCandidates(t *testing.T) {
	const name = "Attribute VB_Name = \"UserForm1\"\n"
	for _, tc := range []struct {
		name  string
		tails []string
		valid bool
	}{
		{"unrelated-unterminated", []string{name + "Attribute VB_Description = \"unterminated\n", "Attribute VB_Description = \"unterminated\n" + name}, true},
		{"identity-unterminated", []string{name + "Attribute VB_Name = \"unterminated\n"}, false},
		{"punctuation-identity", []string{name + "Attribute VB_Name:\"Other\"\n"}, false},
		{"distinct-suffix", []string{name + "Attribute VB_Namex = \"unterminated\n", name + "Attribute VB_Name_x = \"unterminated\n"}, true},
		{"valid-tabs-comments", []string{"Attribute\tVB_Name = \"UserForm1\" ' component\n", "Attribute VB_Name = \"UserForm1\" ' component\n"}, true},
		{"root-and-malformed-guards", []string{name + "Begin VB.UserForm Other ' extra root\nEnd\n", name + "Attribute VB_Name = \"Other\" trailing\n", name + "Attribute VB_Name = \"\"\n", name + "Attribute VB_Name =\n"}, false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			for i, tail := range tc.tails {
				in := exportedInput(t, nil)
				in.Designer = []byte("VERSION 5.00\nBegin VB.UserForm UserForm1\n OleObjectBlob = \"UserForm1.frx\":0000\nEnd\n" + tail)
				pinExported(&in)
				t.Logf("variant %d designer_sha256=%s frx_sha256=%s", i, in.DesignerSHA256, in.FRXSHA256)
				got, err := ReadExportedFRX(in)
				if tc.valid && (err != nil || got == nil) {
					t.Errorf("variant %d: valid unrelated or identity line rejected: %v", i, err)
				}
				if !tc.valid && (err == nil || got != nil) {
					t.Errorf("variant %d: accepted malformed root or identity", i)
				}
			}
		})
	}
}

func TestReadExportedFRXPostRootBoundary(t *testing.T) {
	const name = "Attribute VB_Name = \"UserForm1\"\n"
	for _, tc := range []struct {
		name  string
		tails []string
		valid bool
	}{
		{"second-root-plain", []string{name + "Begin VB.UserForm Other\nEnd\n"}, false},
		{"second-root-comment", []string{name + "Begin VB.UserForm Other ' extra root\nEnd\n"}, false},
		{"second-root-guid-comment", []string{name + "Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Other ' extra root\nEnd\n"}, false},
		{"second-root-before-name", []string{"Begin VB.UserForm Other ' extra root\nEnd\n" + name}, false},
		{"comment-only-root", []string{"' Begin VB.UserForm Other\nRem Begin VB.UserForm Other\n" + name}, true},
		{"ordinary-body", []string{name + "Private Sub Handler()\n Debug.Print \"Begin VB.UserForm Other\"\nEnd Sub\n"}, true},
		{"valid-name-comments", []string{"Attribute VB_Name = \"UserForm1\" ' name\n", "Attribute\tVB_Name = \"UserForm1\" ' name\n"}, true},
		{"duplicate-name", []string{name + name, name + "Attribute\tVB_Name = \"Other\"\n"}, false},
		{"malformed-second-name", []string{name + "Attribute VB_Name = \"Other\" trailing\n"}, false},
		{"empty-second-name", []string{name + "Attribute VB_Name = \"\"\n"}, false},
		{"incomplete-name", []string{name + "Attribute VB_Name \"Other\"\n", "Attribute VB_Name \"Other\"\n" + name, name + "Attribute VB_Name =\n", "Attribute VB_Name =\n" + name}, false},
		{"unrelated-attributes", []string{"Attribute VB_Description = \"description\"\nAttributeX VB_Name = \"Other\"\nAttribute VB_NameX = \"Other\"\n" + name}, true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			for i, tail := range tc.tails {
				in := exportedInput(t, nil)
				in.Designer = []byte("VERSION 5.00\nBegin VB.UserForm UserForm1\n OleObjectBlob = \"UserForm1.frx\":0000\nEnd\n" + tail)
				pinExported(&in)
				got, err := ReadExportedFRX(in)
				if tc.valid && (err != nil || got == nil) {
					t.Errorf("variant %d: valid tail rejected: %v", i, err)
				}
				if !tc.valid && (err == nil || got != nil) {
					t.Errorf("variant %d: accepted malformed root or identity", i)
				}
			}
		})
	}
}

func TestReadExportedFRXAttributeWhitespace(t *testing.T) {
	for _, tc := range []struct {
		name, attributes string
		valid            bool
	}{
		{"sole-tab", "Attribute\tVB_Name = \"UserForm1\"\n", true},
		{"conflicting-tab", "Attribute VB_Name = \"UserForm1\"\nAttribute\tVB_Name = \"Other\"\n", false},
		{"duplicate-tab", "Attribute\tVB_Name = \"UserForm1\"\nAttribute\tVB_Name = \"UserForm1\"\n", false},
		{"tab-inline-comment", "Attribute\tVB_Name = \"UserForm1\" ' component name\n", true},
		{"distinct-token", "AttributeX VB_Name = \"Other\"\nAttribute\tVB_Name = \"UserForm1\"\n", true},
		{"tab-component-mismatch", "Attribute\tVB_Name = \"Other\"\n", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			in := exportedInput(t, nil)
			in.Designer = []byte("VERSION 5.00\nBegin VB.UserForm UserForm1\n OleObjectBlob = \"UserForm1.frx\":0000\nEnd\n" + tc.attributes)
			pinExported(&in)
			got, err := ReadExportedFRX(in)
			if tc.valid && (err != nil || got == nil) {
				t.Fatalf("valid attribute rejected: %v", err)
			}
			if !tc.valid && (err == nil || got != nil) {
				t.Fatal("accepted duplicate or mismatched component declaration")
			}
		})
	}
}

func TestReadExportedFRXRootReference(t *testing.T) {
	const blob = " OleObjectBlob = \"UserForm1.frx\":0000\n"
	for _, tc := range []struct {
		name, header string
		valid        bool
	}{
		{"child-only", " Begin VB.Frame Child\n" + blob + " End\n", false},
		{"root-after-child", " Begin VB.Frame Child\n Caption = \"End\"\n End\n" + blob, true},
		{"property-only", " BeginProperty Font\n" + blob + " EndProperty\n", false},
		{"root-with-property", " BeginProperty Font\n Name = \"Begin VB.Frame Fake\"\n EndProperty\n" + blob, true},
		{"comments-and-quoted-keywords", " ' Begin VB.Frame Fake\n Rem End\n Caption = \"End ' Begin\"\n" + blob, true},
		{"child-blob-and-root", " Begin VB.Frame Child\n OleObjectBlob = \"Child.frx\":0000\n End\n" + blob, true},
		{"unclosed-child", blob + " Begin VB.Frame Child\n", false},
		{"mismatched-property-end", blob + " EndProperty\n", false},
		{"duplicate-root-blob", blob + blob, false},
		{"unclosed-quote", blob + " Caption = \"unterminated\n", false},
		{"root-inline-comment", " OleObjectBlob = \"UserForm1.frx\":0000 ' End\n", true},
		{"rem-unmatched-quote", " Rem \"Begin and End are comment text\n" + blob, true},
		{"invalid-child-name", blob + " Begin VB.Frame \"Child\"\n End\n", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			in := exportedInput(t, nil)
			in.Designer = []byte("VERSION 5.00\nBegin VB.UserForm UserForm1\n" + tc.header + "End\nAttribute VB_Name = \"UserForm1\"\n")
			pinExported(&in)
			got, err := ReadExportedFRX(in)
			if tc.valid && (err != nil || got == nil) {
				t.Fatalf("valid root reference rejected: %v", err)
			}
			if !tc.valid && (err == nil || got != nil) {
				t.Fatal("accepted missing or malformed direct root reference")
			}
		})
	}
}
