package ovba

import (
	"bytes"
	"encoding/binary"
	"fmt"
)

// SavedProjectReferences locates the entire reference span after the documented
// PROJECTINFORMATION prefix, including unsupported leading records. It is only
// for saved discovery; ParseDir's historical partial metadata policy is unchanged.
func SavedProjectReferences(plain []byte) ([]byte, error) {
	offset := 0
	peek := func() uint16 {
		if len(plain)-offset < 2 {
			return 0
		}
		return binary.LittleEndian.Uint16(plain[offset:])
	}
	take := func(want uint16) error {
		if len(plain)-offset < 6 || want != 0 && peek() != want {
			return fmt.Errorf("saved references: cannot establish PROJECTINFORMATION boundary at %d", offset)
		}
		if want == 0x0009 {
			if len(plain)-offset < 12 {
				return fmt.Errorf("saved references: truncated PROJECTVERSION")
			}
			offset += 12
			return nil
		}
		size := uint64(binary.LittleEndian.Uint32(plain[offset+2:]))
		if size > uint64(len(plain)-offset-6) {
			return fmt.Errorf("saved references: information field exceeds boundary")
		}
		offset += 6 + int(size)
		return nil
	}
	if err := take(0x0001); err != nil {
		return nil, err
	}
	if peek() == 0x004A {
		if err := take(0x004A); err != nil {
			return nil, err
		}
	}
	// The zero entries are sized Unicode/reserved fields whose marker is ignored
	// on read. PROJECTVERSION has the existing fixed 12-byte special shape.
	for _, id := range []uint16{0x0002, 0x0014, 0x0003, 0x0004, 0x0005, 0, 0x0006, 0, 0x0007, 0x0008, 0x0009} {
		if err := take(id); err != nil {
			return nil, err
		}
	}
	if peek() == 0x000C {
		if err := take(0x000C); err != nil {
			return nil, err
		}
		if err := take(0); err != nil {
			return nil, err
		}
	}
	start := offset
	records, err := walkRecords(plain[start:])
	if err != nil {
		return nil, err
	}
	for _, record := range records {
		if record.id == 0x000F {
			return bytes.Clone(plain[start : start+record.start]), nil
		}
	}
	return nil, fmt.Errorf("saved references: missing PROJECTMODULES boundary")
}
