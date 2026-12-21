package ovba

import (
	"bytes"
	"encoding/binary"
	"fmt"
	"testing"
)

func TestSavedProjectReferencesBoundary(t *testing.T) {
	prefix, err := BuildProjectInformation(ProjectInformationSpec{SysKind: 1, CodePage: 1252, Name: "Synthetic"})
	if err != nil {
		t.Fatal(err)
	}
	modules, err := BuildProjectModules(nil, 1252)
	if err != nil {
		t.Fatal(err)
	}
	unknown := sizedRecord(0x7fff, []byte("unknown"))
	for _, constants := range []bool{false, true} {
		for _, compat := range []bool{false, true} {
			t.Run(fmt.Sprintf("constants=%t/compat=%t", constants, compat), func(t *testing.T) {
				info := bytes.Clone(prefix)
				if !constants {
					info = info[:len(info)-12]
				}
				if !compat {
					info = append(info[:10], info[20:]...)
				}
				plain := append(append(bytes.Clone(info), unknown...), modules...)
				got, err := SavedProjectReferences(plain)
				if err != nil || !bytes.Equal(got, unknown) {
					t.Fatalf("span=%x err=%v", got, err)
				}
				got[0] = 0
				if plain[len(info)] != 0xff {
					t.Fatal("raw span aliases input")
				}
				for end := 0; end < len(info); end++ {
					if _, err := SavedProjectReferences(info[:end]); err == nil {
						t.Fatalf("truncated information accepted at %d", end)
					}
				}
			})
		}
	}
	bad := bytes.Clone(prefix)
	binary.LittleEndian.PutUint32(bad[2:], ^uint32(0))
	if _, err := SavedProjectReferences(append(bad, modules...)); err == nil {
		t.Fatal("oversized information field accepted")
	}
	bad = append(bytes.Clone(prefix), unknown...)
	binary.LittleEndian.PutUint32(bad[len(prefix)+2:], ^uint32(0))
	if _, err := SavedProjectReferences(append(bad, modules...)); err == nil {
		t.Fatal("oversized unknown record accepted")
	}
}
