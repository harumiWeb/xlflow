package cli

import (
	"bytes"
	"errors"
	"fmt"
	"os"
	"strings"
	"testing"

	"golang.org/x/sys/unix"
)

type referenceLinuxModel struct {
	current, want     referenceFileSecurity
	log               []string
	fault             string
	removed, restored bool
}

func cloneReferenceLinuxSecurity(s referenceFileSecurity) referenceFileSecurity {
	attrs := map[string][]byte{}
	for k, v := range s.attrs {
		attrs[k] = bytes.Clone(v)
	}
	s.attrs = attrs
	return s
}

func (m *referenceLinuxModel) ops() referenceLinuxPreparationOps {
	return referenceLinuxPreparationOps{
		capture: func() (referenceFileSecurity, error) {
			m.log = append(m.log, "capture")
			if m.removed && m.fault == "absence-read" {
				return referenceFileSecurity{}, unix.EACCES
			}
			result := cloneReferenceLinuxSecurity(m.current)
			if m.restored && m.fault == "final-mode" {
				result.mode ^= 0020
			}
			if m.restored && m.fault == "final-ACL" {
				result.attrs[referenceAccessACLName] = []byte("mismatch")
			}
			return result, nil
		},
		chmod: func(mode os.FileMode) error {
			m.log = append(m.log, fmt.Sprintf("chmod:%04o", mode))
			if _, hasACL := m.want.attrs[referenceAccessACLName]; hasACL && mode != 0 {
				return errors.New("blocked original-mode chmod before a real syscall")
			}
			if mode == 0 && m.fault == "owner-limit" {
				return unix.EPERM
			}
			if mode == 0 && m.fault == "owner-unproven" {
				return nil
			}
			if mode != 0 && (!m.removed || m.current.attrs[referenceAccessACLName] != nil) {
				return errors.New("mode restored before proven ACL absence")
			}
			m.current.mode = uint32(mode)
			if mode == 0 {
				m.current.attrs[referenceAccessACLName] = []byte("inherited ACL with zero mask/owner/other")
			}
			if mode != 0 {
				m.restored = true
			}
			return nil
		},
		chown: func(uid, gid uint32) error {
			m.log = append(m.log, "chown")
			if m.current.mode&0077 != 0 || uid != m.current.uid && m.current.mode != 0 {
				return errors.New("owner transfer was not private")
			}
			m.current.uid, m.current.gid = uid, gid
			return nil
		},
		setattr: func(name string, value []byte) error {
			m.log = append(m.log, "set:"+name)
			if name == referenceAccessACLName {
				if !referenceLinuxLabelsEqual(m.want, m.current) || m.current.mode&0077 != 0 {
					return errors.New("ACL preceded private label preparation")
				}
				if m.fault == "ACL-set" {
					return unix.EACCES
				}
				m.current.mode = m.want.mode // The model of ACL-derived mode, not chmod.
				m.restored = true
			} else if m.fault == "label-set" {
				return unix.EACCES
			}
			m.current.attrs[name] = bytes.Clone(value)
			return nil
		},
		removeACL: func() error {
			m.log = append(m.log, "remove-ACL")
			if m.fault == "absence-remove" {
				return unix.EPERM
			}
			m.removed = true
			if m.fault != "absence-unproven" {
				delete(m.current.attrs, referenceAccessACLName)
			}
			return nil
		},
	}
}

func TestSavedReferencesLinuxPreparationOrderModel(t *testing.T) {
	for _, hasACL := range []bool{false, true} {
		for _, transfer := range []bool{false, true} {
			modes := []uint32{0600, 0644}
			if hasACL {
				modes = []uint32{0640}
			}
			for _, mode := range modes {
				t.Run(fmt.Sprintf("ACL=%t/transfer=%t/mode=%o", hasACL, transfer, mode), func(t *testing.T) {
					want := referenceFileSecurity{uid: 10, gid: 20, mode: mode, attrs: map[string][]byte{"security.selinux": []byte("label-A"), "security.SMACK64": []byte("label-B")}}
					if transfer {
						want.uid = 30
					} // Fake metadata only; no real uid transfer.
					if hasACL {
						want.mode = 0640
						want.attrs[referenceAccessACLName] = referenceMaskReadGroupNoneACL()
					}
					model := referenceLinuxModel{want: want, current: referenceFileSecurity{uid: 10, gid: 11, mode: 0600, attrs: map[string][]byte{referenceAccessACLName: []byte("inherited named entries masked to zero")}}}
					if err := prepareReferenceLinuxSibling(want, model.ops(), 10); err != nil {
						t.Fatal(err, model.log)
					}
					if !want.equal(model.current) {
						t.Fatal("final security mismatch", model.log)
					}
					log := strings.Join(model.log, "|")
					if !strings.Contains(log, "set:security.selinux|set:security.SMACK64|capture") {
						t.Fatal("labels are not deterministic", log)
					}
					if hasACL && strings.Contains(log, "remove-ACL") {
						t.Fatal("ACL branch removed the ACL", log)
					}
					if hasACL && strings.Contains(log, "chmod:0640") {
						t.Fatal("ACL mask projected into mode", log)
					}
					if !hasACL && strings.Count(log, fmt.Sprintf("chmod:%04o", mode)) != 1 {
						t.Fatal("ordinary mode not restored exactly once", log)
					}
					t.Log(log)
				})
			}
		}
	}
}

func TestSavedReferencesLinuxPreparationFailuresModel(t *testing.T) {
	for _, fault := range []string{"label-set", "ACL-set", "absence-remove", "absence-read", "absence-unproven", "final-mode", "final-ACL", "owner-limit", "owner-unproven", "initial-owner", "initial-mode", "extra-label"} {
		t.Run(fault, func(t *testing.T) {
			want := referenceFileSecurity{uid: 10, gid: 20, mode: 0640, attrs: map[string][]byte{referenceAccessACLName: referenceMaskReadGroupNoneACL(), "security.selinux": []byte("wanted label")}}
			current := referenceFileSecurity{uid: 10, gid: 11, mode: 0600, attrs: map[string][]byte{referenceAccessACLName: []byte("inherited mask zero")}}
			if strings.HasPrefix(fault, "absence-") {
				delete(want.attrs, referenceAccessACLName)
				want.mode = 0644
			}
			if strings.HasPrefix(fault, "owner-") {
				want.uid = 30
			}
			if fault == "initial-owner" {
				current.uid = 99
			}
			if fault == "initial-mode" {
				current.mode = 0640
			}
			if fault == "extra-label" {
				current.attrs["security.SMACK64"] = []byte("unexpected")
			}
			model := referenceLinuxModel{want: want, current: current, fault: fault}
			writes, renames := 0, 0
			err := prepareReferenceLinuxSibling(want, model.ops(), 10)
			if err == nil {
				writes++
				renames++
			}
			if err == nil || writes != 0 || renames != 0 {
				t.Fatal("failed preparation reached publication", model.log)
			}
			if strings.HasPrefix(fault, "owner-") && strings.Contains(strings.Join(model.log, "|"), "chown") {
				t.Fatal("unproven owner transfer", model.log)
			}
			t.Log(err, model.log)
		})
	}
}

func TestSavedReferencesLinuxDirectACLProbe(t *testing.T) {
	for _, tc := range []struct {
		name    string
		err     error
		size    int
		valid   bool
		present bool
	}{
		{"absent", unix.ENODATA, 0, true, false}, {"unreadable", unix.EACCES, 0, false, false},
		{"unsupported", unix.ENOTSUP, 0, false, false}, {"empty", nil, 0, false, false},
		{"oversize", nil, 64<<10 + 1, false, false}, {"present", nil, len(referenceMaskReadGroupNoneACL()), true, true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			value, present, err := readReferenceLinuxAccessACL(func(buf []byte) (int, error) {
				if buf == nil {
					return tc.size, tc.err
				}
				return copy(buf, referenceMaskReadGroupNoneACL()), nil
			})
			if (err == nil) != tc.valid || present != tc.present || present && !bytes.Equal(value, referenceMaskReadGroupNoneACL()) {
				t.Fatalf("%x %t %v", value, present, err)
			}
		})
	}
	for _, kind := range []string{"lost", "empty-read", "growth"} {
		t.Run(kind, func(t *testing.T) {
			_, present, err := readReferenceLinuxAccessACL(func(buf []byte) (int, error) {
				if buf == nil {
					return 32, nil
				}
				switch kind {
				case "lost":
					return 0, unix.ENODATA
				case "growth":
					return 33, nil
				default:
					return 0, nil
				}
			})
			if err == nil || present {
				t.Fatal("indeterminate ACL read treated as evidence")
			}
		})
	}
}
