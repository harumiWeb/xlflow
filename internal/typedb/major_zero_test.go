package typedb

import "testing"

func TestProjectExplicitMajorZeroExactIdentity(t *testing.T) {
	for _, tc := range []struct {
		name                        string
		major, minor, lcid          int
		broken, covered, incomplete bool
		wantKnown, wantMissing      ResolutionState
	}{
		{"zero legacy coverage", 0, 0, 0, false, false, false, Resolved, Incomplete},
		{"zero authoritative coverage", 0, 0, 0, false, true, false, Resolved, Absent},
		{"different major", 1, 0, 0, false, true, false, Incomplete, Incomplete},
		{"different minor", 0, 1, 0, false, true, false, Incomplete, Incomplete},
		{"different locale", 0, 0, 1033, false, true, false, Incomplete, Incomplete},
		{"broken", 0, 0, 0, true, true, false, Incomplete, Incomplete},
		{"negative major", -1, 0, 0, false, true, false, Incomplete, Incomplete},
		{"incomplete inventory", 0, 0, 0, false, true, true, Resolved, Incomplete},
	} {
		t.Run(tc.name, func(t *testing.T) {
			dir := t.TempDir()
			published := Reference{Name: "TestLib", LibID: snapshotGUID, Major: 0}
			var coverage *NamespaceCoverage
			if tc.covered {
				coverage = &NamespaceCoverage{Types: true, Values: true, Evidence: "synthetic exact namespace"}
			}
			writeProjectMetadata(t, dir, published, `{"constants":[{"name":"KnownExternal","library":"TestLib","value":"1"}]}`, coverage)
			ref := published
			ref.Major, ref.Minor, ref.LCID, ref.Broken = tc.major, tc.minor, tc.lcid, tc.broken
			got, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: !tc.incomplete})
			if err != nil {
				t.Fatal(err)
			}
			for name, want := range map[string]ResolutionState{"KnownExternal": tc.wantKnown, "Missing": tc.wantMissing, "TestLib.Missing": tc.wantMissing} {
				if state := got.Symbols.Resolve(name, SymbolValue).State; state != want {
					t.Errorf("%s: %s want %s", name, state, want)
				}
			}
			if got.Complete != (tc.wantMissing == Absent) {
				t.Errorf("complete=%v", got.Complete)
			}
		})
	}
}

func TestReferenceMajorZeroMatcherBoundaries(t *testing.T) {
	a := Reference{Name: "TestLib", LibID: snapshotGUID}
	if !sameReference(a, a) {
		t.Error("explicit major zero rejected")
	}
	for _, change := range []func(*Reference){
		func(r *Reference) { r.Broken = true }, func(r *Reference) { r.Major = -1 },
		func(r *Reference) { r.Major = 1 }, func(r *Reference) { r.Minor = 1 },
		func(r *Reference) { r.LCID = 1033 }, func(r *Reference) { r.LibID = "" },
		func(r *Reference) { r.LibID = "{22222222-2222-3333-4444-555555555555}" }, func(r *Reference) { r.Name = "Other" },
	} {
		b := a
		change(&b)
		if sameReference(a, b) || sameReference(b, a) {
			t.Errorf("mismatched identity accepted: %+v", b)
		}
	}
	negative := a
	negative.Major = -1
	if sameReference(negative, negative) {
		t.Error("negative major identity accepted")
	}
	a.Minor, a.LCID = 7, 1033
	if !sameReference(a, a) {
		t.Error("exact major-zero nonzero minor/LCID identity rejected")
	}
}

func TestCapturedSnapshotMajorZeroPolicyUnchanged(t *testing.T) {
	dir := t.TempDir()
	m := writeSnapshot(t, dir, snapshotInventory(`"major":0,"minor":0,"lcid":0`))
	m.Libraries[0].Major = 0
	if err := WriteManifest(dir, m); err != nil {
		t.Fatal(err)
	}
	got, err := LoadCapturedSnapshot(dir)
	if err != nil {
		t.Fatal(err)
	}
	if got.Inventory.Complete || len(got.Inventory.References) != 0 || got.Metadata.Complete {
		t.Fatal("captured identity policy changed")
	}
	for _, name := range []string{"Known", "Miss"} {
		if got.Metadata.Symbols.Resolve(name, SymbolValue).State != Incomplete {
			t.Errorf("captured %s unexpectedly accepted", name)
		}
	}
}
