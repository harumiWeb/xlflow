package vbadb

import (
	"fmt"
	"math/rand"
	"reflect"
	"sort"
	"testing"
)

// Independent reference for the precomputed-key optimization: retain the old
// sort/dedup procedure and all raw-field tie breaks as a compatibility oracle.
func legacyConstantOrder(db *DB) []ConstantInfo {
	items := []ConstantInfo{}
	for _, bucket := range db.ConstantCandidates {
		items = append(items, bucket...)
	}
	if len(items) == 0 {
		for _, c := range db.Constants {
			items = append(items, c)
		}
	}
	sort.SliceStable(items, func(i, j int) bool { return legacyConstantLess(items[i], items[j]) })
	out := []ConstantInfo{}
	seen := map[string]bool{}
	for _, c := range items {
		key := constantIdentity(c)
		if !seen[key] {
			out = append(out, c)
			seen[key] = true
		}
	}
	return out
}

func legacyConstantLess(a, b ConstantInfo) bool {
	left := []string{constantIdentity(a), a.Library, a.EnumGroup, a.Name, a.Kind, a.Type, a.Value, a.Summary}
	right := []string{constantIdentity(b), b.Library, b.EnumGroup, b.Name, b.Kind, b.Type, b.Value, b.Summary}
	for i := range left {
		if left[i] != right[i] {
			return left[i] < right[i]
		}
	}
	return false
}

func TestAllConstantsListPreservesLegacyTiesDuplicatesAndOwnership(t *testing.T) {
	random := rand.New(rand.NewSource(42))
	base := []ConstantInfo{
		{Library: " EXAMPLE ", EnumGroup: "Group", Name: "Signal", Kind: "constant", Type: "Long", Value: "2", Summary: "B"},
		{Library: "example", EnumGroup: "group", Name: "signal", Kind: "constant", Type: "Integer", Value: "1", Summary: "A"},
		{Library: " EXAMPLE ", EnumGroup: "Group", Name: "Signal", Kind: "constant", Type: "Long", Value: "2", Summary: "A"},
		{Library: "Other", EnumGroup: "Group", Name: "Signal", Value: "2"},
		{Library: "Example", EnumGroup: "OtherGroup", Name: "Signal", Value: "2"},
	}
	// Conflicting raw-field variants of one folded identity exercise every
	// tie-break field, rather than letting normalization alone pick a winner.
	for i := 0; i < 127; i++ {
		library := []string{"Example", "EXAMPLE", " example "}[random.Intn(3)]
		group := []string{"Group", "GROUP", "group"}[random.Intn(3)]
		name := []string{"Signal", "SIGNAL", "signal"}[random.Intn(3)]
		base = append(base, ConstantInfo{Library: library, EnumGroup: group, Name: name, Kind: fmt.Sprint(random.Intn(3)), Type: fmt.Sprint(random.Intn(3)), Value: fmt.Sprint(random.Intn(3)), Summary: fmt.Sprint(random.Intn(3))})
	}
	for _, legacyMap := range []bool{false, true} {
		for attempt := 0; attempt < 30; attempt++ {
			db := New()
			for i, index := range random.Perm(len(base)) {
				c := base[index]
				if legacyMap {
					db.Constants[fmt.Sprint(i)] = c
				} else {
					db.ConstantCandidates[fmt.Sprint(i%2)] = append(db.ConstantCandidates[fmt.Sprint(i%2)], c)
				}
			}
			want := legacyConstantOrder(db)
			got := db.AllConstantsList()
			if !reflect.DeepEqual(want, got) {
				t.Fatalf("legacyMap=%t want=%+v got=%+v", legacyMap, want, got)
			}
			got[0].Name = "caller mutation"
			if !reflect.DeepEqual(want, db.AllConstantsList()) {
				t.Fatal("caller changed DB")
			}
		}
	}
}

func BenchmarkAllConstantsList(b *testing.B) {
	db := New()
	for i := 0; i < 10000; i++ {
		c := ConstantInfo{Library: fmt.Sprintf("Library%d", i%7), EnumGroup: fmt.Sprintf("Group%d", i%13), Name: fmt.Sprintf("Constant%d", i), Type: "Long", Value: fmt.Sprint(i)}
		key := fmt.Sprint(i % 64)
		db.ConstantCandidates[key] = append(db.ConstantCandidates[key], c)
	}
	for b.Loop() {
		if len(db.AllConstantsList()) != 10000 {
			b.Fatal("constant lost")
		}
	}
}
