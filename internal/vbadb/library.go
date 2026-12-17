package vbadb

import "strings"

// Library returns an independent library-scoped DB. Unattributed data is not
// assumed to belong to a project reference. Legacy DB lookup remains unchanged.
func (db *DB) Library(name string) *DB {
	out := New()
	if db == nil {
		return out
	}
	data := fileData{GlobalValues: map[string]string{}, ProgIDs: map[string]string{}}
	for _, key := range db.TypeNames() {
		typ, _ := db.ResolveType(key)
		if strings.EqualFold(typ.Library, name) {
			data.Types = append(data.Types, typ)
		}
	}
	for _, c := range db.AllConstantsList() {
		if strings.EqualFold(c.Library, name) {
			data.Constants = append(data.Constants, c)
		}
	}
	for key, typName := range db.GlobalValues {
		if typ, ok := db.ResolveType(typName); ok && strings.EqualFold(typ.Library, name) {
			data.GlobalValues[db.GlobalNames[key]] = typName
		}
	}
	for key, typName := range db.ProgIDs {
		if typ, ok := db.ResolveType(typName); ok && strings.EqualFold(typ.Library, name) {
			data.ProgIDs[db.ProgIDNames[key]] = typName
		}
	}
	out.MergeData(data)
	return out
}

// Merge overlays another DB using the existing JSON merge rules.
func (db *DB) Merge(other *DB) {
	if db == nil || other == nil {
		return
	}
	data := fileData{Constants: other.AllConstantsList(), GlobalValues: map[string]string{}, ProgIDs: map[string]string{}}
	// MergeJSON preserves historical first-candidate ambiguity behavior. An
	// explicit DB overlay replaces the same library/enum/name identity instead.
	for _, c := range data.Constants {
		key := fold(c.Name)
		candidates := db.ConstantCandidates[key]
		kept := make([]ConstantInfo, 0, len(candidates))
		for _, existing := range candidates {
			if constantIdentity(existing) != constantIdentity(c) {
				kept = append(kept, existing)
			}
		}
		db.ConstantCandidates[key] = kept
	}
	for _, key := range other.TypeNames() {
		typ, _ := other.ResolveType(key)
		data.Types = append(data.Types, typ)
	}
	for key, typ := range other.GlobalValues {
		data.GlobalValues[other.GlobalNames[key]] = typ
	}
	for key, typ := range other.ProgIDs {
		data.ProgIDs[other.ProgIDNames[key]] = typ
	}
	db.MergeData(data)
}
