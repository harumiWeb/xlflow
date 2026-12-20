package vbadb

import "strings"

// Library scopes a mixed curated DB to a library. Its legacy unattributed
// globals are associated through known return types; this projection must not
// establish global namespace coverage for arbitrary generated outputs.
func (db *DB) Library(name string) *DB {
	return db.library(name, false)
}

// LibraryOutput scopes an output whose global declarations belong to the named
// library, as established by its applicable per-library manifest entry. Global
// ownership is independent of return type, which can be primitive or external.
// Do not use this method on a mixed-library output without declaration ownership.
func (db *DB) LibraryOutput(name string) *DB {
	return db.library(name, true)
}

func (db *DB) library(name string, declaredGlobals bool) *DB {
	out := New()
	if db == nil {
		return out
	}
	name = strings.TrimSpace(name)
	out.GeneratedSchema = db.GeneratedSchema
	data := fileData{GlobalValues: map[string]string{}, ProgIDs: map[string]string{}}
	for _, guard := range db.ValueNameGuards {
		if strings.EqualFold(strings.TrimSpace(guard.Library), name) {
			data.ValueNameGuards = append(data.ValueNameGuards, guard)
		}
	}
	for _, key := range db.TypeNames() {
		typ := db.Types[fold(key)]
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
		if typ, ok := db.ResolveType(typName); declaredGlobals || (ok && strings.EqualFold(typ.Library, name)) {
			data.GlobalValues[db.GlobalNames[key]] = typName
		}
	}
	for key, typName := range db.ProgIDs {
		if typ, ok := db.ResolveType(typName); ok && strings.EqualFold(typ.Library, name) {
			data.ProgIDs[db.ProgIDNames[key]] = typName
		}
	}
	out.MergeData(data)
	// In this one-library projection canonical spellings outrank aliases,
	// regardless of the declaration names' sorted enumeration order.
	for key, typ := range out.Types {
		out.Aliases[key] = typ.Name
	}
	shortNames := map[string]bool{}
	for _, name := range out.TypeNames() {
		typ := out.Types[fold(name)]
		_, short, _ := strings.Cut(typ.Name, ".")
		key := fold(short)
		if key == "" || shortNames[key] {
			continue
		}
		shortNames[key] = true
		if _, canonical := out.Types[key]; !canonical {
			out.Aliases[key] = typ.Name
		}
	}
	return out
}

// Merge overlays another DB using the existing JSON merge rules.
func (db *DB) Merge(other *DB) {
	if db == nil || other == nil {
		return
	}
	data := fileData{Constants: other.AllConstantsList(), GlobalValues: map[string]string{}, ProgIDs: map[string]string{}}
	data.ValueNameGuards = other.ValueNameGuards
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
		typ := other.Types[fold(key)]
		data.Types = append(data.Types, typ)
	}
	for key, typ := range other.GlobalValues {
		data.GlobalValues[other.GlobalNames[key]] = typ
	}
	for key, typ := range other.ProgIDs {
		data.ProgIDs[other.ProgIDNames[key]] = typ
	}
	db.MergeData(data)
	// Enumeration order must not select different short-name winners when a
	// previously combined DB is overlaid again.
	for key, canonical := range other.Aliases {
		db.Aliases[key] = canonical
	}
	for key, constant := range other.Constants {
		db.Constants[key] = constant
	}
}
