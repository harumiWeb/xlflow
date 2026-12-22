package typedb

import (
	"bytes"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/vbadb"
)

// Reference identifies an actual project reference. Slice order is VBA reference
// priority. Versions match exactly, including an explicitly supplied major zero.
// Inventory adapters must preserve unknown versions as incomplete identities.
type Reference struct {
	Name   string `json:"name"`
	LibID  string `json:"libid"`
	Major  int    `json:"major"`
	Minor  int    `json:"minor"`
	LCID   int    `json:"lcid,omitempty"`
	Broken bool   `json:"broken,omitempty"`
}

// ReferenceInventory must come from the project, not from a metadata manifest.
// Complete says only that every reference is listed, including broken ones.
// Consumers must separately guard incomplete project/conditional binding.
type ReferenceInventory struct {
	References []Reference `json:"references"`
	Complete   bool        `json:"complete"`
}

// NamespaceCoverage is a producer assertion about one exact library/version
// output. Evidence names the audited extraction contract; SHA256 binds it to the
// output bytes. Legacy importers emit neither and cannot prove namespace absence.
// Without a contract, Values asserts ALL accessible global names. The explicit
// superset contract instead protects every possible value name with guards;
// misses outside that set can prove absence, but guard hits stay incomplete.
type NamespaceCoverage struct {
	Contract string `json:"contract,omitempty"`
	Types    bool   `json:"types"`
	Values   bool   `json:"values"`
	Evidence string `json:"evidence"`
	SHA256   string `json:"sha256"`
}

type SymbolKind string

const (
	SymbolAny   SymbolKind = "any"
	SymbolType  SymbolKind = "type"
	SymbolValue SymbolKind = "value"
)

type ResolutionState string

const (
	Resolved   ResolutionState = "resolved"
	Absent     ResolutionState = "absent"
	Incomplete ResolutionState = "incomplete"
)

type Resolution struct {
	State         ResolutionState
	Type          *vbadb.TypeInfo
	Constant      *vbadb.ConstantInfo
	Global        *vbadb.MemberInfo
	Library       string
	Reason        string
	referenceRank int
}

// SymbolResolver is an immutable index, safe for concurrent reads. Resolve does
// no I/O, no catalog scans and no COM/network calls. It resolves external symbols
// only; the caller owns shadowing and project binding before consulting it.
type SymbolResolver struct {
	valueGuards       map[string]bool
	types             map[string]Resolution
	values            map[string]Resolution
	namespaces        map[string]Resolution
	typesComplete     bool
	valuesComplete    bool
	qualifiedCoverage map[string]NamespaceCoverage
	inventoryComplete bool
	cacheKey          string
}

func (r *SymbolResolver) CacheKey() string {
	if r == nil {
		return ""
	}
	return r.cacheKey
}

func (r *SymbolResolver) Resolve(name string, kind SymbolKind) Resolution {
	if r == nil {
		return Resolution{State: Incomplete, Reason: "reference inventory unavailable"}
	}
	key := strings.ToLower(strings.TrimSpace(name))
	if kind != SymbolAny && kind != SymbolType && kind != SymbolValue {
		return Resolution{State: Incomplete, Reason: "unsupported symbol kind"}
	}
	if kind == SymbolAny {
		winner, found := r.values[key]
		if candidate, ok := r.types[key]; ok && (!found || candidate.referenceRank < winner.referenceRank) {
			winner, found = candidate, true
		}
		if !found {
			winner, found = r.namespaces[key]
		}
		if found {
			return cloneResolution(winner)
		}
	}
	if kind == SymbolValue {
		if result, ok := r.values[key]; ok {
			return cloneResolution(result)
		}
	}
	if kind == SymbolType {
		if result, ok := r.types[key]; ok {
			return cloneResolution(result)
		}
	}
	if kind != SymbolType && r.valueGuards[key] {
		return Resolution{State: Incomplete, Reason: "name is protected by the TypeLib value-name superset; no positive declaration was exported"}
	}
	complete := r.inventoryComplete
	coverage := NamespaceCoverage{Types: r.typesComplete, Values: r.valuesComplete}
	if prefix, _, qualified := strings.Cut(key, "."); qualified {
		var ok bool
		coverage, ok = r.qualifiedCoverage[prefix]
		complete = complete && ok
		// Arbitrary member/enum qualification is outside this library-level API.
		if strings.Count(key, ".") != 1 {
			complete = false
		}
	}
	if kind != SymbolValue {
		complete = complete && coverage.Types
	}
	if kind != SymbolType {
		complete = complete && coverage.Values
	}
	if complete {
		return Resolution{State: Absent, Reason: "all applicable external namespaces have explicit coverage"}
	}
	return Resolution{State: Incomplete, Reason: "reference inventory or applicable namespace coverage is incomplete"}
}

// PortableReferences is the bounded version selection for the curated baseline.
// These identities were recorded in the repository's Forms reference fixtures;
// they are not a claim of exhaustive coverage or universal Office compatibility.
func PortableReferences() []Reference {
	return []Reference{
		{Name: "VBA", LibID: "{000204EF-0000-0000-C000-000000000046}", Major: 4, Minor: 2},
		{Name: "Excel", LibID: "{00020813-0000-0000-C000-000000000046}", Major: 1, Minor: 9},
		{Name: "Office", LibID: "{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}", Major: 2, Minor: 8},
		{Name: "MSForms", LibID: "{0D452EE1-E08F-101A-852E-02608C4D0BB4}", Major: 2, Minor: 0},
	}
}

// LoadForProject selects only referenced libraries and prefers exact applicable
// generated outputs. The legacy LoadForRuntime API retains its historical overlay
// behavior; its Complete field describes artifact health, NOT namespace coverage.
func LoadForProject(dir string, inventory ReferenceInventory) (LoadResult, error) {
	return loadForProject(dir, inventory, os.ReadFile)
}

func loadForProject(dir string, inventory ReferenceInventory, readFile func(string) ([]byte, error)) (LoadResult, error) {
	return loadForProjectPolicy(dir, inventory, readFile, false)
}

// LoadEmbeddedForProject selects only applicable embedded reference metadata.
// It never resolves, enumerates or reads a generated cache directory.
func LoadEmbeddedForProject(inventory ReferenceInventory) (LoadResult, error) {
	return loadForProjectPolicy("", inventory, nil, true)
}

func loadForProjectPolicy(dir string, inventory ReferenceInventory, readFile func(string) ([]byte, error), embeddedOnly bool) (LoadResult, error) {
	var resolved string
	if !embeddedOnly {
		var err error
		resolved, err = ResolveDir(dir)
		if err != nil {
			return LoadResult{}, err
		}
	}
	builtin, err := vbadb.LoadBuiltin()
	if err != nil {
		return LoadResult{}, err
	}
	result := LoadResult{DB: vbadb.New(), GeneratedDir: resolved}
	r := &SymbolResolver{
		valueGuards: map[string]bool{},
		types:       map[string]Resolution{}, values: map[string]Resolution{}, namespaces: map[string]Resolution{},
		qualifiedCoverage: map[string]NamespaceCoverage{}, inventoryComplete: inventory.Complete,
		typesComplete: inventory.Complete && len(inventory.References) > 0, valuesComplete: inventory.Complete && len(inventory.References) > 0,
	}
	var manifestBody []byte
	manifestErr := os.ErrNotExist
	if !embeddedOnly {
		manifestBody, manifestErr = readFile(ManifestPath(resolved))
	} else {
		result.Warnings = append(result.Warnings, "portable-only: generated metadata is disabled; embedded reference namespaces may be incomplete")
	}
	var manifest Manifest
	if manifestErr == nil {
		manifestErr = json.Unmarshal(manifestBody, &manifest)
	}
	compatible := manifestErr == nil && len(manifestCompatibilityWarnings(manifest)) == 0
	if manifestErr != nil && !os.IsNotExist(manifestErr) {
		result.Warnings = append(result.Warnings, "generated TypeLib manifest could not be loaded: "+manifestErr.Error())
	} else if manifestErr == nil && !compatible {
		result.Warnings = append(result.Warnings, manifestCompatibilityWarnings(manifest)...)
	}
	// Hash decoded content and selection state, never absolute cache paths or mtimes.
	identity := sha256.New()
	encoded, _ := json.Marshal(inventory)
	identity.Write(encoded)
	for rank, ref := range inventory.References {
		// Apply the same name normalization to selection, extraction and indexing.
		ref.Name = strings.TrimSpace(ref.Name)
		library := vbadb.New()
		coverage := NamespaceCoverage{}
		portable := false
		for _, candidate := range PortableReferences() {
			if sameReference(ref, candidate) {
				library = builtin.Library(candidate.Name)
				portable = true
				break
			}
		}
		local := false
		var preferredConstants *vbadb.DB
		if compatible {
			for _, entry := range manifest.Libraries {
				if !sameReference(ref, Reference{Name: entry.Name, LibID: entry.LibID, Major: entry.Major, Minor: entry.Minor, LCID: entry.LCID}) {
					continue
				}
				path, safe := projectOutputPath(resolved, entry.Output)
				if !safe {
					result.Warnings = append(result.Warnings, "generated TypeLib output is outside its manifest directory: "+entry.Output)
					break
				}
				body, readErr := readFile(path)
				if readErr != nil {
					result.Warnings = append(result.Warnings, "generated TypeLib output is unavailable: "+entry.Output)
					break
				}
				digest := sha256.Sum256(body)
				if integrityErr := validateOutputDigest(manifest, entry, body); integrityErr != nil {
					result.Warnings = append(result.Warnings, integrityErr.Error())
					break
				}
				generated := vbadb.New()
				if err := generated.MergeJSON(body); err != nil {
					result.Warnings = append(result.Warnings, "generated type database could not be loaded: "+err.Error())
					break
				}
				generated = generated.LibraryOutput(ref.Name)
				preferredConstants = generated
				// Replace matching entries while retaining portable positives omitted
				// by older exporters. A complete namespace assertion cannot be mixed
				// with portable additions, so explicit covered outputs stand alone.
				if c := entry.NamespaceCoverage; c != nil && (c.Contract == "" || (c.Contract == "typelib-value-name-superset-v1" && generated.GeneratedSchema == 2 && len(generated.ValueNameGuards) > 0)) && strings.TrimSpace(c.Evidence) != "" && strings.EqualFold(c.SHA256, hex.EncodeToString(digest[:])) {
					coverage = *c
					if c.Contract == "typelib-value-name-superset-v1" {
						coverage.Types = false // This extraction contract never proves type coverage.
					}
					if (c.Types || c.Values) && c.Contract != "typelib-value-name-superset-v1" {
						library = vbadb.New()
					}
				}
				library.Merge(generated)
				identity.Write(body)
				meta, _ := json.Marshal(entry)
				identity.Write(meta)
				result.GeneratedFiles = append(result.GeneratedFiles, path)
				result.Generated = true
				local = true
				break
			}
		}
		if !portable && !local {
			result.Warnings = append(result.Warnings, fmt.Sprintf("reference %s %d.%d has no applicable metadata; resolution is incomplete", ref.Name, ref.Major, ref.Minor))
		}
		if !coverage.Types || !coverage.Values {
			result.Warnings = append(result.Warnings, fmt.Sprintf("reference %s namespace coverage is partial (types=%t, values=%t); only covered namespace misses outside name guards can prove absence", ref.Name, coverage.Types, coverage.Values))
		}
		r.typesComplete = r.typesComplete && coverage.Types
		r.valuesComplete = r.valuesComplete && coverage.Values
		key := strings.ToLower(strings.TrimSpace(ref.Name))
		if key != "" {
			if previous, duplicate := r.qualifiedCoverage[key]; duplicate {
				coverage.Types = coverage.Types && previous.Types
				coverage.Values = coverage.Values && previous.Values
			}
			r.qualifiedCoverage[key] = coverage
			if portable || local {
				if _, exists := r.namespaces[key]; !exists {
					r.namespaces[key] = Resolution{State: Resolved, Library: ref.Name, referenceRank: rank}
				}
			}
		}
		r.index(library, ref.Name, rank, preferredConstants)
		// Keep first-reference precedence in the compatibility DB as well.
		combined := vbadb.New()
		combined.Merge(library)
		combined.Merge(result.DB)
		result.DB = combined
		encoded, _ := json.Marshal(library)
		identity.Write(encoded)
	}
	if !inventory.Complete {
		result.Warnings = append(result.Warnings, "project reference inventory is incomplete; external lookup misses cannot prove undeclared identifiers")
	}
	if compatible && result.Generated {
		current, err := readFile(ManifestPath(resolved))
		if err != nil || !bytes.Equal(manifestBody, current) {
			// The publisher removes the old manifest before writing new outputs.
			// Discard the entire mixed snapshot, retaining only portable positives.
			fallback, fallbackErr := loadForProject(dir, inventory, func(path string) ([]byte, error) {
				if path == ManifestPath(resolved) {
					return nil, os.ErrNotExist
				}
				return readFile(path)
			})
			fallback.Warnings = append(fallback.Warnings, "generated TypeLib manifest changed during loading; generated metadata was discarded")
			return fallback, fallbackErr
		}
	}
	result.Complete = r.typesComplete && r.valuesComplete
	r.cacheKey = hex.EncodeToString(identity.Sum(nil))
	result.Symbols = r
	return result, nil
}

func sameReference(a, b Reference) bool {
	return !a.Broken && !b.Broken && strings.EqualFold(strings.TrimSpace(a.Name), strings.TrimSpace(b.Name)) &&
		strings.Trim(strings.ToLower(strings.TrimSpace(a.LibID)), "{}") == strings.Trim(strings.ToLower(strings.TrimSpace(b.LibID)), "{}") &&
		strings.TrimSpace(a.Name) != "" && validReferenceGUID(a.LibID) && validReferenceGUID(b.LibID) &&
		a.Major >= 0 && a.Minor >= 0 && a.LCID >= 0 && a.Major == b.Major && a.Minor == b.Minor && a.LCID == b.LCID
}

func projectOutputPath(dir, output string) (string, bool) {
	if strings.TrimSpace(output) == "" || filepath.IsAbs(output) {
		return "", false
	}
	clean := filepath.Clean(output)
	if clean == ".." || strings.HasPrefix(clean, ".."+string(filepath.Separator)) {
		return "", false
	}
	return filepath.Join(dir, clean), true
}

func isGenerationOutput(path string) bool {
	name := strings.ToLower(filepath.Base(path))
	const suffix = ".generated.json"
	if !strings.HasSuffix(name, suffix) {
		return false
	}
	stem := strings.TrimSuffix(name, suffix)
	separator := strings.LastIndex(stem, ".")
	if separator < 1 || len(stem[separator+1:]) != 32 {
		return false
	}
	_, err := hex.DecodeString(stem[separator+1:])
	return err == nil
}

func (r *SymbolResolver) index(db *vbadb.DB, library string, rank int, preferred ...*vbadb.DB) {
	for _, guard := range db.ValueNameGuards {
		key := strings.ToLower(strings.TrimSpace(guard.Name))
		r.valueGuards[key] = true
		r.valueGuards[strings.ToLower(library)+"."+key] = true
	}
	put := func(index map[string]Resolution, name string, resolution Resolution) {
		key := strings.ToLower(strings.TrimSpace(name))
		if key == "" {
			return
		}
		if _, exists := index[key]; !exists {
			resolution.referenceRank = rank
			index[key] = cloneResolution(resolution)
		}
	}
	indexTypes := func(typeNames []string) {
		for _, name := range typeNames {
			typ := db.Types[strings.ToLower(strings.TrimSpace(name))]
			resolution := Resolution{State: Resolved, Type: &typ, Library: library}
			put(r.types, typ.Name, resolution)
		}
		// Install all literal canonical keys before any synthesized spelling.
		for _, name := range typeNames {
			typ := db.Types[strings.ToLower(strings.TrimSpace(name))]
			resolution := Resolution{State: Resolved, Type: &typ, Library: library}
			if !strings.Contains(typ.Name, ".") {
				put(r.types, library+"."+typ.Name, resolution)
			}
			_, short, _ := strings.Cut(typ.Name, ".")
			put(r.types, short, resolution)
		}
	}
	if len(preferred) > 0 && preferred[0] != nil {
		indexTypes(preferred[0].TypeNames())
	}
	typeNames := db.TypeNames()
	indexTypes(typeNames)
	// Canonical declarations win over aliases within a reference. Existing
	// entries from an earlier reference keep their priority in every phase.
	indexAliases := func(source *vbadb.DB) {
		for _, name := range source.TypeNames() {
			key := strings.ToLower(strings.TrimSpace(name))
			typ := db.Types[key]
			resolution := Resolution{State: Resolved, Type: &typ, Library: library}
			for _, alias := range source.Types[key].Aliases {
				put(r.types, alias, resolution)
				if !strings.Contains(alias, ".") {
					put(r.types, library+"."+alias, resolution)
				}
			}
		}
	}
	if len(preferred) > 0 && preferred[0] != nil {
		indexAliases(preferred[0])
	}
	indexAliases(db)
	// Complete the generated value pass before any retained portable value,
	// including members of global types. Existing earlier-reference entries win.
	indexValues := func(values *vbadb.DB) {
		for _, name := range values.TypeNames() {
			typ := values.Types[strings.ToLower(strings.TrimSpace(name))]
			if typ.GlobalNamespace {
				for _, member := range typ.Members() {
					resolution := Resolution{State: Resolved, Global: &member, Library: library}
					put(r.values, member.Name, resolution)
					put(r.values, library+"."+member.Name, resolution)
				}
			}
		}
		for _, constant := range values.AllConstantsList() {
			resolution := Resolution{State: Resolved, Constant: &constant, Library: library}
			put(r.values, constant.Name, resolution)
			put(r.values, library+"."+constant.Name, resolution)
			if constant.EnumGroup != "" {
				group := constant.EnumGroup
				if prefix, short, qualified := strings.Cut(group, "."); qualified && strings.EqualFold(prefix, library) {
					group = short
				}
				put(r.values, group+"."+constant.Name, resolution)
				put(r.values, library+"."+group+"."+constant.Name, resolution)
			}
		}
		for _, global := range values.GlobalsList() {
			resolution := Resolution{State: Resolved, Global: &global, Library: library}
			put(r.values, global.Name, resolution)
			put(r.values, library+"."+global.Name, resolution)
		}
	}
	if len(preferred) > 0 && preferred[0] != nil {
		indexValues(preferred[0])
	}
	indexValues(db)
}

// cloneResolution separates both caller-owned DB data and returned declarations
// from the immutable resolver, including every nested mutable metadata slice.
func cloneResolution(result Resolution) Resolution {
	if result.Type != nil {
		typ := *result.Type
		typ.Aliases = append([]string(nil), typ.Aliases...)
		typ.AssignableTo = append([]string(nil), typ.AssignableTo...)
		typ.Properties = cloneMembers(typ.Properties)
		typ.Methods = cloneMembers(typ.Methods)
		typ.Events = cloneMembers(typ.Events)
		result.Type = &typ
	}
	if result.Constant != nil {
		c := *result.Constant
		result.Constant = &c
	}
	if result.Global != nil {
		g := *result.Global
		g.Parameters = append([]vbadb.ParamInfo(nil), g.Parameters...)
		result.Global = &g
	}
	return result
}

func cloneMembers(members []vbadb.MemberInfo) []vbadb.MemberInfo {
	out := append([]vbadb.MemberInfo(nil), members...)
	for i := range out {
		out[i].Parameters = append([]vbadb.ParamInfo(nil), out[i].Parameters...)
	}
	return out
}
