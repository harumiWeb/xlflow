// Package semanticrefs adapts the explicit project reference inventory to the
// shared semantic IR. It performs no Excel, COM or network operations.
package semanticrefs

import (
	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

func Inventory(cfg config.SemanticConfig) typedb.ReferenceInventory {
	refs := make([]typedb.Reference, len(cfg.References))
	for i, ref := range cfg.References {
		refs[i] = typedb.Reference{Name: ref.Name, LibID: ref.LibID, Major: ref.Major, Minor: ref.Minor, LCID: ref.LCID, Broken: ref.Broken}
	}
	return typedb.ReferenceInventory{References: refs, Complete: cfg.ReferencesComplete}
}

// Load preserves the historical type/member capability when no reference
// inventory was authored. That compatibility database cannot prove absence.
func Load(dir string, cfg config.SemanticConfig) (typedb.LoadResult, error) {
	return LoadWithPolicy(dir, cfg, false)
}

// LoadWithPolicy shares the check/startup selection. Portable-only never opens
// generated metadata, including when an otherwise applicable cache exists.
func LoadWithPolicy(dir string, cfg config.SemanticConfig, portableOnly bool) (typedb.LoadResult, error) {
	if portableOnly {
		if len(cfg.References) == 0 && !cfg.ReferencesComplete {
			result, err := typedb.LoadEmbedded()
			result.Warnings = append(result.Warnings, "project reference inventory is not configured; expression-reference VB029 coverage is incomplete")
			return result, err
		}
		return typedb.LoadEmbeddedForProject(Inventory(cfg))
	}
	if len(cfg.References) == 0 && !cfg.ReferencesComplete {
		result, err := typedb.LoadForRuntime(dir)
		if err == nil {
			result.Warnings = append(result.Warnings, "project reference inventory is not configured; expression-reference VB029 coverage is incomplete")
		}
		return result, err
	}
	result, err := typedb.LoadForProject(dir, Inventory(cfg))
	if err == nil && !result.Complete && len(result.Warnings) == 0 {
		result.Warnings = append(result.Warnings, "applicable reference namespaces are incomplete; expression-reference VB029 coverage is incomplete")
	}
	return result, err
}

func Resolver(project procedureir.Resolver, symbols *typedb.SymbolResolver) procedureir.ValueResolver {
	if symbols == nil {
		return procedureir.ValueResolver{Project: project}
	}
	return procedureir.ValueResolver{Project: project, External: func(ref procedureir.SymbolReference) procedureir.SymbolResolution {
		kind := typedb.SymbolValue
		if ref.Receiver {
			kind = typedb.SymbolAny
		}
		result := symbols.Resolve(ref.Name, kind)
		status := procedureir.ResolutionIncomplete
		switch result.State {
		case typedb.Resolved:
			status = procedureir.ResolutionExternal
		case typedb.Absent:
			status = procedureir.ResolutionUndeclared
		}
		return procedureir.SymbolResolution{Status: status, Scope: procedureir.ScopeUnresolved}
	}}
}
