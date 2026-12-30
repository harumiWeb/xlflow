package semanticrefs

import (
	"context"
	"fmt"
	"strings"

	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

// EnumSuggestion is positive spelling evidence, never a resolution result.
type EnumSuggestion struct {
	Name, Replacement, Expected, Procedure string
	Range                                  ast.Range
}

func (s EnumSuggestion) Message() string {
	return fmt.Sprintf("Possible typo %q. Did you mean %q for %s?", s.Name, s.Replacement, s.Expected)
}

// EnumSuggestions accepts only a direct Me.control.property assignment and a
// single bare read. No implicit receiver, call or computed index is inferred.
func (r FormValueResolver) EnumSuggestions(ctx context.Context, doc procedureir.DocumentIR) []EnumSuggestion {
	if r.DB == nil || !doc.OptionExplicit || !strings.EqualFold(doc.ModuleKind, "form") || doc.Parse.HasError || doc.Parse.HasMissing {
		return nil
	}
	project, ok := r.Project.(procedureir.SymbolResolver)
	form := r.Forms[strings.ToLower(doc.ModuleName)]
	if !ok || !project.Complete() || !form.Complete || !strings.EqualFold(form.Name, doc.ModuleName) {
		return nil
	}
	var out []EnumSuggestion
	var groups map[string][]string
	for _, proc := range doc.Procedures {
		if proc.Symbol.Recovered || len(proc.Symbol.ConditionalBranches) > 0 {
			continue
		}
		caller := procedureir.ProcedureRef{Name: proc.Symbol.Name, QualifiedName: proc.Symbol.QualifiedName, Kind: proc.Symbol.Kind}
		shadow := func(name string) bool {
			for _, d := range proc.Declarations {
				if strings.EqualFold(name, d.Name) {
					return true
				}
			}
			for _, param := range proc.Symbol.Parameters {
				if strings.EqualFold(name, param.Name) {
					return true
				}
			}
			return project.HasVisibleSourceName(procedureir.SymbolReference{Name: name, Module: doc.ModuleName, Caller: caller})
		}
		for _, stmt := range proc.Statements {
			if ctx.Err() != nil {
				return nil
			}
			if stmt.Kind != procedureir.StatementAssignment || stmt.Recovered || stmt.Value == nil || stmt.Target == nil || stmt.Value.Kind != procedureir.ExpressionIdentifier || stmt.Target.Kind != procedureir.ExpressionMember {
				continue
			}
			name := stmt.Value.Text
			receiver, property := proc.DotMember(stmt.TargetID)
			if receiver == nil {
				continue
			}
			root, control := proc.DotMember(receiver.ID)
			if root == nil || root.Kind != procedureir.ExpressionIdentifier || !strings.EqualFold(root.Text, "Me") {
				continue
			}
			if shadow(control.Text) {
				continue
			}
			typ, ok := r.DB.ResolveType(controlType(form, control.Text))
			if !ok || !strings.EqualFold(typ.Library, "MSForms") {
				continue
			}
			expected := enumProperty(typ, property.Text)
			enum, ok := r.DB.ResolveType(expected)
			if !ok || !strings.EqualFold(enum.Kind, "enum") || !strings.EqualFold(enum.Library, typ.Library) || shadow(name) || controlType(form, name) != "" || r.knownValue(name) {
				continue
			}
			if groups == nil {
				groups = make(map[string][]string)
				for _, bucket := range r.DB.ConstantCandidates {
					for _, c := range bucket {
						if c.EnumGroup == "" || !strings.EqualFold(c.Library, typ.Library) {
							continue
						}
						key := strings.ToLower(qualifiedEnumGroup(c))
						groups[key] = append(groups[key], c.Name)
					}
				}
			}
			candidate := uniqueSpelling(name, groups[strings.ToLower(enum.Name)])
			if candidate == "" || shadow(candidate) || controlType(form, candidate) != "" || len(r.DB.ResolveConstants(candidate)) != 1 {
				continue
			}
			if !r.matchesEnumWinner(candidate, enum) {
				continue
			}
			out = append(out, EnumSuggestion{Name: name, Replacement: candidate, Expected: expected, Procedure: proc.Symbol.Name, Range: stmt.Value.Range})
		}
	}
	return out
}

func qualifiedEnumGroup(c vbadb.ConstantInfo) string {
	if strings.Contains(c.EnumGroup, ".") {
		return c.EnumGroup
	}
	return c.Library + "." + c.EnumGroup
}

func (r FormValueResolver) matchesEnumWinner(name string, enum vbadb.TypeInfo) bool {
	if r.symbols == nil {
		// Ordinary portable projects have no reference inventory. Keep their
		// unique catalog positive without inferring anything about absence.
		return r.External == nil
	}
	// A unique catalog constant can still lose to an earlier global value.
	winner := r.symbols.Resolve(name, typedb.SymbolValue)
	return winner.State == typedb.Resolved && winner.Constant != nil &&
		strings.EqualFold(winner.Library, enum.Library) &&
		strings.EqualFold(winner.Constant.Library, enum.Library) &&
		strings.EqualFold(qualifiedEnumGroup(*winner.Constant), enum.Name)
}

func (r FormValueResolver) knownValue(name string) bool {
	if _, ok := r.DB.ResolveConstant(name); ok {
		return true
	}
	if _, ok := r.DB.ResolveGlobal(name); ok {
		return true
	}
	for _, guard := range r.DB.ValueNameGuards {
		if strings.EqualFold(guard.Name, name) {
			return true
		}
	}
	return r.External != nil && r.External(procedureir.SymbolReference{Name: name}).Status == procedureir.ResolutionExternal
}

func controlType(form userforms.Form, name string) string {
	for _, c := range form.Controls {
		if strings.EqualFold(name, c.Name) {
			return c.Type
		}
	}
	return ""
}

func enumProperty(typ vbadb.TypeInfo, name string) string {
	var expected string
	for _, p := range typ.Properties {
		if !strings.EqualFold(p.Name, name) {
			continue
		}
		if expected != "" || p.ReadOnly || len(p.Parameters) != 0 || p.ReturnType == "" {
			return ""
		}
		expected = p.ReturnType
	}
	return expected
}

func uniqueSpelling(name string, candidates []string) string {
	var match string
	for _, c := range candidates {
		if strings.EqualFold(c, name) {
			return ""
		}
		if similarSpelling(name, c) {
			if match != "" {
				return ""
			}
			match = c
		}
	}
	return match
}

// Require the library prefix and a long shared stem. Besides a single edit,
// allow one omitted CamelCase word, e.g. DropButton[When]Always.
func similarSpelling(name, candidate string) bool {
	a, b := strings.ToLower(name), strings.ToLower(candidate)
	if len(a) < 6 || len(b) < 6 || a[:2] != b[:2] || a == b {
		return false
	}
	i := 0
	for i < len(a) && i < len(b) && a[i] == b[i] {
		i++
	}
	if len(a) == len(b) {
		return a[i+1:] == b[i+1:]
	}
	if len(a) == len(b)+1 {
		return a[i+1:] == b[i:]
	}
	if len(b) == len(a)+1 {
		return b[i+1:] == a[i:]
	}
	if len(candidate) != len(b) || len(b) <= len(a) {
		return false
	}
	for start := 2; start <= i; start++ {
		end := start + len(b) - len(a)
		if !upper(candidate[start]) || (end < len(b) && !upper(candidate[end])) || b[end:] != a[start:] {
			continue
		}
		if !strings.ContainsAny(candidate[start+1:end], "ABCDEFGHIJKLMNOPQRSTUVWXYZ") {
			return true
		}
	}
	return false
}

func upper(c byte) bool { return c >= 'A' && c <= 'Z' }
