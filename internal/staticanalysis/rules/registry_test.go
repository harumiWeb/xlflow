package rules

import (
	"reflect"
	"sort"
	"strings"
	"testing"
)

func TestRegistryContainsEveryProductionDiagnostic(t *testing.T) {
	want := strings.Fields(`
VB001 VB002 VB003 VB004 VB005 VB006 VB007 VB008 VB009 VB010 VB011 VB012 VB013 VB014 VB015
VB018 VB019 VB020 VB021 VB022 VB023 VB026 VB027 VB028 VB029 VB030 VB031 VB032 VB033 VB034
VB035 VB036 VB037 VB038 VB039 VB040 VB041 VB042 VB043 VB044 VB045 VB046 VB047 VB048 VB049 VB050 VB051 VB052 VB053 VB054 VB055 VB056 VB057 VB058 VB059 VB060 VB061 VB062 VB063 VB064 VB065 VB066 VB067 VB068 VB069 VB070 VB071 VB072 VB073 VB074 VB075 VB076 VB077 VB078 VB079 VB080 VB081 VB082 VB083 VB084 VB085 VB086 VB087 VB088 VB089 VB090 VB091 VB092 VB093
VBA101 VBA102 VBA103 VBA104 VBA105 VBA106 VBA201 VBA202 VBA203 VBA204 VBA205 VBA206 VBA207
VBA208 VBA209 VBA210 VBA211 VBA212 VBA213 VBA214 VBA215 VBA216 VBA217 VBA218 VBA219 VBA220 VBA221 VBA222 VBA223 VBA224 VBA225 VBA226 VBA227 VBA228 VBA229
VBA230 VBA231 VBA232 VBA233 VBA234 VBA235 VBA236 VBA237 VBA238 VBA239 VBA240 VBA241 VBA242 VBA243 VBA244 VBA245 VBA246 VBA247 VBA248 VBA249 VBA250 VBA251 VBA252 VBA253 VBA254 VBA255 VBA256 VBA257 VBA258 VBA259 VBA260 VBA261 VBA262 VBA265 VBA266 VBA267 VBA268 VBA269 VBA270 VBA271 VBA272 VBA273 VBA274 VBA275 VBA276 VBA277 VBA278 VBA279 VBA280 VBA281 VBA282 VBA283`)
	gotRules := All()
	got := make([]string, len(gotRules))
	for i, rule := range gotRules {
		got[i] = rule.ID
	}
	if !reflect.DeepEqual(got, want) {
		t.Fatalf("registry IDs differ\n got: %v\nwant: %v", got, want)
	}
	if _, ok := Lookup("VBA000"); ok {
		t.Fatal("synthetic VBA000 must not be registered")
	}
}

func TestRegistrySnapshotsAreSortedAndDefensive(t *testing.T) {
	all := All()
	if !sort.SliceIsSorted(all, func(i, j int) bool { return all[i].ID < all[j].ID }) {
		t.Fatal("All is not sorted by ID")
	}
	original := all[0]
	originalSeverity := original.SupportedSeverities[0]
	all[0].ID = "VB999"
	got, ok := Lookup(original.ID)
	if !ok || !reflect.DeepEqual(got, original) {
		t.Fatalf("caller mutated registry through All: %+v, %v", got, ok)
	}

	catalog := CatalogSnapshot()
	if catalog.SchemaVersion != SchemaVersion || len(catalog.Items) != len(All()) {
		t.Fatalf("unexpected catalog snapshot: %+v", catalog)
	}
	catalog.Items[0].Title = "changed"
	catalog.Items[0].Surfaces[0] = SurfaceLSP
	catalog.Items[0].SupportedSeverities[0] = SeverityError
	if got, _ := Lookup(original.ID); got.Title == "changed" {
		t.Fatal("caller mutated registry through CatalogSnapshot")
	}
	if got, _ := Lookup(original.ID); got.Surfaces[0] == SurfaceLSP || got.SupportedSeverities[0] != originalSeverity {
		t.Fatal("caller mutated registry metadata slices through CatalogSnapshot")
	}
}

func TestLookupAndFamilyFiltering(t *testing.T) {
	rule, ok := Lookup("  vba211 ")
	if !ok || rule.ID != "VBA211" || rule.Family != FamilyAnalyze || !rule.PreflightBlocking || rule.InlineSuppressible {
		t.Fatalf("unexpected lookup result: %+v, %v", rule, ok)
	}
	mismatch, ok := Lookup("VBA216")
	if !ok || mismatch.DefaultSeverity != SeverityError || !mismatch.PreflightBlocking || mismatch.InlineSuppressible || !mismatch.Realtime {
		t.Fatalf("unexpected VBA216 metadata: %+v, %v", mismatch, ok)
	}
	byRef, ok := Lookup("VBA206")
	if !ok || byRef.EvidenceClass != EvidenceRuntimeSafety || byRef.CompileEquivalent || byRef.DefaultSeverity != SeverityWarning || byRef.PreflightBlocking || !byRef.InlineSuppressible || !byRef.Realtime || byRef.Scope != ScopeInterprocedural || byRef.Precision != PrecisionHigh || !byRef.DefaultEnabled || byRef.Category != "runtime-safety" {
		t.Fatalf("unexpected VBA206 metadata: %+v, %v", byRef, ok)
	}
	setScalar, ok := Lookup("VB037")
	if !ok || setScalar.EvidenceClass != EvidenceCompileEquivalent || !setScalar.CompileEquivalent || setScalar.DefaultSeverity != SeverityError || !setScalar.PreflightBlocking || setScalar.InlineSuppressible || !reflect.DeepEqual(setScalar.SupportedSeverities, []RuleSeverity{SeverityError}) {
		t.Fatalf("unexpected VB037 metadata: %+v, %v", setScalar, ok)
	}
	argumentBinding, ok := Lookup("VB045")
	if !ok || argumentBinding.EvidenceClass != EvidenceCompileEquivalent || !argumentBinding.CompileEquivalent || argumentBinding.DefaultSeverity != SeverityError || !argumentBinding.PreflightBlocking || argumentBinding.InlineSuppressible || !reflect.DeepEqual(argumentBinding.Surfaces, []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}) {
		t.Fatalf("unexpected VB045 metadata: %+v, %v", argumentBinding, ok)
	}
	for _, id := range []string{"VB046", "VB047"} {
		declarationRule, found := Lookup(id)
		if !found || declarationRule.Family != FamilyLint || declarationRule.Category != CategoryCorrectness || declarationRule.EvidenceClass != EvidenceCompileEquivalent || !declarationRule.CompileEquivalent || declarationRule.DefaultSeverity != SeverityError || !reflect.DeepEqual(declarationRule.SupportedSeverities, []RuleSeverity{SeverityError}) || !reflect.DeepEqual(declarationRule.Surfaces, []RuleSurface{SurfaceLint, SurfaceLSP}) || !declarationRule.DefaultEnabled || declarationRule.Scope != ScopeFileLocal || !declarationRule.Realtime || declarationRule.Precision != PrecisionHigh || declarationRule.Configurable || declarationRule.ConfigurationKey != "" || declarationRule.InlineSuppressible || !declarationRule.PreflightBlocking || declarationRule.FixAvailable {
			t.Errorf("unexpected %s metadata: %+v, %v", id, declarationRule, found)
		}
	}
	for _, tc := range []struct {
		id       string
		scope    RuleScope
		surfaces []RuleSurface
	}{
		{id: "VB048", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP}},
		{id: "VB049", scope: ScopeFileLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP}},
		{id: "VB050", scope: ScopeFileLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP}},
		{id: "VB051", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP}},
		{id: "VB052", scope: ScopeInterprocedural, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}},
		{id: "VB053", scope: ScopeInterprocedural, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}},
		{id: "VB054", scope: ScopeInterprocedural, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}},
		{id: "VB055", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}},
		{id: "VB056", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}},
		{id: "VB057", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}},
		{id: "VB058", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}},
		{id: "VB059", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP}},
		{id: "VB060", scope: ScopeProjectWide, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}},
		{id: "VB061", scope: ScopeFileLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP, SurfaceAnalyze}},
		{id: "VB062", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP}},
		{id: "VB063", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP}},
		{id: "VB064", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP}},
		{id: "VB065", scope: ScopeProcedureLocal, surfaces: []RuleSurface{SurfaceLint, SurfaceLSP}},
	} {
		rule, found := Lookup(tc.id)
		if !found || rule.Family != FamilyLint || rule.Category != CategoryCorrectness || rule.EvidenceClass != EvidenceCompileEquivalent || !rule.CompileEquivalent || rule.DefaultSeverity != SeverityError || !reflect.DeepEqual(rule.SupportedSeverities, []RuleSeverity{SeverityError}) || !reflect.DeepEqual(rule.Surfaces, tc.surfaces) || !rule.DefaultEnabled || rule.Scope != tc.scope || !rule.Realtime || rule.Precision != PrecisionHigh || rule.Configurable || rule.ConfigurationKey != "" || rule.InlineSuppressible || !rule.PreflightBlocking || rule.FixAvailable {
			t.Errorf("unexpected %s metadata: %+v, %v", tc.id, rule, found)
		}
	}
	byRefMismatch, ok := Lookup("VBA228")
	if !ok || byRefMismatch.EvidenceClass != EvidenceCompileEquivalent || !byRefMismatch.CompileEquivalent || byRefMismatch.DefaultSeverity != SeverityError || !byRefMismatch.PreflightBlocking || byRefMismatch.InlineSuppressible || byRefMismatch.Configurable {
		t.Fatalf("unexpected VBA228 metadata: %+v, %v", byRefMismatch, ok)
	}
	localType, ok := Lookup("VBA229")
	if !ok || localType.Family != FamilyAnalyze || localType.EvidenceClass != EvidenceCompileEquivalent || !localType.CompileEquivalent || localType.DefaultSeverity != SeverityError || !reflect.DeepEqual(localType.SupportedSeverities, []RuleSeverity{SeverityError}) || !reflect.DeepEqual(localType.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) || !localType.DefaultEnabled || !localType.PreflightBlocking || localType.InlineSuppressible || localType.Configurable || !localType.Realtime || localType.Scope != ScopeProcedureLocal || localType.Precision != PrecisionHigh || localType.Category != CategoryTypeSafety {
		t.Fatalf("unexpected VBA229 metadata: %+v, %v", localType, ok)
	}
	unstable, ok := Lookup("VBA217")
	if !ok || unstable.DefaultSeverity != SeverityWarning || unstable.PreflightBlocking || !unstable.InlineSuppressible || !unstable.Realtime || unstable.Precision != PrecisionMedium {
		t.Fatalf("unexpected VBA217 metadata: %+v, %v", unstable, ok)
	}
	failureContract, ok := Lookup("VBA218")
	if !ok || failureContract.DefaultSeverity != SeverityWarning || failureContract.PreflightBlocking || !failureContract.InlineSuppressible || !failureContract.Realtime || failureContract.Scope != ScopeInterprocedural || failureContract.Precision != PrecisionHigh {
		t.Fatalf("unexpected VBA218 metadata: %+v, %v", failureContract, ok)
	}
	resourceLeaks, ok := Lookup("VBA219")
	if !ok || resourceLeaks.DefaultSeverity != SeverityWarning || resourceLeaks.PreflightBlocking || !resourceLeaks.InlineSuppressible || !resourceLeaks.Realtime || resourceLeaks.Scope != ScopeProcedureLocal || resourceLeaks.Precision != PrecisionHigh {
		t.Fatalf("unexpected VBA219 metadata: %+v, %v", resourceLeaks, ok)
	}
	eventReentry, ok := Lookup("VBA220")
	if !ok || eventReentry.DefaultSeverity != SeverityWarning || eventReentry.PreflightBlocking || !eventReentry.InlineSuppressible || eventReentry.Realtime || eventReentry.Scope != ScopeInterprocedural || eventReentry.Precision != PrecisionMedium {
		t.Fatalf("unexpected VBA220 metadata: %+v, %v", eventReentry, ok)
	}
	stateCallEffects, ok := Lookup("VBA221")
	if !ok || stateCallEffects.DefaultSeverity != SeverityWarning || stateCallEffects.PreflightBlocking || !stateCallEffects.InlineSuppressible || stateCallEffects.Realtime || stateCallEffects.Scope != ScopeInterprocedural || stateCallEffects.Precision != PrecisionHigh {
		t.Fatalf("unexpected VBA221 metadata: %+v, %v", stateCallEffects, ok)
	}
	publicAPITypeSafety, ok := Lookup("VBA222")
	if !ok || publicAPITypeSafety.DefaultSeverity != SeverityWarning || publicAPITypeSafety.PreflightBlocking || !publicAPITypeSafety.InlineSuppressible || publicAPITypeSafety.Realtime || publicAPITypeSafety.Scope != ScopeProjectWide || publicAPITypeSafety.Precision != PrecisionMedium || !publicAPITypeSafety.DefaultEnabled || publicAPITypeSafety.Category != CategoryTypeSafety {
		t.Fatalf("unexpected VBA222 metadata: %+v, %v", publicAPITypeSafety, ok)
	}
	hardcodedSecrets, ok := Lookup("VBA223")
	if !ok || hardcodedSecrets.DefaultSeverity != SeverityWarning || hardcodedSecrets.PreflightBlocking || !hardcodedSecrets.InlineSuppressible || !hardcodedSecrets.Realtime || hardcodedSecrets.Scope != ScopeFileLocal || hardcodedSecrets.Precision != PrecisionHigh || hardcodedSecrets.Category != CategorySecurity {
		t.Fatalf("unexpected VBA223 metadata: %+v, %v", hardcodedSecrets, ok)
	}
	dataFlow, ok := Lookup("VBA224")
	if !ok || dataFlow.Family != FamilyAnalyze || dataFlow.Category != CategorySecurity || dataFlow.DefaultSeverity != SeverityWarning || !dataFlow.DefaultEnabled || dataFlow.Scope != ScopeProcedureLocal || !dataFlow.Realtime || dataFlow.Precision != PrecisionMedium || !dataFlow.Configurable || dataFlow.ConfigurationKey != "detect_untrusted_data_flow" || !dataFlow.InlineSuppressible || dataFlow.PreflightBlocking {
		t.Fatalf("unexpected VBA224 metadata: %+v, %v", dataFlow, ok)
	}
	commandConstruction, ok := Lookup("VBA236")
	if !ok || commandConstruction.Family != FamilyAnalyze || commandConstruction.Category != CategorySecurity || commandConstruction.DefaultSeverity != SeverityWarning || !commandConstruction.DefaultEnabled || commandConstruction.Scope != ScopeProcedureLocal || !commandConstruction.Realtime || commandConstruction.Precision != PrecisionMedium || !commandConstruction.Configurable || commandConstruction.ConfigurationKey != "detect_unsafe_command_construction" || !commandConstruction.InlineSuppressible || commandConstruction.PreflightBlocking {
		t.Fatalf("unexpected VBA236 metadata: %+v, %v", commandConstruction, ok)
	}
	loopAccess, ok := Lookup("VBA225")
	if !ok || loopAccess.DefaultSeverity != SeverityWarning || !loopAccess.DefaultEnabled || !loopAccess.Configurable || loopAccess.ConfigurationKey != "detect_excel_cell_access_in_loops" || loopAccess.PreflightBlocking || !loopAccess.InlineSuppressible || !loopAccess.Realtime || loopAccess.Scope != ScopeInterprocedural || loopAccess.Precision != PrecisionMedium || loopAccess.Category != CategoryPerformance {
		t.Fatalf("unexpected VBA225 metadata: %+v, %v", loopAccess, ok)
	}
	valueShape, ok := Lookup("VBA226")
	if !ok || valueShape.DefaultSeverity != SeverityWarning || !valueShape.DefaultEnabled || !valueShape.Configurable || valueShape.ConfigurationKey != "detect_range_value_array_shape" || valueShape.PreflightBlocking || !valueShape.InlineSuppressible || !valueShape.Realtime || valueShape.Scope != ScopeProcedureLocal || valueShape.Precision != PrecisionMedium || valueShape.Category != CategoryRuntimeSafety {
		t.Fatalf("unexpected VBA226 metadata: %+v, %v", valueShape, ok)
	}
	arrayLifecycle, ok := Lookup("VBA227")
	if !ok || arrayLifecycle.Family != FamilyAnalyze || arrayLifecycle.Category != CategoryRuntimeSafety || arrayLifecycle.DefaultSeverity != SeverityWarning || !reflect.DeepEqual(arrayLifecycle.SupportedSeverities, []RuleSeverity{SeverityWarning}) || !reflect.DeepEqual(arrayLifecycle.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) || !arrayLifecycle.DefaultEnabled || arrayLifecycle.Scope != ScopeInterprocedural || !arrayLifecycle.Realtime || arrayLifecycle.Precision != PrecisionMedium || !arrayLifecycle.Configurable || arrayLifecycle.ConfigurationKey != "detect_array_lifecycle_safety" || !arrayLifecycle.InlineSuppressible || arrayLifecycle.PreflightBlocking {
		t.Fatalf("unexpected VBA227 metadata: %+v, %v", arrayLifecycle, ok)
	}
	guard, ok := Lookup("VBA207")
	if !ok || !reflect.DeepEqual(guard.SupportedSeverities, []RuleSeverity{SeverityWarning, SeverityInformation}) {
		t.Fatalf("unexpected VBA207 severities: %+v, %v", guard, ok)
	}
	for _, id := range []string{"VBA230", "VBA231", "VBA232", "VBA233", "VBA234", "VBA235"} {
		rule, found := Lookup(id)
		if !found || rule.DefaultSeverity != SeverityWarning || !rule.DefaultEnabled || !rule.Configurable || rule.PreflightBlocking || !rule.InlineSuppressible || !rule.Realtime || rule.Precision != PrecisionHigh {
			t.Errorf("unexpected %s metadata: %+v, %v", id, rule, found)
		}
	}
	errorSuppression, ok := Lookup("VBA237")
	if !ok || errorSuppression.Family != FamilyAnalyze || errorSuppression.Category != CategoryRuntimeSafety || errorSuppression.DefaultSeverity != SeverityWarning || !errorSuppression.DefaultEnabled || !errorSuppression.Configurable || errorSuppression.ConfigurationKey != "detect_error_suppression_propagation" || errorSuppression.PreflightBlocking || !errorSuppression.InlineSuppressible || !errorSuppression.Realtime || errorSuppression.Scope != ScopeInterprocedural || errorSuppression.Precision != PrecisionHigh {
		t.Fatalf("unexpected VBA237 metadata: %+v, %v", errorSuppression, ok)
	}
	loopInvariant, ok := Lookup("VBA238")
	if !ok || loopInvariant.Family != FamilyAnalyze || loopInvariant.Category != CategoryPerformance || loopInvariant.EvidenceClass != EvidenceMaintainability || loopInvariant.DefaultSeverity != SeverityWarning || !loopInvariant.DefaultEnabled || !loopInvariant.Configurable || loopInvariant.ConfigurationKey != "detect_loop_invariant_excel_object_resolution" || loopInvariant.PreflightBlocking || !loopInvariant.InlineSuppressible || !loopInvariant.Realtime || loopInvariant.Scope != ScopeProcedureLocal || loopInvariant.Precision != PrecisionMedium {
		t.Fatalf("unexpected VBA238 metadata: %+v, %v", loopInvariant, ok)
	}
	unsafeSQL, ok := Lookup("VBA239")
	if !ok || unsafeSQL.Family != FamilyAnalyze || unsafeSQL.Category != CategorySecurity || unsafeSQL.DefaultSeverity != SeverityWarning || !unsafeSQL.DefaultEnabled || !unsafeSQL.Configurable || unsafeSQL.ConfigurationKey != "detect_unsafe_sql_construction" || unsafeSQL.PreflightBlocking || !unsafeSQL.InlineSuppressible || !unsafeSQL.Realtime || unsafeSQL.Scope != ScopeProcedureLocal || unsafeSQL.Precision != PrecisionMedium {
		t.Fatalf("unexpected VBA239 metadata: %+v, %v", unsafeSQL, ok)
	}
	moduleState, ok := Lookup("VBA240")
	if !ok || moduleState.Family != FamilyAnalyze || moduleState.Category != CategoryReliability || moduleState.EvidenceClass != EvidenceMaintainability || moduleState.DefaultSeverity != SeverityWarning || moduleState.DefaultEnabled || !moduleState.Configurable || moduleState.ConfigurationKey != "detect_risky_module_state" || moduleState.PreflightBlocking || !moduleState.InlineSuppressible || moduleState.Realtime || moduleState.Scope != ScopeProjectWide || moduleState.Precision != PrecisionMedium {
		t.Fatalf("unexpected VBA240 metadata: %+v, %v", moduleState, ok)
	}
	redimLoop, ok := Lookup("VBA241")
	if !ok || redimLoop.Family != FamilyAnalyze || redimLoop.Category != CategoryPerformance || redimLoop.EvidenceClass != EvidenceMaintainability || redimLoop.DefaultSeverity != SeverityWarning || !reflect.DeepEqual(redimLoop.SupportedSeverities, []RuleSeverity{SeverityWarning, SeverityInformation}) || !redimLoop.DefaultEnabled || !redimLoop.Configurable || redimLoop.ConfigurationKey != "detect_redim_preserve_in_loops" || redimLoop.PreflightBlocking || !redimLoop.InlineSuppressible || !redimLoop.Realtime || redimLoop.Scope != ScopeProcedureLocal || redimLoop.Precision != PrecisionMedium {
		t.Fatalf("unexpected VBA241 metadata: %+v, %v", redimLoop, ok)
	}
	fullRange, ok := Lookup("VBA242")
	if !ok || fullRange.Family != FamilyAnalyze || fullRange.Category != CategoryPerformance || fullRange.EvidenceClass != EvidenceMaintainability || fullRange.DefaultSeverity != SeverityInformation || !reflect.DeepEqual(fullRange.SupportedSeverities, []RuleSeverity{SeverityInformation, SeverityWarning}) || fullRange.DefaultEnabled || !fullRange.Configurable || fullRange.ConfigurationKey != "detect_expensive_full_range_operations" || fullRange.PreflightBlocking || !fullRange.InlineSuppressible || !fullRange.Realtime || fullRange.Scope != ScopeProcedureLocal || fullRange.Precision != PrecisionMedium {
		t.Fatalf("unexpected VBA242 metadata: %+v, %v", fullRange, ok)
	}
	value2, ok := Lookup("VBA243")
	if !ok || value2.Family != FamilyAnalyze || value2.Category != CategoryPerformance || value2.EvidenceClass != EvidenceMaintainability || value2.DefaultSeverity != SeverityInformation || !reflect.DeepEqual(value2.SupportedSeverities, []RuleSeverity{SeverityInformation, SeverityWarning}) || value2.DefaultEnabled || !value2.Configurable || value2.ConfigurationKey != "detect_value2_performance_opportunities" || value2.PreflightBlocking || !value2.InlineSuppressible || !value2.Realtime || value2.Scope != ScopeProcedureLocal || value2.Precision != PrecisionMedium {
		t.Fatalf("unexpected VBA243 metadata: %+v, %v", value2, ok)
	}
	cycle, ok := Lookup("VBA244")
	if !ok || cycle.Family != FamilyAnalyze || cycle.Category != CategoryReliability || cycle.EvidenceClass != EvidenceMaintainability || cycle.DefaultSeverity != SeverityInformation || !reflect.DeepEqual(cycle.SupportedSeverities, []RuleSeverity{SeverityInformation, SeverityWarning}) || !cycle.DefaultEnabled || !cycle.Configurable || cycle.ConfigurationKey != "detect_procedure_call_cycles" || cycle.PreflightBlocking || !cycle.InlineSuppressible || cycle.Realtime || cycle.Scope != ScopeProjectWide || cycle.Precision != PrecisionMedium || !reflect.DeepEqual(cycle.Surfaces, []RuleSurface{SurfaceAnalyze}) {
		t.Fatalf("unexpected VBA244 metadata: %+v, %v", cycle, ok)
	}
	filePath, ok := Lookup("VBA245")
	if !ok || filePath.Family != FamilyAnalyze || filePath.Category != CategorySecurity || filePath.EvidenceClass != EvidencePolicy || filePath.CompileEquivalent || filePath.DefaultSeverity != SeverityWarning || !filePath.DefaultEnabled || !filePath.Configurable || filePath.ConfigurationKey != "detect_unsafe_file_path" || filePath.PreflightBlocking || !filePath.InlineSuppressible || !filePath.Realtime || filePath.Scope != ScopeProcedureLocal || filePath.Precision != PrecisionMedium || !reflect.DeepEqual(filePath.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA245 metadata: %+v, %v", filePath, ok)
	}
	unsafeHTTP, ok := Lookup("VBA246")
	if !ok || unsafeHTTP.Family != FamilyAnalyze || unsafeHTTP.Category != CategorySecurity || unsafeHTTP.EvidenceClass != EvidencePolicy || unsafeHTTP.CompileEquivalent || unsafeHTTP.DefaultSeverity != SeverityWarning || !unsafeHTTP.DefaultEnabled || !unsafeHTTP.Configurable || unsafeHTTP.ConfigurationKey != "detect_unsafe_http_configuration" || unsafeHTTP.PreflightBlocking || !unsafeHTTP.InlineSuppressible || !unsafeHTTP.Realtime || unsafeHTTP.Scope != ScopeProcedureLocal || unsafeHTTP.Precision != PrecisionMedium || !reflect.DeepEqual(unsafeHTTP.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA246 metadata: %+v, %v", unsafeHTTP, ok)
	}
	missingTimeout, ok := Lookup("VBA247")
	if !ok || missingTimeout.Family != FamilyAnalyze || missingTimeout.Category != CategoryReliability || missingTimeout.EvidenceClass != EvidencePolicy || missingTimeout.CompileEquivalent || missingTimeout.DefaultSeverity != SeverityWarning || !missingTimeout.DefaultEnabled || !missingTimeout.Configurable || missingTimeout.ConfigurationKey != "detect_missing_http_timeout" || missingTimeout.PreflightBlocking || !missingTimeout.InlineSuppressible || !missingTimeout.Realtime || missingTimeout.Scope != ScopeProcedureLocal || missingTimeout.Precision != PrecisionMedium || !reflect.DeepEqual(missingTimeout.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA247 metadata: %+v, %v", missingTimeout, ok)
	}
	opaqueBoolean, ok := Lookup("VBA248")
	if !ok || opaqueBoolean.Family != FamilyAnalyze || opaqueBoolean.Category != CategoryMaintainability || opaqueBoolean.EvidenceClass != EvidenceMaintainability || opaqueBoolean.CompileEquivalent || opaqueBoolean.DefaultSeverity != SeverityWarning || opaqueBoolean.DefaultEnabled || !opaqueBoolean.Configurable || opaqueBoolean.ConfigurationKey != "detect_opaque_boolean_arguments" || opaqueBoolean.PreflightBlocking || !opaqueBoolean.InlineSuppressible || !opaqueBoolean.Realtime || opaqueBoolean.Scope != ScopeProcedureLocal || opaqueBoolean.Precision != PrecisionMedium || !reflect.DeepEqual(opaqueBoolean.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA248 metadata: %+v, %v", opaqueBoolean, ok)
	}
	runtimeError, ok := Lookup("VBA249")
	if !ok || runtimeError.Family != FamilyAnalyze || runtimeError.Category != CategoryRuntimeSafety || runtimeError.EvidenceClass != EvidenceRuntimeError || runtimeError.CompileEquivalent || runtimeError.DefaultSeverity != SeverityError || !reflect.DeepEqual(runtimeError.SupportedSeverities, []RuleSeverity{SeverityError}) || !runtimeError.DefaultEnabled || !runtimeError.Configurable || runtimeError.ConfigurationKey != "detect_deterministic_runtime_errors" || runtimeError.PreflightBlocking || !runtimeError.InlineSuppressible || !runtimeError.Realtime || runtimeError.Scope != ScopeProcedureLocal || runtimeError.Precision != PrecisionHigh || !reflect.DeepEqual(runtimeError.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA249 metadata: %+v, %v", runtimeError, ok)
	}
	unsafeSelect, ok := Lookup("VBA250")
	if !ok || unsafeSelect.Family != FamilyAnalyze || unsafeSelect.Category != CategoryRuntimeSafety || unsafeSelect.EvidenceClass != EvidenceRuntimeSafety || unsafeSelect.CompileEquivalent || unsafeSelect.DefaultSeverity != SeverityWarning || !reflect.DeepEqual(unsafeSelect.SupportedSeverities, []RuleSeverity{SeverityWarning}) || !unsafeSelect.DefaultEnabled || !unsafeSelect.Configurable || unsafeSelect.ConfigurationKey != "detect_unsafe_select_operations" || unsafeSelect.PreflightBlocking || !unsafeSelect.InlineSuppressible || !unsafeSelect.Realtime || unsafeSelect.Scope != ScopeProcedureLocal || unsafeSelect.Precision != PrecisionMedium || !reflect.DeepEqual(unsafeSelect.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA250 metadata: %+v, %v", unsafeSelect, ok)
	}
	implicitLookup, ok := Lookup("VBA251")
	if !ok || implicitLookup.Family != FamilyAnalyze || implicitLookup.Category != CategoryReliability || implicitLookup.EvidenceClass != EvidenceInference || implicitLookup.CompileEquivalent || implicitLookup.DefaultSeverity != SeverityWarning || !reflect.DeepEqual(implicitLookup.SupportedSeverities, []RuleSeverity{SeverityWarning}) || !implicitLookup.DefaultEnabled || !implicitLookup.Configurable || implicitLookup.ConfigurationKey != "detect_implicit_approximate_lookups" || implicitLookup.PreflightBlocking || !implicitLookup.InlineSuppressible || !implicitLookup.Realtime || implicitLookup.Scope != ScopeProcedureLocal || implicitLookup.Precision != PrecisionHigh || !reflect.DeepEqual(implicitLookup.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA251 metadata: %+v, %v", implicitLookup, ok)
	}
	worksheetFunctionMember, ok := Lookup("VBA252")
	if !ok || worksheetFunctionMember.Family != FamilyAnalyze || worksheetFunctionMember.Category != CategoryCorrectness || worksheetFunctionMember.EvidenceClass != EvidenceInference || worksheetFunctionMember.CompileEquivalent || worksheetFunctionMember.DefaultSeverity != SeverityWarning || !reflect.DeepEqual(worksheetFunctionMember.SupportedSeverities, []RuleSeverity{SeverityWarning}) || !worksheetFunctionMember.DefaultEnabled || !worksheetFunctionMember.Configurable || worksheetFunctionMember.ConfigurationKey != "detect_unavailable_worksheet_function_members" || worksheetFunctionMember.PreflightBlocking || !worksheetFunctionMember.InlineSuppressible || !worksheetFunctionMember.Realtime || worksheetFunctionMember.Scope != ScopeProcedureLocal || worksheetFunctionMember.Precision != PrecisionHigh || !reflect.DeepEqual(worksheetFunctionMember.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA252 metadata: %+v, %v", worksheetFunctionMember, ok)
	}
	for _, id := range []string{"VBA260", "VBA261", "VBA262"} {
		rule, found := Lookup(id)
		if !found || rule.Family != FamilyAnalyze || rule.DefaultEnabled || !rule.Configurable || !rule.InlineSuppressible || rule.PreflightBlocking || rule.Scope != ScopeProcedureLocal || rule.Precision != PrecisionHigh {
			t.Errorf("unexpected %s metadata: %+v, %v", id, rule, found)
		}
	}
	implicitDefaultMember, ok := Lookup("VBA253")
	if !ok || implicitDefaultMember.Family != FamilyAnalyze || implicitDefaultMember.Category != CategoryReliability || implicitDefaultMember.EvidenceClass != EvidenceInference || implicitDefaultMember.CompileEquivalent || implicitDefaultMember.DefaultSeverity != SeverityWarning || !reflect.DeepEqual(implicitDefaultMember.SupportedSeverities, []RuleSeverity{SeverityWarning}) || implicitDefaultMember.DefaultEnabled || !implicitDefaultMember.Configurable || implicitDefaultMember.ConfigurationKey != "detect_implicit_default_member_access" || implicitDefaultMember.PreflightBlocking || !implicitDefaultMember.InlineSuppressible || !implicitDefaultMember.Realtime || implicitDefaultMember.Scope != ScopeProcedureLocal || implicitDefaultMember.Precision != PrecisionHigh || !reflect.DeepEqual(implicitDefaultMember.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA253 metadata: %+v, %v", implicitDefaultMember, ok)
	}
	unboundDefaultMember, ok := Lookup("VBA254")
	if !ok || unboundDefaultMember.Family != FamilyAnalyze || unboundDefaultMember.Category != CategoryReliability || unboundDefaultMember.EvidenceClass != EvidenceInference || unboundDefaultMember.CompileEquivalent || unboundDefaultMember.DefaultSeverity != SeverityInformation || !reflect.DeepEqual(unboundDefaultMember.SupportedSeverities, []RuleSeverity{SeverityInformation, SeverityWarning}) || unboundDefaultMember.DefaultEnabled || !unboundDefaultMember.Configurable || unboundDefaultMember.ConfigurationKey != "detect_unbound_default_member_access" || unboundDefaultMember.PreflightBlocking || !unboundDefaultMember.InlineSuppressible || !unboundDefaultMember.Realtime || unboundDefaultMember.Scope != ScopeProcedureLocal || unboundDefaultMember.Precision != PrecisionMedium || !reflect.DeepEqual(unboundDefaultMember.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA254 metadata: %+v, %v", unboundDefaultMember, ok)
	}
	bangNotation, ok := Lookup("VBA255")
	if !ok || bangNotation.Family != FamilyAnalyze || bangNotation.Category != CategoryMaintainability || bangNotation.EvidenceClass != EvidenceMaintainability || bangNotation.CompileEquivalent || bangNotation.DefaultSeverity != SeverityInformation || !reflect.DeepEqual(bangNotation.SupportedSeverities, []RuleSeverity{SeverityInformation, SeverityWarning}) || bangNotation.DefaultEnabled || !bangNotation.Configurable || bangNotation.ConfigurationKey != "detect_bang_notation" || bangNotation.PreflightBlocking || !bangNotation.InlineSuppressible || !bangNotation.Realtime || bangNotation.Scope != ScopeProcedureLocal || bangNotation.Precision != PrecisionHigh || !reflect.DeepEqual(bangNotation.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA255 metadata: %+v, %v", bangNotation, ok)
	}
	for _, rule := range ByFamily(FamilyLint) {
		if rule.Family != FamilyLint {
			t.Fatalf("lint family contains %+v", rule)
		}
	}
	style, ok := Lookup("VB066")
	if !ok || style.Family != FamilyLint || style.Category != CategoryMaintainability || style.EvidenceClass != EvidenceMaintainability || style.CompileEquivalent || style.DefaultSeverity != SeverityWarning || !reflect.DeepEqual(style.SupportedSeverities, []RuleSeverity{SeverityWarning}) || !reflect.DeepEqual(style.Surfaces, []RuleSurface{SurfaceLint, SurfaceLSP}) || !style.DefaultEnabled || style.Scope != ScopeFileLocal || !style.Realtime || style.Precision != PrecisionHigh || style.Configurable || style.ConfigurationKey != "" || !style.InlineSuppressible || style.PreflightBlocking || style.FixAvailable {
		t.Fatalf("unexpected VB066 metadata: %+v, %v", style, ok)
	}
}

func TestValidateRejectsInvalidMetadata(t *testing.T) {
	base, ok := Lookup("VB001")
	if !ok {
		t.Fatal("VB001 missing")
	}
	tests := []struct {
		name string
		edit func(*RuleMetadata)
	}{
		{"invalid ID", func(r *RuleMetadata) { r.ID = "VB1" }},
		{"synthetic ID", func(r *RuleMetadata) { r.ID = "VBA000"; r.Family = FamilyAnalyze }},
		{"missing title", func(r *RuleMetadata) { r.Title = "" }},
		{"invalid family", func(r *RuleMetadata) { r.Family = "editor" }},
		{"family mismatch", func(r *RuleMetadata) { r.Family = FamilyAnalyze }},
		{"invalid category", func(r *RuleMetadata) { r.Category = "style" }},
		{"invalid evidence class", func(r *RuleMetadata) { r.EvidenceClass = "vbe" }},
		{"inconsistent compile equivalent flag", func(r *RuleMetadata) { r.CompileEquivalent = true }},
		{"invalid severity", func(r *RuleMetadata) { r.DefaultSeverity = "info" }},
		{"invalid scope", func(r *RuleMetadata) { r.Scope = "module" }},
		{"invalid precision", func(r *RuleMetadata) { r.Precision = "certain" }},
		{"invalid surface", func(r *RuleMetadata) { r.Surfaces = []RuleSurface{"editor"} }},
		{"surface realtime mismatch", func(r *RuleMetadata) { r.Realtime = false }},
		{"duplicate surface", func(r *RuleMetadata) { r.Surfaces = []RuleSurface{SurfaceLint, SurfaceLint, SurfaceLSP} }},
		{"empty supported severities", func(r *RuleMetadata) { r.SupportedSeverities = nil }},
		{"invalid supported severity", func(r *RuleMetadata) { r.SupportedSeverities = []RuleSeverity{"info"} }},
		{"duplicate supported severity", func(r *RuleMetadata) { r.SupportedSeverities = []RuleSeverity{SeverityError, SeverityError} }},
		{"default severity not first", func(r *RuleMetadata) { r.SupportedSeverities = []RuleSeverity{SeverityWarning, SeverityError} }},
		{"config key mismatch", func(r *RuleMetadata) { r.ConfigurationKey = "" }},
		{"invalid config key", func(r *RuleMetadata) { r.ConfigurationKey = "Option Explicit" }},
		{"unconfigurable disabled default", func(r *RuleMetadata) { r.Configurable = false; r.ConfigurationKey = ""; r.DefaultEnabled = false }},
		{"blocking suppressible", func(r *RuleMetadata) { r.PreflightBlocking = true }},
		{"blocking warning", func(r *RuleMetadata) {
			r.PreflightBlocking = true
			r.InlineSuppressible = false
			r.DefaultSeverity = SeverityWarning
		}},
		{"invalid documentation URL", func(r *RuleMetadata) { r.DocumentationURL = "https://example.com/vb001" }},
	}
	for _, tc := range tests {
		t.Run(tc.name, func(t *testing.T) {
			rule := base
			tc.edit(&rule)
			if err := Validate([]RuleMetadata{rule}); err == nil {
				t.Fatalf("Validate accepted %+v", rule)
			}
		})
	}

	if err := Validate([]RuleMetadata{base, base}); err == nil || !strings.Contains(err.Error(), "duplicate") {
		t.Fatalf("Validate duplicate error = %v", err)
	}

	compileEquivalent, ok := Lookup("VB008")
	if !ok {
		t.Fatal("VB008 missing")
	}
	for _, tc := range []struct {
		name string
		edit func(*RuleMetadata)
	}{
		{"compile-equivalent warning", func(r *RuleMetadata) {
			r.DefaultSeverity = SeverityWarning
			r.SupportedSeverities = []RuleSeverity{SeverityWarning}
		}},
		{"compile-equivalent suppressible", func(r *RuleMetadata) { r.InlineSuppressible = true }},
		{"compile-equivalent nonblocking", func(r *RuleMetadata) { r.PreflightBlocking = false }},
	} {
		t.Run(tc.name, func(t *testing.T) {
			rule := compileEquivalent
			tc.edit(&rule)
			if err := Validate([]RuleMetadata{rule}); err == nil {
				t.Fatalf("Validate accepted %+v", rule)
			}
		})
	}
	runtimeError, ok := Lookup("VBA249")
	if !ok {
		t.Fatal("VBA249 missing")
	}
	for _, tc := range []struct {
		name string
		edit func(*RuleMetadata)
	}{
		{"runtime-error warning", func(r *RuleMetadata) {
			r.DefaultSeverity = SeverityWarning
			r.SupportedSeverities = []RuleSeverity{SeverityWarning}
		}},
		{"runtime-error supports warning", func(r *RuleMetadata) {
			r.SupportedSeverities = []RuleSeverity{SeverityError, SeverityWarning}
		}},
		{"runtime-error non-suppressible", func(r *RuleMetadata) { r.InlineSuppressible = false }},
		{"runtime-error preflight-blocking", func(r *RuleMetadata) { r.PreflightBlocking = true }},
	} {
		t.Run(tc.name, func(t *testing.T) {
			rule := runtimeError
			tc.edit(&rule)
			if err := Validate([]RuleMetadata{rule}); err == nil {
				t.Fatalf("Validate accepted %+v", rule)
			}
		})
	}
	for _, tc := range []struct {
		name string
		edit func(*RuleMetadata)
	}{
		{"inference error", func(r *RuleMetadata) {
			r.DefaultSeverity = SeverityError
			r.SupportedSeverities = []RuleSeverity{SeverityError}
		}},
		{"inference blocking", func(r *RuleMetadata) { r.PreflightBlocking = true }},
		{"inference supports error", func(r *RuleMetadata) { r.SupportedSeverities = []RuleSeverity{SeverityWarning, SeverityError} }},
	} {
		t.Run(tc.name, func(t *testing.T) {
			rule := base
			tc.edit(&rule)
			if err := Validate([]RuleMetadata{rule}); err == nil {
				t.Fatalf("Validate accepted %+v", rule)
			}
		})
	}
}

func TestRegistrySurfaceAndSeverityMetadata(t *testing.T) {
	for _, rule := range All() {
		wantSurface := []RuleSurface{RuleSurface(rule.Family)}
		if rule.Realtime {
			wantSurface = append(wantSurface, SurfaceLSP)
		}
		if rule.ID == "VB093" || rule.Family == FamilyLint && rule.CompileEquivalent && len(rule.Surfaces) == len(wantSurface)+1 && rule.Surfaces[len(wantSurface)] == SurfaceAnalyze {
			wantSurface = append(wantSurface, SurfaceAnalyze)
		}
		if !reflect.DeepEqual(rule.Surfaces, wantSurface) {
			t.Errorf("%s surfaces = %v, want %v", rule.ID, rule.Surfaces, wantSurface)
		}
		if len(rule.SupportedSeverities) == 0 || rule.SupportedSeverities[0] != rule.DefaultSeverity {
			t.Errorf("%s supported severities = %v, want default %q first", rule.ID, rule.SupportedSeverities, rule.DefaultSeverity)
		}
	}
	for _, id := range []string{"VBA214", "VBA225", "VBA238"} {
		rule, ok := Lookup(id)
		if !ok || !reflect.DeepEqual(rule.SupportedSeverities, []RuleSeverity{SeverityWarning}) {
			t.Errorf("%s supported severities = %v, want warning", id, rule.SupportedSeverities)
		}
	}
}

func TestRegistryMetadataSlicesAreDeepCopied(t *testing.T) {
	all := All()
	originalSeverity := all[0].SupportedSeverities[0]
	originalID := all[0].ID
	all[0].Surfaces[0] = SurfaceLSP
	all[0].SupportedSeverities[0] = SeverityError
	lookup, ok := Lookup(originalID)
	if !ok || lookup.Surfaces[0] == SurfaceLSP || lookup.SupportedSeverities[0] != originalSeverity {
		t.Fatalf("Lookup shared mutable metadata slices: %+v", lookup)
	}
	byFamily := ByFamily(lookup.Family)
	byFamily[0].Surfaces[0] = SurfaceLSP
	byFamily[0].SupportedSeverities[0] = SeverityError
	lookup, _ = Lookup(byFamily[0].ID)
	if lookup.Surfaces[0] == SurfaceLSP || lookup.SupportedSeverities[0] != originalSeverity {
		t.Fatalf("ByFamily shared mutable metadata slices: %+v", lookup)
	}
}

func TestParameterPassingRuleMetadata(t *testing.T) {
	want := map[string]struct {
		category RuleCategory
		severity RuleSeverity
		key      string
	}{
		"VBA273": {CategoryMaintainability, SeverityInformation, "detect_implicit_byref_parameters"},
		"VBA274": {CategoryReliability, SeverityWarning, "detect_assigned_byval_parameters"},
		"VBA275": {CategoryMaintainability, SeverityInformation, "detect_byref_parameters_can_be_byval"},
		"VBA276": {CategoryCorrectness, SeverityWarning, "detect_misleading_property_value_byref"},
		"VBA277": {CategoryMaintainability, SeverityInformation, "detect_redundant_byref_modifiers"},
	}
	for id, expected := range want {
		rule, ok := Lookup(id)
		if !ok || rule.Family != FamilyAnalyze || rule.Category != expected.category ||
			rule.EvidenceClass == EvidenceCompileEquivalent || rule.CompileEquivalent ||
			rule.DefaultSeverity != expected.severity || rule.DefaultEnabled != (id == "VBA276") ||
			!rule.Configurable || rule.ConfigurationKey != expected.key ||
			rule.PreflightBlocking || !rule.InlineSuppressible || !rule.Realtime ||
			rule.Scope != ScopeProcedureLocal || rule.Precision != PrecisionHigh ||
			!reflect.DeepEqual(rule.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
			t.Errorf("unexpected %s metadata: %+v, %v", id, rule, ok)
		}
	}
}

func TestClassInterfaceHazardRuleMetadata(t *testing.T) {
	want := map[string]struct {
		category RuleCategory
		severity RuleSeverity
		key      string
		scope    RuleScope
	}{
		"VBA278": {CategoryMaintainability, SeverityWarning, "detect_public_member_underscore_names", ScopeFileLocal},
		"VBA279": {CategoryCorrectness, SeverityWarning, "detect_document_module_public_enum", ScopeFileLocal},
		"VBA280": {CategoryMaintainability, SeverityWarning, "detect_write_only_property", ScopeFileLocal},
		"VBA281": {CategoryCorrectness, SeverityWarning, "detect_public_interface_event_members", ScopeFileLocal},
		"VBA282": {CategoryRuntimeSafety, SeverityWarning, "detect_predeclared_instance_access", ScopeProcedureLocal},
	}
	for id, expected := range want {
		rule, ok := Lookup(id)
		if !ok || rule.Family != FamilyAnalyze || rule.Category != expected.category ||
			rule.EvidenceClass == EvidenceCompileEquivalent || rule.CompileEquivalent ||
			rule.DefaultSeverity != expected.severity || rule.DefaultEnabled ||
			!rule.Configurable || rule.ConfigurationKey != expected.key ||
			rule.PreflightBlocking || !rule.InlineSuppressible || !rule.Realtime ||
			rule.Scope != expected.scope || rule.Precision != PrecisionHigh ||
			!reflect.DeepEqual(rule.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
			t.Errorf("unexpected %s metadata: %+v, %v", id, rule, ok)
		}
	}
}

func TestIsMissingRuleMetadata(t *testing.T) {
	rule, ok := Lookup("VBA283")
	if !ok || rule.Family != FamilyAnalyze || rule.Category != CategoryCorrectness ||
		rule.EvidenceClass != EvidenceInference || rule.CompileEquivalent ||
		rule.DefaultSeverity != SeverityWarning || !rule.DefaultEnabled || !rule.Configurable ||
		rule.ConfigurationKey != "detect_invalid_ismissing_usage" || rule.PreflightBlocking ||
		!rule.InlineSuppressible || !rule.Realtime || rule.Scope != ScopeProcedureLocal ||
		rule.Precision != PrecisionHigh ||
		!reflect.DeepEqual(rule.Surfaces, []RuleSurface{SurfaceAnalyze, SurfaceLSP}) {
		t.Fatalf("unexpected VBA283 metadata: %+v, %v", rule, ok)
	}
}

func TestMaintainabilityRuleMetadata(t *testing.T) {
	want := map[string]struct {
		severity RuleSeverity
		key      string
		scope    RuleScope
	}{
		"VB067": {SeverityInformation, "detect_empty_if", ScopeProcedureLocal},
		"VB068": {SeverityInformation, "detect_empty_else", ScopeProcedureLocal},
		"VB069": {SeverityInformation, "detect_empty_case", ScopeProcedureLocal},
		"VB070": {SeverityInformation, "detect_empty_for", ScopeProcedureLocal},
		"VB071": {SeverityInformation, "detect_empty_for_each", ScopeProcedureLocal},
		"VB072": {SeverityInformation, "detect_empty_do", ScopeProcedureLocal},
		"VB073": {SeverityInformation, "detect_empty_while", ScopeProcedureLocal},
		"VB074": {SeverityInformation, "detect_empty_procedure", ScopeProcedureLocal},
		"VB075": {SeverityInformation, "detect_empty_module", ScopeFileLocal},
		"VB076": {SeverityInformation, "detect_legacy_call", ScopeProcedureLocal},
		"VB077": {SeverityInformation, "detect_rem_comment", ScopeFileLocal},
		"VB078": {SeverityInformation, "detect_error_statement", ScopeProcedureLocal},
		"VB079": {SeverityInformation, "detect_global_declaration", ScopeFileLocal},
		"VB080": {SeverityInformation, "detect_let_assignment", ScopeProcedureLocal},
		"VB081": {SeverityInformation, "detect_identifier_type_suffix", ScopeFileLocal},
		"VB082": {SeverityInformation, "detect_while_wend", ScopeProcedureLocal},
		"VB083": {SeverityInformation, "detect_def_type", ScopeFileLocal},
		"VB084": {SeverityInformation, "detect_redundant_step_one", ScopeProcedureLocal},
		"VB085": {SeverityInformation, "require_explicit_step", ScopeProcedureLocal},
		"VB086": {SeverityInformation, "detect_redundant_option_base_zero", ScopeFileLocal},
		"VB087": {SeverityInformation, "detect_module_dim", ScopeFileLocal},
		"VB088": {SeverityInformation, "detect_implicit_public", ScopeProcedureLocal},
		"VB089": {SeverityInformation, "detect_multiple_declarations", ScopeFileLocal},
		"VB090": {SeverityInformation, "detect_unused_labels", ScopeProcedureLocal},
		"VB091": {SeverityWarning, "detect_stop_statement", ScopeProcedureLocal},
		"VB092": {SeverityInformation, "detect_on_local_error", ScopeProcedureLocal},
	}
	for id, expected := range want {
		rule, ok := Lookup(id)
		if !ok || rule.Family != FamilyLint || rule.Category != CategoryMaintainability ||
			rule.EvidenceClass != EvidenceMaintainability || rule.CompileEquivalent ||
			rule.DefaultSeverity != expected.severity || rule.DefaultEnabled ||
			!rule.Configurable || rule.ConfigurationKey != expected.key ||
			rule.PreflightBlocking || !rule.InlineSuppressible || !rule.Realtime ||
			rule.Scope != expected.scope || rule.Precision != PrecisionHigh ||
			!reflect.DeepEqual(rule.Surfaces, []RuleSurface{SurfaceLint, SurfaceLSP}) {
			t.Errorf("unexpected %s metadata: %+v, %v", id, rule, ok)
		}
	}
}
