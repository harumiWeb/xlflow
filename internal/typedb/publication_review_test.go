package typedb

import (
	"os"
	"path/filepath"
	"testing"
)

func TestPublicationReviewInventoryExclusionIsCaseInsensitive(t *testing.T) {
	for _, name := range []string{"reference-inventory.json", "REFERENCE-INVENTORY.JSON", "ReFeReNcE-InVeNtOrY.123456789012345678901234567890ab.JsOn", "REFERENCE-INVENTORY.ABCDEFABCDEFABCDEFABCDEFABCDEFAB.JSON"} {
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			if err := os.WriteFile(filepath.Join(dir, name), []byte(`{"complete":`), 0o644); err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(filepath.Join(dir, "manual.json"), []byte(`{"constants":[{"name":"ManualPositive","value":"1"}]}`), 0o644); err != nil {
				t.Fatal(err)
			}
			got, err := LoadForRuntime(dir)
			if err != nil {
				t.Fatal(err)
			}
			if _, ok := got.DB.ResolveConstant("ManualPositive"); !ok {
				t.Fatal("inventory parse failure discarded manual declaration")
			}
			if len(got.GeneratedFiles) != 1 || filepath.Base(got.GeneratedFiles[0]) != "manual.json" {
				t.Fatalf("inventory selected: %v", got.GeneratedFiles)
			}
			if got.Complete {
				t.Fatal("missing manifest must remain incomplete")
			}
		})
	}
}

func TestPublicationReviewLiteralCanonicalPrecedesSynthesizedNames(t *testing.T) {
	dir := t.TempDir()
	ref := Reference{Name: "TestLib", LibID: "{11111111-1111-1111-1111-111111111111}", Major: 1}
	writeProjectMetadata(t, dir, ref, `{"types":[{"name":"TestLib.Widget","library":"TestLib","properties":[{"name":"QualifiedOnly"}]},{"name":"Widget","library":"TestLib","properties":[{"name":"LiteralOnly"}]}]}`, &NamespaceCoverage{Types: true, Values: true, Evidence: "controlled literal declarations"})
	got, err := LoadForProject(dir, ReferenceInventory{Complete: true, References: []Reference{ref}})
	if err != nil {
		t.Fatal(err)
	}
	literal := got.Symbols.Resolve("Widget", SymbolType)
	if literal.Type == nil || literal.Type.Name != "Widget" || len(literal.Type.Properties) != 1 || literal.Type.Properties[0].Name != "LiteralOnly" {
		t.Fatalf("literal canonical hidden: %+v", literal.Type)
	}
	qualified := got.Symbols.Resolve("TestLib.Widget", SymbolType)
	if qualified.Type == nil || qualified.Type.Name != "TestLib.Widget" || qualified.Type.Properties[0].Name != "QualifiedOnly" {
		t.Fatalf("qualified canonical changed: %+v", qualified.Type)
	}
}

func TestPublicationReviewManualInventoryLikeNamesRemainReadable(t *testing.T) {
	for _, name := range []string{"REFERENCE-INVENTORY.custom.json", "reference-inventory.123456789012345678901234567890a.json", "reference-inventory.123456789012345678901234567890ab0.json", "reference-inventory.123456789012345678901234567890az.json"} {
		t.Run(name, func(t *testing.T) {
			dir := t.TempDir()
			if err := os.WriteFile(filepath.Join(dir, name), []byte(`{"constants":[{"name":"ManualInventoryLikePositive","value":"1"}]}`), 0o644); err != nil {
				t.Fatal(err)
			}
			got, err := LoadForRuntime(dir)
			if err != nil {
				t.Fatal(err)
			}
			if _, ok := got.DB.ResolveConstant("ManualInventoryLikePositive"); !ok {
				t.Fatal("manual inventory-like declaration excluded")
			}
			if len(got.GeneratedFiles) != 1 || filepath.Base(got.GeneratedFiles[0]) != name {
				t.Fatalf("manual inventory-like file not selected: %v", got.GeneratedFiles)
			}
			if got.Complete {
				t.Fatal("missing manifest must remain incomplete")
			}
		})
	}
}
