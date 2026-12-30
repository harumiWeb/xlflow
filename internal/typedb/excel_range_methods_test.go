package typedb

import (
	"strings"
	"testing"
)

func TestRangeMethodLocalAuthority(t *testing.T) {
	dir := t.TempDir()
	ref := PortableReferences()[1]
	writeProjectMetadata(t, dir, ref, `{
		"types":[{"name":"Excel.Range","library":"Excel","source":"typelib","confidence":"generated",
			"methods":[{"name":"AdvancedFilter","return_type":"Boolean"},{"name":"Copy","return_type":"Long"},{"name":"PasteSpecial","return_type":"String"}]}],
		"constants":[{"name":"xlPasteAll","library":"Excel","enum_group":"XlPasteType","value":"123"}]
	}`, nil)
	loaded, err := LoadForProject(dir, ReferenceInventory{References: []Reference{ref}, Complete: true})
	if err != nil {
		t.Fatal(err)
	}
	for name, result := range map[string]string{"AdvancedFilter": "Boolean", "Copy": "Long", "PasteSpecial": "String"} {
		m, ok := loaded.DB.ResolveMember("Excel.Range", name)
		if !ok || m.ReturnType != result || len(m.Parameters) != 0 {
			t.Errorf("lost local %s: %+v", name, m)
		}
	}
	if c, ok := loaded.DB.ResolveConstant("xlPasteAll"); !ok || c.Value != "123" {
		t.Errorf("lost local constant: %+v", c)
	}
}

func TestExcelRangeMethodBatch(t *testing.T) {
	for _, scope := range []string{"matching", "none", "version", "locale", "broken"} {
		t.Run(scope, func(t *testing.T) {
			ref := PortableReferences()[1]
			switch scope {
			case "version":
				ref.Minor++
			case "locale":
				ref.LCID = 1033
			case "broken":
				ref.Broken = true
			}
			refs := []Reference{ref}
			if scope == "none" {
				refs = nil
			}
			loaded, err := LoadEmbeddedForProject(ReferenceInventory{References: refs, Complete: true})
			if err != nil {
				t.Fatal(err)
			}
			if loaded.Complete || loaded.Symbols.Resolve("UnknownRangeMethod", SymbolValue).State != Incomplete {
				t.Fatal("partial catalog must not prove absence")
			}
			for name, args := range map[string]string{
				"AdvancedFilter":    "Action:Excel.XlFilterAction ?CriteriaRange:Variant ?CopyToRange:Variant ?Unique:Variant",
				"CopyFromRecordset": "Data:Variant ?MaxRows:Variant ?MaxColumns:Variant",
				"SpecialCells":      "Type:Excel.XlCellType ?Value:Variant",
				"TextToColumns":     "?Destination:Variant ?DataType:Excel.XlTextParsingType ?TextQualifier:Excel.XlTextQualifier ?ConsecutiveDelimiter:Variant ?Tab:Variant ?Semicolon:Variant ?Comma:Variant ?Space:Variant ?Other:Variant ?OtherChar:Variant ?FieldInfo:Variant ?DecimalSeparator:Variant ?ThousandsSeparator:Variant ?TrailingMinusNumbers:Variant",
				"Copy":              "?Destination:Variant",
				"Cut":               "?Destination:Variant",
				"Delete":            "?Shift:Variant",
				"Insert":            "?Shift:Variant ?CopyOrigin:Variant",
				"AutoFill":          "Destination:Excel.Range ?Type:Excel.XlAutoFillType",
				"PasteSpecial":      "?Paste:Excel.XlPasteType ?Operation:Excel.XlPasteSpecialOperation ?SkipBlanks:Variant ?Transpose:Variant",
				"FindNext":          "?After:Variant",
				"Find":              "What:Variant ?After:Variant ?LookIn:Variant ?LookAt:Variant ?SearchOrder:Variant ?SearchDirection:Variant ?MatchCase:Variant ?MatchByte:Variant ?SearchFormat:Variant",
				"AutoFit":           "", "ClearFormats": "", "ClearContents": "", "ClearNotes": "", "ClearOutline": "",
			} {
				m, ok := loaded.DB.ResolveMember("Excel.Range", name)
				if scope != "matching" {
					if ok {
						t.Errorf("unexpected method %s", name)
					}
					continue
				}
				result := "Variant"
				switch name {
				case "CopyFromRecordset":
					result = "Long"
				case "FindNext", "Find", "SpecialCells":
					result = "Excel.Range"
				}
				var got []string
				for _, p := range m.Parameters {
					part := p.Name + ":" + p.Type
					if p.Optional {
						part = "?" + part
					}
					if p.ParamArray {
						t.Errorf("unexpected ParamArray %s.%s", name, p.Name)
					}
					got = append(got, part)
				}
				if !ok || m.ReturnType != result || strings.Join(got, " ") != args || m.ReadOnly || m.WriteOnly {
					t.Errorf("%s: %+v", name, m)
				}
			}
			region, ok := loaded.DB.ResolveMember("Excel.Range", "CurrentRegion")
			if ok != (scope == "matching") || ok && (region.ReturnType != "Excel.Range" || !region.ReadOnly || region.WriteOnly || len(region.Parameters) != 0) {
				t.Errorf("CurrentRegion: %+v", region)
			}
			for name, want := range map[string]string{
				"xlFilterCopy": "XlFilterAction/2", "xlCellTypeVisible": "XlCellType/12", "xlCellTypeBlanks": "XlCellType/4",
				"xlDelimited": "XlTextParsingType/1", "xlTextQualifierNone": "XlTextQualifier/-4142",
				"xlPasteAll": "XlPasteType/-4104", "xlPasteValues": "XlPasteType/-4163",
				"xlPasteSpecialOperationAdd": "XlPasteSpecialOperation/2", "xlFillDefault": "XlAutoFillType/0",
			} {
				c, ok := loaded.DB.ResolveConstant(name)
				if ok != (scope == "matching") || ok && (c.Library != "Excel" || c.EnumGroup+"/"+c.Value != want || len(loaded.DB.ResolveConstants(name)) != 1) {
					t.Errorf("%s: %+v", name, c)
				}
			}
		})
	}
}
