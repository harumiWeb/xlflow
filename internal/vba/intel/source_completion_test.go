package intel

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

const completionModuleSource = `Attribute VB_Name = "ModTools"
Option Explicit
Public Const PUBLIC_VALUE As Long = 7
Const IMPLICIT_SECRET As Long = 9
Private Const SECRET_VALUE As Long = 8
Public SharedValue As Long
Public Enum PublicMode
    ModeOne = 1
    ModeTwo = 2
End Enum
Private Enum PrivateMode
    SecretMode = 3
End Enum
Public Type PublicRecord
    Value As Long
End Type
Private Type PrivateRecord
    Value As Long
End Type
Public Sub RunTask()
End Sub
Private Sub HiddenTask()
End Sub
Public Function GetValue() As Long
End Function
Public Property Get CurrentValue() As Long
End Property
`

func TestSourceQualifierCompletionContexts(t *testing.T) {
	a := newTestAnalyzer(t)
	a.RootDir = t.TempDir()
	dir := filepath.Join(a.RootDir, "src", "modules")
	if err := os.MkdirAll(dir, 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(dir, "ModTools.bas"), []byte(completionModuleSource), 0o644); err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		line, locals string
		want, absent []string
	}{
		{line: "Mo", want: []string{"ModTools"}},
		{line: "mOd", want: []string{"ModTools"}},
		{line: "Call Mo", want: []string{"ModTools"}},
		{line: "x = Mo", want: []string{"ModTools"}},
		{line: "x = PublicM", want: []string{"PublicMode"}},
		{line: "x = IMPLICIT", absent: []string{"IMPLICIT_SECRET"}},
		{line: "x = ModTools.IMPLICIT", absent: []string{"IMPLICIT_SECRET"}},
		{line: "Dim rec As Mo", want: []string{"ModTools"}},
		{line: "Set obj = New Mo", absent: []string{"ModTools"}},
		{line: "Set obj = New ModTools.", absent: []string{"PublicRecord", "PublicMode", "RunTask", "PUBLIC_VALUE"}},
		{line: "ModTools.", want: []string{"PUBLIC_VALUE", "SharedValue", "PublicMode", "ModeOne", "RunTask", "GetValue", "CurrentValue"}, absent: []string{"PublicRecord", "HiddenTask", "SECRET_VALUE", "SecretMode"}},
		{line: "x = ModTools.", want: []string{"PUBLIC_VALUE", "SharedValue", "PublicMode", "ModeOne", "GetValue", "CurrentValue"}, absent: []string{"RunTask", "PublicRecord"}},
		{line: "x = 1 + ModTools.", want: []string{"PUBLIC_VALUE", "GetValue"}, absent: []string{"RunTask", "PublicRecord"}},
		{line: "Debug.Print ModTools.", want: []string{"PUBLIC_VALUE", "GetValue"}, absent: []string{"RunTask"}},
		{line: "Foo ModTools.", want: []string{"PUBLIC_VALUE"}, absent: []string{"RunTask"}},
		{line: "If True Then ModTools.", want: []string{"RunTask"}},
		{line: "If True Then Call ModTools.", want: []string{"RunTask"}, absent: []string{"PUBLIC_VALUE"}},
		{line: "Call ModTools.", want: []string{"RunTask", "GetValue"}, absent: []string{"PUBLIC_VALUE", "SharedValue", "ModeOne", "PublicRecord", "CurrentValue"}},
		{line: "Dim rec As ModTools.", want: []string{"PublicRecord"}, absent: []string{"PublicMode", "PrivateRecord", "RunTask", "PUBLIC_VALUE", "GetValue"}},
		{line: "Dim rec As ModTools.Pu", want: []string{"PublicRecord"}},
		{line: "x = PublicMode.", want: []string{"ModeOne", "ModeTwo"}, absent: []string{"RunTask", "PublicMode", "SecretMode"}},
		{line: "x = ModTools.PublicMode.", want: []string{"ModeOne", "ModeTwo"}},
		{line: "Call PublicMode.", absent: []string{"ModeOne", "ModeTwo"}},
		{line: "Dim e As PublicMode.", absent: []string{"ModeOne", "ModeTwo"}},
		{line: "x = Mode", want: []string{"ModeOne", "ModeTwo"}},
		{line: "x = PrivateMode.", absent: []string{"SecretMode"}},
		{line: "Call Mo", locals: "Dim ModTools As Variant", absent: []string{"ModTools"}},
		{line: "Dim rec As Mo", locals: "Dim ModTools As Variant", want: []string{"ModTools"}},
		{line: "Dim rec As ModTools.", locals: "Dim ModTools As Variant", want: []string{"PublicRecord"}, absent: []string{"PUBLIC_VALUE"}},
		{line: "ModTools.", locals: "Dim ModTools As Variant", absent: []string{"PUBLIC_VALUE", "RunTask"}},
		{line: "PublicMode.", locals: "Dim PublicMode As Variant", absent: []string{"ModeOne"}},
		{line: "ModTools.", locals: "Dim ModTools As Worksheet", want: []string{"Range"}, absent: []string{"PUBLIC_VALUE", "RunTask"}},
		{line: "' Mod", absent: []string{"ModTools"}},
		{line: `x = "Mod`, absent: []string{"ModTools"}},
	} {
		t.Run(tc.line+"/"+tc.locals, func(t *testing.T) {
			doc := Document{Path: filepath.Join(dir, "Consumer.bas"), ModuleKind: "standard",
				Source: "Option Explicit\nSub Probe()\n    " + tc.locals + "\n    " + tc.line + "\nEnd Sub\n"}
			items, err := a.Completions(doc, Position{Line: 3, Character: utf16Len("    " + tc.line)}, []Document{doc})
			if err != nil {
				t.Fatal(err)
			}
			for _, name := range tc.want {
				if !hasCompletion(items, name) {
					t.Errorf("missing %s: %+v", name, items)
				}
			}
			for _, name := range tc.absent {
				if hasCompletion(items, name) {
					t.Errorf("unexpected %s: %+v", name, items)
				}
			}
		})
	}
	// The declaration index must use an unsaved Attribute name and declarations,
	// masking the old file without changing the source-root classification.
	lib := Document{Path: filepath.Join(dir, "ModTools.bas"), ModuleKind: "standard",
		Source: strings.ReplaceAll(completionModuleSource, "ModTools", "FreshTools")}
	consumer := Document{Path: filepath.Join(dir, "Consumer.bas"), ModuleKind: "standard", Source: "Sub Probe()\n    Fr\nEnd Sub\n"}
	items, err := a.Completions(consumer, Position{Line: 1, Character: 6}, []Document{lib})
	if err != nil || !hasCompletion(items, "FreshTools") || hasCompletion(items, "ModTools") {
		t.Fatalf("unsaved module name: %+v, %v", items, err)
	}
	consumer.Source = "Sub Probe()\n    x = FreshTools.PU\nEnd Sub\n"
	items, err = a.Completions(consumer, Position{Line: 1, Character: 21}, []Document{lib})
	if err != nil || !hasCompletion(items, "PUBLIC_VALUE") {
		t.Fatalf("unsaved module member: %+v, %v", items, err)
	}
	for _, tc := range []struct{ line, want string }{
		{"x = ModTools.SECRET", "SECRET_VALUE"},
		{"x = ModTools.IMPLICIT", "IMPLICIT_SECRET"},
		{"Call ModTools.Hid", "HiddenTask"},
		{"Dim rec As ModTools.PrivateR", "PrivateRecord"},
	} {
		self := Document{Path: lib.Path, ModuleKind: "standard", Source: completionModuleSource + "\nSub LocalProbe()\n    " + tc.line + "\nEnd Sub\n"}
		pos := Position{Line: strings.Count(completionModuleSource, "\n") + 2, Character: utf16Len("    " + tc.line)}
		items, err := a.Completions(self, pos, []Document{self})
		if err != nil || !hasCompletion(items, tc.want) {
			t.Fatalf("self-qualified %s: %+v, %v", tc.line, items, err)
		}
	}
	lib.Source = strings.ReplaceAll(lib.Source, "FreshTools", "補助工具")
	consumer.Source = "Sub Probe()\n    x = \"😀\": Call 補助\nEnd Sub\n"
	pos := Position{Line: 1, Character: utf16Len("    x = \"😀\": Call 補助")}
	items, err = a.Completions(consumer, pos, []Document{lib, consumer})
	if err != nil || !hasCompletion(items, "補助工具") {
		t.Fatalf("Unicode qualifier: %+v, %v", items, err)
	}
	for _, item := range items {
		if item.Label == "補助工具" && (item.ReplaceRange == nil || item.ReplaceRange.Start.Character != pos.Character-2) {
			t.Fatalf("UTF-16 qualifier edit: %+v", item.ReplaceRange)
		}
	}
	consumer.Source = "Sub Probe()\n    x = 補助工具.PU\nEnd Sub\n"
	items, err = a.Completions(consumer, Position{Line: 1, Character: utf16Len("    x = 補助工具.PU")}, []Document{lib, consumer})
	if err != nil || !hasCompletion(items, "PUBLIC_VALUE") {
		t.Fatalf("Unicode module member: %+v, %v", items, err)
	}
	lib.Source = strings.ReplaceAll(lib.Source, "補助工具", "Excel")
	consumer.Source = "Sub Probe()\n    Excel.\nEnd Sub\n"
	items, err = a.Completions(consumer, Position{Line: 1, Character: 10}, []Document{lib, consumer})
	if err != nil || !hasCompletion(items, "PUBLIC_VALUE") || hasCompletion(items, "Workbook") {
		t.Fatalf("source module precedes COM namespace: %+v, %v", items, err)
	}
	other := Document{Path: filepath.Join(dir, "Other.bas"), ModuleKind: "standard", Source: "Attribute VB_Name = \"Other\"\nPublic Enum PublicMode\nModeOther = 3\nEnd Enum\n"}
	consumer.Source = "Sub Probe()\n    x = PublicMode.\nEnd Sub\n"
	items, err = a.Completions(consumer, Position{Line: 1, Character: 19}, []Document{other, consumer})
	if err != nil || hasCompletion(items, "ModeOne") || hasCompletion(items, "ModeOther") {
		t.Fatalf("ambiguous Enum qualifier: %+v, %v", items, err)
	}
	consumer.Source = "Sub Probe(ByVal ModTools As Worksheet)\n    ModTools.\nEnd Sub\n"
	items, err = a.Completions(consumer, Position{Line: 1, Character: 13}, []Document{consumer})
	if err != nil || !hasCompletion(items, "Range") || hasCompletion(items, "PUBLIC_VALUE") {
		t.Fatalf("parameter shadows module: %+v, %v", items, err)
	}
	class := Document{Path: filepath.Join(a.RootDir, "src", "classes", "ClassTools.cls"), ModuleKind: "class", Source: "Attribute VB_Name = \"ClassTools\"\nAttribute VB_PredeclaredId = True\nPublic Sub ClassTask()\nEnd Sub\n"}
	consumer.Source = "Sub Probe()\n    ClassTools.\nEnd Sub\n"
	items, err = a.Completions(consumer, Position{Line: 1, Character: 15}, []Document{consumer, class})
	if err != nil || !hasCompletion(items, "ClassTask") {
		t.Fatalf("predeclared class qualifier: %+v, %v", items, err)
	}
	class.Source = strings.ReplaceAll(class.Source, "True", "False")
	items, err = a.Completions(consumer, Position{Line: 1, Character: 15}, []Document{consumer, class})
	if err != nil || hasCompletion(items, "ClassTask") {
		t.Fatalf("ordinary class is not a value qualifier: %+v, %v", items, err)
	}
}
