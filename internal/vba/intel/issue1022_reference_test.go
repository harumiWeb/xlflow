package intel

import "testing"

func TestIssue1022EditorBaseline(t *testing.T) {
	a := newTestAnalyzer(t)
	doc := Document{Path: "Main.bas", Source: `Option Explicit
Public Sub Example()
    Dim x As Variant
    x = fmShowDropButtonAlways
    x = UndefinedConstXYZ
    Debug.Print AlsoUndefined
    y = 1
End Sub
`}
	t.Logf("VB029=%+v", diagnosticsByCode(a.Diagnostics(doc), "VB029"))
}
