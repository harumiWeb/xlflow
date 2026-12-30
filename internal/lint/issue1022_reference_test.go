package lint

import (
	"context"
	"testing"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
)

func TestContinuedFormMemberPreservesNeighboringVB029(t *testing.T) {
	const source = "Option Explicit\nPrivate Sub UserForm_Initialize()\n Me.ComboBox1. _\n  ShowDropButtonWhen = 2: missing = 3\nEnd Sub\n"
	ir, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Dialog.bas", ModuleKind: "form"}, []byte(source))
	if err != nil {
		t.Fatal(err)
	}
	issues, err := (Linter{Config: config.Default()}).UndeclaredVariablesFromIRContext(t.Context(), "Dialog.bas", source, ir)
	if err != nil {
		t.Fatal(err)
	}
	if got := issuesByCode(issues, "VB029"); len(got) != 1 || got[0].Symbol != "missing" || got[0].Line != 4 {
		t.Fatalf("expected only the independent assignment to be reported: %+v", got)
	}
}

func TestIssue1022IncompleteSourcePreservesAssignmentDetection(t *testing.T) {
	issues, err := (Linter{Config: config.Default()}).LintSource("Main.bas", []byte(`Option Explicit
Public Sub Example()
    Dim x As Variant
    x = fmShowDropButtonAlways
    x = UndefinedConstXYZ
    Debug.Print AlsoUndefined
    y = 1
End Sub
`))
	if err != nil {
		t.Fatal(err)
	}
	got := issuesByCode(issues, "VB029")
	if len(got) != 1 || got[0].Symbol != "y" {
		t.Fatalf("incomplete source=%+v", got)
	}
}

func TestContinuedOptionExplicitPreservesLocalAssignments(t *testing.T) {
	for _, header := range []string{"Option _\n Explicit\n", "Option _\r\n Explicit\r\n"} {
		issues, err := (Linter{Config: config.Default()}).LintSource("Main.bas", []byte(header+"Public Sub Example()\nDim result As Variant\nresult = MissingRead\ny = 1\nEnd Sub\n"))
		if err != nil {
			t.Fatal(err)
		}
		got := issuesByCode(issues, "VB029")
		if len(got) != 1 || got[0].Symbol != "y" {
			t.Fatalf("without external evidence only the local assignment is provable: %+v", got)
		}
	}
}

func TestIssue1022ProcedureReadDoesNotDeclareWriteTarget(t *testing.T) {
	source := "Option Explicit\nPublic Sub Example()\nOtherWork = 1\nFor OtherLoop = 1 To 2\nNext OtherLoop\nSharedValue = 1\nDebug.Print OtherValue\nEnd Sub\n"
	main, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Main.bas"}, []byte(source))
	if err != nil {
		t.Fatal(err)
	}
	helper, err := procedureir.BuildSource(procedureir.BuildOptions{Path: "Helper.bas"}, []byte("Option Explicit\nPublic SharedValue As Long\nPublic Sub OtherWork()\nEnd Sub\nPublic Function OtherLoop() As Long\nEnd Function\nPublic Function OtherValue() As Long\nEnd Function\n"))
	if err != nil {
		t.Fatal(err)
	}
	resolver := procedureir.ValueResolver{Project: procedureir.BuildProjectResolver([]procedureir.DocumentIR{main, helper}, nil, true)}
	l := Linter{Config: config.Default(), ValueResolver: resolver}
	issues, err := l.UndeclaredVariablesFromIRContext(context.Background(), "Main.bas", source, main)
	if err != nil {
		t.Fatal(err)
	}
	got := issuesByCode(issues, "VB029")
	if len(got) != 2 || got[0].Symbol != "OtherWork" || got[1].Symbol != "OtherLoop" {
		t.Fatalf("write diagnostics=%+v", got)
	}
	ref := procedureir.SymbolReference{Name: "OtherValue", Module: "Main", Caller: procedureir.ProcedureRef{QualifiedName: "Main.Example"}}
	if got := resolver.ResolveSymbol(ref).Status; got != procedureir.ResolutionMatched {
		t.Fatalf("implicit function read=%s", got)
	}
}
