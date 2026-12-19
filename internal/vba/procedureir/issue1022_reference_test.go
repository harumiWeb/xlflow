package procedureir

import (
	"context"
	"reflect"
	"strings"
	"testing"
)

const issue1022Source = `Option Explicit
Public Sub Example()
    Dim x As Variant
    x = fmShowDropButtonAlways
    x = UndefinedConstXYZ
    Debug.Print AlsoUndefined
    y = 1
End Sub
`

func TestIssue1022ReferenceCollectionBaseline(t *testing.T) {
	doc, err := BuildSource(BuildOptions{Path: "Main.bas"}, []byte(issue1022Source))
	if err != nil {
		t.Fatal(err)
	}
	if doc.Parse.HasError || doc.Parse.HasMissing {
		t.Fatalf("parse=%+v", doc.Parse)
	}
	var reads []string
	for _, proc := range doc.Procedures {
		for _, access := range proc.Accesses {
			if access.Mode == AccessRead {
				reads = append(reads, access.Name)
			}
		}
	}
	want := []string{"fmShowDropButtonAlways", "UndefinedConstXYZ", "Debug", "AlsoUndefined"}
	if !reflect.DeepEqual(reads, want) {
		t.Fatalf("reads=%v, want %v", reads, want)
	}
}

func TestIssue1022ContextsBaseline(t *testing.T) {
	source := []byte(`Option Explicit
Public Function Example(ByVal arg As Long) As Long
    Dim values(2) As Long, i As Long
    On Error GoTo Failed
    GoSub Failed
    If MissingCondition Then Debug.Print MissingArgument
    For i = MissingStart To MissingEnd Step MissingStep
        values(MissingIndex) = MissingValue
    Next i
    Do While MissingLoop
        Debug.Print MissingPrint
    Loop
    Example = MissingReturn
    Call Consume(named:=MissingNamed)
Failed:
    Resume Finished
Finished:
End Function
`)
	doc, err := BuildSource(BuildOptions{Path: "Main.bas"}, source)
	if err != nil {
		t.Fatal(err)
	}
	if doc.Parse.HasError || doc.Parse.HasMissing {
		t.Fatalf("parse=%+v", doc.Parse)
	}
	got := map[string]bool{}
	for _, proc := range doc.Procedures {
		for _, a := range proc.Accesses {
			got[a.Name] = true
		}
	}
	for _, name := range []string{"MissingCondition", "MissingArgument", "MissingStart", "MissingEnd", "MissingStep", "MissingIndex", "MissingValue", "MissingLoop", "MissingPrint", "MissingReturn", "MissingNamed"} {
		if !got[name] {
			t.Errorf("missing reference %s", name)
		}
	}
	for _, name := range []string{"Failed", "Finished", "named", "Consume", "Print", "arg", "Long"} {
		if got[name] {
			t.Errorf("non-value identifier %s collected", name)
		}
	}
}

func TestIssue1022ComputedTransferCollectsOnlySelector(t *testing.T) {
	for _, transfer := range []string{"GoTo", "GoSub"} {
		source := "Option Explicit\nPublic Sub Example()\nOn MissingSelector " + transfer + " FirstLabel, SecondLabel\nFirstLabel:\nSecondLabel:\nEnd Sub\n"
		doc, err := BuildSource(BuildOptions{Path: "Main.bas"}, []byte(source))
		if err != nil {
			t.Fatal(err)
		}
		if doc.Parse.HasError || doc.Parse.HasMissing {
			t.Fatalf("parse=%+v", doc.Parse)
		}
		var reads []string
		for _, proc := range doc.Procedures {
			for _, a := range proc.Accesses {
				if a.Mode == AccessRead {
					reads = append(reads, a.Name)
				}
			}
		}
		if !reflect.DeepEqual(reads, []string{"MissingSelector"}) {
			t.Errorf("%s reads=%v", transfer, reads)
		}
	}
}

func TestIssue1022LoopCloserDoesNotDuplicateUndeclaredControl(t *testing.T) {
	doc, err := BuildSource(BuildOptions{Path: "Main.bas"}, []byte("Option Explicit\nPublic Sub Example()\nFor missingLoop = 1 To 2\nNext missingLoop\nEnd Sub\n"))
	if err != nil {
		t.Fatal(err)
	}
	resolver := ValueResolver{Project: BuildProjectResolver([]DocumentIR{doc}, nil, true), External: func(SymbolReference) SymbolResolution {
		return SymbolResolution{Status: ResolutionUndeclared, Scope: ScopeUnresolved}
	}}
	got, err := ValueReferenceDiagnosticsContext(context.Background(), ResolveView(doc, resolver))
	if err != nil || len(got) != 0 {
		t.Fatalf("Next is loop-control metadata, not a second value read: %+v %v", got, err)
	}
}

func TestIssue1022ReferenceResolutionCompleteness(t *testing.T) {
	doc, err := BuildSource(BuildOptions{Path: "Main.bas"}, []byte(issue1022Source))
	if err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name            string
		projectComplete bool
		external        ResolutionStatus
		want            int
	}{
		{"complete", true, ResolutionUndeclared, 3},
		{"plain external miss", true, ResolutionUnresolved, 0},
		{"partial references", true, ResolutionIncomplete, 0},
		{"partial project", false, ResolutionUndeclared, 0},
		{"resolved", true, ResolutionMatched, 0},
	} {
		t.Run(tc.name, func(t *testing.T) {
			project := BuildProjectResolver([]DocumentIR{doc}, nil, tc.projectComplete)
			resolver := ValueResolver{Project: project, External: func(ref SymbolReference) SymbolResolution {
				status := tc.external
				if ref.Name == "Debug" {
					status = ResolutionMatched
				}
				return SymbolResolution{Status: status, Scope: ScopeUnresolved}
			}}
			got, err := ValueReferenceDiagnosticsContext(context.Background(), ResolveView(doc, resolver))
			if err != nil {
				t.Fatal(err)
			}
			if len(got) != tc.want {
				t.Fatalf("diagnostics=%+v, want %d", got, tc.want)
			}
			for _, d := range got {
				if string([]byte(issue1022Source)[d.Range.StartByte:d.Range.EndByte]) == "" {
					t.Fatalf("empty range %+v", d)
				}
			}
		})
	}
	ctx, cancel := context.WithCancel(context.Background())
	cancel()
	if _, err := ValueReferenceDiagnosticsContext(ctx, ResolveView(doc, nil)); err != context.Canceled {
		t.Fatalf("cancel=%v", err)
	}
	if got, err := ValueReferenceDiagnosticsContext(context.Background(), ResolveView(doc, BuildProjectResolver([]DocumentIR{doc}, nil, true))); err != nil || len(got) != 0 {
		t.Fatalf("project-only miss diagnosed: %+v %v", got, err)
	}
}

func TestIssue1022ImplicitFunctionAndPropertyReads(t *testing.T) {
	source := []byte(`Option Explicit
Public Function GetValue() As Long
    GetValue = 1
End Function
Public Property Get Item() As Long
    Item = GetValue
End Property
Public Sub Example()
    Debug.Print Item, GetValue, Main.GetValue
End Sub
`)
	doc, err := BuildSource(BuildOptions{Path: "Main.bas"}, source)
	if err != nil {
		t.Fatal(err)
	}
	resolver := ValueResolver{Project: BuildProjectResolver([]DocumentIR{doc}, nil, true), External: func(ref SymbolReference) SymbolResolution {
		status := ResolutionUndeclared
		if strings.EqualFold(ref.Name, "Debug") {
			status = ResolutionMatched
		}
		return SymbolResolution{Status: status, Scope: ScopeUnresolved}
	}}
	got, err := ValueReferenceDiagnosticsContext(context.Background(), ResolveView(doc, resolver))
	if err != nil || len(got) > 0 {
		t.Fatalf("diagnostics=%+v err=%v", got, err)
	}
}
