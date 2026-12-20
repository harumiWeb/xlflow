package refmetadata

// ReviewCase keeps the same source and exact VB029 tokens across the CLI,
// request analyzer, and actual LSP publication regressions.
type ReviewCase struct {
	Name, Main, Helper string
	Missing            []string
}

func ReviewCases() []ReviewCase {
	return []ReviewCase{
		{Name: "tab explicit", Main: "Option\tExplicit\nPublic Sub Example()\nDebug.Print MissingRead\nMissingWrite = 1\nFor MissingLoop = 1 To 2\nNext MissingLoop\nEnd Sub\n", Missing: []string{"MissingRead", "MissingWrite", "MissingLoop"}},
		{Name: "multiple space explicit", Main: "Option    Explicit\nPublic Sub Example()\nDebug.Print MissingRead\nEnd Sub\n", Missing: []string{"MissingRead"}},
		{Name: "computed goto labels", Main: "Option Explicit\nPublic Sub Example()\nDim selector As Long\nOn selector GoTo FirstLabel, SecondLabel\nFirstLabel:\nSecondLabel:\nEnd Sub\n"},
		{Name: "computed gosub selector", Main: "Option Explicit\nPublic Sub Example()\nOn MissingSelector GoSub FirstLabel, SecondLabel\nFirstLabel:\nSecondLabel:\nEnd Sub\n", Missing: []string{"MissingSelector"}},
		{Name: "procedure writes versus reads", Main: "Option Explicit\nPublic Sub Example()\nOtherWork = 1\nFor OtherLoop = 1 To 2\nNext OtherLoop\nSharedValue = 1\nDebug.Print OtherValue\nEnd Sub\n", Helper: "Option Explicit\nPublic SharedValue As Long\nPublic Sub OtherWork()\nEnd Sub\nPublic Function OtherLoop() As Long\nEnd Function\nPublic Function OtherValue() As Long\nEnd Function\n", Missing: []string{"OtherWork", "OtherLoop"}},
		{Name: "sibling parameter isolation", Main: "Option Explicit\nPublic Sub Example()\nDebug.Print MissingRead, LocalOnly, SharedValue\nEnd Sub\n", Helper: "Option Explicit\nPublic Const SharedValue As Long = 1\nPublic Sub Example(ByVal MissingRead As Long)\nDim LocalOnly As Long\nDebug.Print MissingRead, LocalOnly\nEnd Sub\n", Missing: []string{"MissingRead", "LocalOnly"}},
	}
}
