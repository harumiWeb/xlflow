package lspserver

import (
	"testing"

	"github.com/harumiWeb/xlflow/internal/vba/intel"
)

// BenchmarkIssue1022ReadyHover is a control for the existing cold conditional
// edit benchmark. Initial project indexing and the first hover finish before
// timing, so background catalog construction cannot enter an edit sample.
// Keep this fixture compatible with the pre-reference-resolution baseline.
func BenchmarkIssue1022ReadyHover(b *testing.B) {
	fixture, source := makeIssue756OrdinaryFixture(b)
	fixture.largeSource = "#Const Feature = False\n" + source + "#If Feature Then\nPrivate Const First = 1\n#Else\nPrivate Const Second = 2\n#End If\n"
	s := newLSPBenchmarkServer(b, fixture)
	if err := s.analysis.waitReady(); err != nil {
		b.Fatal(err)
	}
	line := benchmarkSourceLine(fixture.largeSource, "    Call ProjectTarget(1)")
	column := len("    Call ProjectTarget(")
	position := intel.Position{Line: line, Character: 12}
	doc, err := s.docs.getOrRead(fixture.largeURI)
	if err != nil {
		b.Fatal(err)
	}
	if result, err := s.analyzer.Hover(doc, position, []intel.Document{doc}); err != nil || result == nil {
		b.Fatalf("prime hover=%v err=%v", result, err)
	}
	constants := len(s.analyzer.DB.AllConstantsList())
	var parses uint64
	var version int32 = 1
	b.ReportAllocs()
	for b.Loop() {
		text := "2"
		if version%2 == 0 {
			text = "1"
		}
		version++
		changed, applied, err := s.docs.applyChanges(fixture.largeURI, []documentContentChange{{rng: protocolRange(line, column, line, column+1), text: text}}, version)
		if err != nil || !applied {
			b.Fatalf("edit applied=%t err=%v", applied, err)
		}
		if result, err := s.analyzer.Hover(changed, position, []intel.Document{changed}); err != nil || result == nil {
			b.Fatalf("hover=%v err=%v", result, err)
		}
		parses += changed.Snapshot.ParseCount()
	}
	b.ReportMetric(float64(constants), "catalog-constants")
	b.ReportMetric(float64(parses)/float64(b.N), "parses/op")
}
