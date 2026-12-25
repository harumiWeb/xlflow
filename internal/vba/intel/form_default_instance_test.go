package intel

import (
	"context"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vba/ast"
)

func explicitOwnedFormDocument(t *testing.T, body string) Document {
	t.Helper()
	return Document{
		Path:       filepath.Join(t.TempDir(), "DifferentFilename.frm"),
		ModuleKind: "form",
		Source: "VERSION 5.00\n" +
			"Begin VB.UserForm CustomerForm\n" +
			" Begin MSForms.TextBox txtName\n End\nEnd\n" +
			"Attribute VB_Name = \"CustomerForm\"\n" +
			"Attribute VB_PredeclaredId = True\n" +
			"Option Explicit\nPrivate Sub UserForm_Initialize()\n" + body + "\nEnd Sub\n",
	}
}

func ownedFormExpressionPosition(t *testing.T, doc Document, expr string) Position {
	t.Helper()
	for i, line := range strings.Split(doc.Source, "\n") {
		if strings.HasPrefix(strings.TrimSpace(line), expr+" =") {
			start := strings.Index(line, expr) + strings.LastIndex(expr, ".") + 1
			return Position{Line: i, Character: utf16Len(line[:start]) + 2}
		}
	}
	t.Fatalf("expression %q missing from source", expr)
	return Position{}
}

func TestExplicitOwnedFormDefaultInstancePositives(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.SourceOnly = true
	analyzer.TypeDBResolutionIncomplete = true
	for _, expr := range []string{"CustomerForm.txtName.Text", "customerform.txtName.Text", "Me.txtName.Text", "txtName.Text", `Me.Controls("txtName").Text`, `CustomerForm.Controls("txtName").Text`, "Me.Caption"} {
		t.Run(expr, func(t *testing.T) {
			doc := explicitOwnedFormDocument(t, " "+expr+` = "owned"`)
			pos := ownedFormExpressionPosition(t, doc, expr)
			want := "Text"
			if strings.HasSuffix(expr, ".Caption") {
				want = "Caption"
			}
			items, err := analyzer.Completions(doc, pos, []Document{doc})
			if err != nil || !hasCompletion(items, want) {
				t.Fatalf("completion = %+v, %v; want %s", items, err, want)
			}
			hover, err := analyzer.Hover(doc, pos, []Document{doc})
			if err != nil || hover == nil || !strings.Contains(hover.Contents, want+" As String") {
				t.Fatalf("hover = %+v, %v", hover, err)
			}
			if typ, known := analyzer.ResolveDocumentExpressionTypeAt(doc, expr, pos.Line); !known || typ != "String" {
				t.Fatalf("expression = %q, %v; want String", typ, known)
			}
			resolver, ready := analyzer.NewDocumentExpressionTypeResolver(doc)
			if !ready {
				t.Fatal("revision resolver unavailable")
			}
			if typ, known := resolver.ResolveAt(expr, pos.Line); !known || typ != "String" {
				t.Fatalf("prepared expression = %q, %v; want String", typ, known)
			}
		})
	}
	doc := explicitOwnedFormDocument(t, ` CustomerForm.txtName.Text = "owned"`)
	syms, err := analyzer.DocumentSymbols(doc)
	if err != nil {
		t.Fatal(err)
	}
	for _, sym := range syms {
		if sym.Name == "txtName" && sym.Kind == "field" {
			if sym.ReturnType != "MSForms.TextBox" {
				t.Fatalf("control field = %+v", sym)
			}
			return
		}
	}
	t.Fatal("control field missing")
}

func TestExplicitOwnedFormDefaultInstanceWithholdsUnsupportedSources(t *testing.T) {
	for _, mode := range []string{"false", "missing", "unknown", "quoted true", "duplicate attribute", "missing identity", "mismatched identity", "class kind", "unknown kind", "non-frm", "conditional", "incomplete designer", "unknown root", "duplicate control", "local Object", "local Variant", "parameter", "module value", "same-named control", "recovered code"} {
		t.Run(mode, func(t *testing.T) {
			analyzer := newTestAnalyzer(t)
			analyzer.SourceOnly = true
			expr := "CustomerForm.txtName.Text"
			doc := explicitOwnedFormDocument(t, " "+expr+` = "owned"`)
			switch mode {
			case "false", "unknown", "quoted true":
				value := map[string]string{"false": "False", "unknown": "UnknownFlag", "quoted true": `"True"`}[mode]
				doc.Source = strings.Replace(doc.Source, "VB_PredeclaredId = True", "VB_PredeclaredId = "+value, 1)
			case "missing":
				doc.Source = strings.Replace(doc.Source, "Attribute VB_PredeclaredId = True\n", "", 1)
			case "duplicate attribute":
				doc.Source = strings.Replace(doc.Source, "Attribute VB_PredeclaredId = True", "Attribute VB_PredeclaredId = False\nAttribute VB_PredeclaredId = True", 1)
			case "missing identity":
				doc.Source = strings.Replace(doc.Source, "Attribute VB_Name = \"CustomerForm\"\n", "", 1)
			case "mismatched identity":
				doc.Source = strings.Replace(doc.Source, "VB_Name = \"CustomerForm\"", "VB_Name = \"OtherForm\"", 1)
			case "class kind", "unknown kind":
				doc.ModuleKind = map[string]string{"class kind": "class", "unknown kind": ""}[mode]
			case "non-frm":
				doc.Path = strings.TrimSuffix(doc.Path, ".frm") + ".bas"
			case "conditional":
				doc.Source = strings.Replace(doc.Source, "Attribute VB_PredeclaredId = True", "#If UnknownFlag Then\nAttribute VB_PredeclaredId = True\n#End If", 1)
			case "incomplete designer":
				doc.Source = strings.Replace(doc.Source, " End\nEnd\n", " End\n", 1)
			case "unknown root":
				doc.Source = strings.Replace(doc.Source, "Begin VB.UserForm", "Begin Vendor.Unknown", 1)
			case "duplicate control":
				doc.Source = strings.Replace(doc.Source, " End\nEnd\n", " End\n Begin MSForms.Label txtName\n End\nEnd\n", 1)
			case "local Object", "local Variant":
				kind := strings.TrimPrefix(mode, "local ")
				doc.Source = strings.Replace(doc.Source, "Private Sub UserForm_Initialize()\n", "Private Sub UserForm_Initialize()\n Dim CustomerForm As "+kind+"\n", 1)
			case "parameter":
				doc.Source = strings.Replace(doc.Source, "UserForm_Initialize()", "UserForm_Initialize(CustomerForm As Object)", 1)
			case "module value":
				doc.Source = strings.Replace(doc.Source, "Option Explicit\n", "Option Explicit\nPrivate CustomerForm As Object\n", 1)
			case "same-named control":
				doc.Source = strings.Replace(doc.Source, " End\nEnd\n", " End\n Begin MSForms.TextBox CustomerForm\n End\nEnd\n", 1)
			case "recovered code":
				doc.Source = strings.Replace(doc.Source, "End Sub", "End Sub\n???", 1)
			}
			pos := ownedFormExpressionPosition(t, doc, expr)
			if typ, known := analyzer.ResolveDocumentExpressionTypeAt(doc, expr, pos.Line); known {
				t.Fatalf("unsupported source acquired type %q", typ)
			}
			items, err := analyzer.Completions(doc, pos, []Document{doc})
			if err != nil || hasCompletion(items, "Text") {
				t.Fatalf("unsupported source completion = %+v, %v", items, err)
			}
			hover, err := analyzer.Hover(doc, pos, []Document{doc})
			if err != nil || hover != nil {
				t.Fatalf("unsupported source hover = %+v, %v", hover, err)
			}
			if mode != "local Object" && mode != "local Variant" && mode != "parameter" && mode != "module value" {
				syms, err := analyzer.DocumentSymbols(doc)
				if err != nil {
					t.Fatal(err)
				}
				for _, sym := range syms {
					if sym.Kind == "field" && sym.ReturnType != "" {
						t.Fatalf("unsupported source acquired a control-field type: %+v", sym)
					}
				}
			}
		})
	}
}

func TestExplicitOwnedFormDefaultInstancePartialReferenceOrder(t *testing.T) {
	refs := typedb.PortableReferences()
	for _, reverse := range []bool{false, true} {
		ordered := append([]typedb.Reference(nil), refs...)
		if reverse {
			for i, j := 0, len(ordered)-1; i < j; i, j = i+1, j-1 {
				ordered[i], ordered[j] = ordered[j], ordered[i]
			}
		}
		loaded, err := typedb.LoadEmbeddedForProject(typedb.ReferenceInventory{References: ordered, Complete: false})
		if err != nil {
			t.Fatal(err)
		}
		if loaded.Complete || loaded.Symbols.Resolve("OwnedUnknownValue", typedb.SymbolValue).State != typedb.Incomplete {
			t.Fatal("partial profile acquired absence authority")
		}
		analyzer := newTestAnalyzer(t)
		analyzer.DB = loaded.DB
		analyzer.ValueSymbols = loaded.Symbols
		analyzer.SourceOnly = true
		analyzer.TypeDBResolutionIncomplete = true
		doc := explicitOwnedFormDocument(t, ` CustomerForm.txtName.Text = "owned"`)
		pos := ownedFormExpressionPosition(t, doc, "CustomerForm.txtName.Text")
		if typ, known := analyzer.ResolveDocumentExpressionTypeAt(doc, "CustomerForm.txtName.Text", pos.Line); !known || typ != "String" {
			t.Fatalf("reverse %v: %q, %v", reverse, typ, known)
		}
		if typ, known := analyzer.ResolveDocumentExpressionTypeAt(doc, "CustomerForm.unknown.Text", pos.Line); known {
			t.Fatalf("unknown control acquired type %q", typ)
		}
	}
}

func TestExplicitOwnedFormDefaultInstanceDoesNotInventMissingMetadata(t *testing.T) {
	loaded, err := typedb.LoadEmbeddedForProject(typedb.ReferenceInventory{Complete: false})
	if err != nil {
		t.Fatal(err)
	}
	analyzer := newTestAnalyzer(t)
	analyzer.SourceOnly = true
	analyzer.DB = loaded.DB
	analyzer.ValueSymbols = loaded.Symbols
	analyzer.TypeDBResolutionIncomplete = true
	doc := explicitOwnedFormDocument(t, " CustomerForm.txtName.Text = \"owned\"\n Debug.Print OwnedUnknownValue")
	pos := ownedFormExpressionPosition(t, doc, "CustomerForm.txtName.Text")
	if typ, known := analyzer.ResolveDocumentExpressionTypeAt(doc, "CustomerForm.txtName.Text", pos.Line); known {
		t.Fatalf("missing member metadata acquired type %q", typ)
	}
	syms, err := analyzer.DocumentSymbols(doc)
	if err != nil {
		t.Fatal(err)
	}
	for _, sym := range syms {
		if sym.Kind == "field" && sym.ReturnType != "" {
			t.Fatalf("missing type metadata acquired a control return type: %+v", sym)
		}
	}
	for _, diagnostic := range analyzer.Diagnostics(doc) {
		if diagnostic.Code == "VB029" {
			t.Fatalf("partial form positive enabled absence: %+v", diagnostic)
		}
	}
}

func TestExplicitOwnedFormDefaultInstanceDoesNotAssociateOtherSources(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.SourceOnly = true
	form := explicitOwnedFormDocument(t, ` CustomerForm.txtName.Text = "owned"`)
	for _, mode := range []string{"external", "split", "FormSpec-only", "same-named class"} {
		t.Run(mode, func(t *testing.T) {
			doc := Document{Path: filepath.Join(t.TempDir(), "Main.bas"), ModuleKind: "standard", Source: "Option Explicit\nSub Main()\n CustomerForm.txtName.Text = \"owned\"\nEnd Sub\n"}
			open := []Document{form, doc}
			switch mode {
			case "split", "FormSpec-only":
				doc.Path = filepath.Join(t.TempDir(), "forms", "code", "CustomerForm.bas")
				doc.ModuleKind = "form"
				if mode == "FormSpec-only" {
					open[0] = Document{Path: "forms/specs/CustomerForm.json", Source: `{"schemaVersion":1,"kind":"xlflow.userform","basis":"designer","form":{"name":"CustomerForm"},"controls":[{"id":"txtName","name":"txtName","type":"TextBox"}]}`}
				}
			case "same-named class":
				open[0] = Document{Path: "classes/CustomerForm.cls", ModuleKind: "class", Source: "Attribute VB_Name = \"CustomerForm\"\nAttribute VB_PredeclaredId = True\nPublic txtName As MSForms.TextBox\n"}
			}
			open[1] = doc
			pos := ownedFormExpressionPosition(t, doc, "CustomerForm.txtName.Text")
			if typ, known := analyzer.ResolveDocumentExpressionTypeAt(doc, "CustomerForm.txtName.Text", pos.Line); known {
				t.Fatalf("foreign source acquired type %q", typ)
			}
			items, err := analyzer.Completions(doc, pos, open)
			if err != nil || hasCompletion(items, "Text") {
				t.Fatalf("foreign source completion = %+v, %v", items, err)
			}
			hover, err := analyzer.Hover(doc, pos, open)
			if err != nil || hover != nil {
				t.Fatalf("foreign source hover = %+v, %v", hover, err)
			}
		})
	}
}

func TestExplicitOwnedFormDefaultInstanceRevisionIsolation(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.SourceOnly = true
	doc := explicitOwnedFormDocument(t, ` CustomerForm.txtName.Text = "owned"`)
	doc.Version = 1
	first := NewAnalysisSnapshot(doc)
	t.Cleanup(first.RetireAndWait)
	oldResolver, ready := analyzer.NewDocumentExpressionTypeResolver(first.Document())
	if !ready {
		t.Fatal("initial resolver unavailable")
	}
	updated := doc
	updated.Version = 2
	updated.Source = strings.ReplaceAll(updated.Source, "txtName", "txtEdited")
	second := NewSuccessorAnalysisSnapshot(updated, first)
	t.Cleanup(second.RetireAndWait)
	newResolver, ready := analyzer.NewDocumentExpressionTypeResolver(second.Document())
	if !ready {
		t.Fatal("updated resolver unavailable")
	}
	line := ownedFormExpressionPosition(t, doc, "CustomerForm.txtName.Text").Line
	for _, query := range []struct {
		name     string
		resolver *DocumentExpressionTypeResolver
		expr     string
		known    bool
	}{
		{"old positive", oldResolver, "CustomerForm.txtName.Text", true},
		{"old excludes new", oldResolver, "CustomerForm.txtEdited.Text", false},
		{"new positive", newResolver, "CustomerForm.txtEdited.Text", true},
		{"new excludes old", newResolver, "CustomerForm.txtName.Text", false},
	} {
		typ, known := query.resolver.ResolveAt(query.expr, line)
		if known != query.known || known && typ != "String" {
			t.Errorf("%s = %q, %v", query.name, typ, known)
		}
	}
	withoutQualification := updated
	withoutQualification.Version = 3
	withoutQualification.Source = strings.Replace(withoutQualification.Source, "VB_PredeclaredId = True", "VB_PredeclaredId = False", 1)
	third := NewSuccessorAnalysisSnapshot(withoutQualification, second)
	t.Cleanup(third.RetireAndWait)
	if typ, known := analyzer.ResolveDocumentExpressionTypeAt(third.Document(), "CustomerForm.txtEdited.Text", line); known {
		t.Fatalf("false overlay retained type %q", typ)
	}
	for _, check := range []struct {
		doc      Document
		name     string
		wantType string
	}{{first.Document(), "txtName", "MSForms.TextBox"}, {second.Document(), "txtEdited", "MSForms.TextBox"}, {third.Document(), "txtEdited", ""}} {
		syms, err := analyzer.DocumentSymbols(check.doc)
		if err != nil {
			t.Fatal(err)
		}
		found := false
		for _, sym := range syms {
			if sym.Kind == "field" {
				found = true
				if sym.Name != check.name || sym.ReturnType != check.wantType {
					t.Errorf("overlay control field = %+v, want %s As %s", sym, check.name, check.wantType)
				}
			}
		}
		if !found {
			t.Fatal("overlay control field missing")
		}
	}
	first.RetireAndWait()
	second.RetireAndWait()
	third.RetireAndWait()
	reopened := NewAnalysisSnapshot(doc)
	t.Cleanup(reopened.RetireAndWait)
	if typ, known := analyzer.ResolveDocumentExpressionTypeAt(reopened.Document(), "CustomerForm.txtName.Text", line); !known || typ != "String" {
		t.Fatalf("same-version reopen = %q, %v", typ, known)
	}
}

func TestExplicitOwnedFormDefaultInstanceDoesNotExpandSetDiagnostics(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.SourceOnly = true
	analyzer.TypeDBResolutionIncomplete = true
	for _, tc := range []struct {
		name string
		body string
		want bool
	}{
		{"new default receiver", ` Set CustomerForm.txtName.Text = "owned"`, false},
		{"new default literal Controls", ` Set CustomerForm.Controls("txtName").Text = "owned"`, false},
		{"new default compound Controls", ` Set CustomerForm.Controls("txtName" & "Missing").Text = "owned"`, false},
		{"existing Me receiver", ` Set Me.txtName.Text = "owned"`, true},
		{"existing Me literal Controls", ` Set Me.Controls("txtName").Text = "owned"`, true},
		{"existing typed receiver", " Dim edit As MSForms.TextBox\n Set edit.Text = \"owned\"", true},
		{"inferred new receiver", " Dim edit As Object\n Set edit = CustomerForm.txtName\n Set edit.Text = \"owned\"", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			doc := explicitOwnedFormDocument(t, tc.body)
			for _, result := range [][]Diagnostic{analyzer.Diagnostics(doc), analyzer.CompileEquivalentDiagnosticsContext(context.Background(), doc)} {
				count := 0
				for _, diagnostic := range result {
					if diagnostic.Code == "VB037" {
						count++
						if diagnostic.Severity != "error" || diagnostic.Rule != "vba/type/set-not-allowed" {
							t.Fatalf("changed known Set error: %+v", diagnostic)
						}
					}
				}
				if (count == 1) != tc.want || count > 1 {
					t.Fatalf("VB037 count = %d, want error %v: %+v", count, tc.want, result)
				}
			}
		})
	}
}

func TestExplicitOwnedFormPositiveAndDiagnosticQueriesStayIndependent(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.SourceOnly = true
	doc := explicitOwnedFormDocument(t, ` CustomerForm.txtName.Text = "owned"`)
	line := ownedFormExpressionPosition(t, doc, "CustomerForm.txtName.Text").Line
	resolver, ready := analyzer.NewDocumentExpressionTypeResolver(doc)
	if !ready {
		t.Fatal("prepared resolver unavailable")
	}
	for range 2 {
		if typ, known := resolver.ResolveAt("CustomerForm.txtName.Text", line); !known || typ != "String" {
			t.Fatalf("positive query = %q, %v", typ, known)
		}
		if typ, known := resolver.ResolveDiagnosticAt("CustomerForm.txtName.Text", line); known {
			t.Fatalf("positive query leaked diagnostic knowledge %q", typ)
		}
		if typ, known := analyzer.ResolveDocumentExpressionTypeForDiagnosticsAt(doc, "CustomerForm.txtName.Text", line); known {
			t.Fatalf("direct diagnostic query gained type %q", typ)
		}
		if typ, known := resolver.ResolveDiagnosticAt("Me.txtName.Text", line); !known || typ != "String" {
			t.Fatalf("existing diagnostic receiver lost: %q, %v", typ, known)
		}
	}
}

func TestExplicitOwnedFormPreparedPositiveDoesNotBorrowTreeLease(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.SourceOnly = true
	doc := explicitOwnedFormDocument(t, ` CustomerForm.txtName.Text = "owned"`)
	snapshot := NewAnalysisSnapshot(doc)
	t.Cleanup(snapshot.Retire)
	resolver, ready := analyzer.NewDocumentExpressionTypeResolver(snapshot.Document())
	if !ready {
		t.Fatal("prepared resolver unavailable")
	}
	parsed, err := snapshot.ParsedDocument()
	if err != nil {
		t.Fatal(err)
	}
	line := ownedFormExpressionPosition(t, doc, "CustomerForm.txtName.Text").Line
	finished := make(chan error, 1)
	go func() {
		finished <- parsed.Read(func(_ ast.ParsedView) error {
			for _, expr := range []string{"CustomerForm.txtName.Text", `CustomerForm.Controls("txtName").Text`, `Me.Controls("txtName").Text`} {
				typ, known := resolver.ResolveAt(expr, line)
				if !known || typ != "String" {
					return context.Canceled
				}
			}
			const computed = `Me.Controls("txtName" & "Missing").Text`
			if _, known := resolver.ResolveAt(computed, line); known {
				return context.Canceled
			}
			if typ, known := resolver.ResolveDiagnosticAt(computed, line); !known || typ != "String" {
				return context.Canceled
			}
			if _, known := resolver.ResolveAt(computed, line); known {
				return context.Canceled
			}
			return nil
		})
	}()
	select {
	case err := <-finished:
		if err != nil {
			t.Fatal(err)
		}
		snapshot.RetireAndWait()
	case <-time.After(2 * time.Second):
		t.Fatal("prepared positive attempted a nested tree lease")
	}
}

func TestExplicitOwnedFormTypedControlDoesNotDisplaceLocalCompletion(t *testing.T) {
	for _, parameter := range []bool{false, true} {
		analyzer := newTestAnalyzer(t)
		analyzer.SourceOnly = true
		doc := explicitOwnedFormDocument(t, " Dim txtName As Excel.Worksheet\n txtName.Cells = \"owned\"\n Me.txtName.Text = \"owned\"")
		if parameter {
			doc.Source = strings.Replace(doc.Source, "UserForm_Initialize()", "UserForm_Initialize(txtName As Excel.Worksheet)", 1)
			doc.Source = strings.Replace(doc.Source, " Dim txtName As Excel.Worksheet\n", "", 1)
		}
		for _, snapshotBacked := range []bool{false, true} {
			queryDoc := doc
			if snapshotBacked {
				snapshot := NewAnalysisSnapshot(doc)
				t.Cleanup(snapshot.RetireAndWait)
				queryDoc = snapshot.Document()
			}
			// Production interactive lookup can answer through the lightweight
			// index, where Designer fields are appended after local filtering.
			analyzer.WorkspaceSymbolQueryFunc = func(_ []Document, query WorkspaceSymbolQuery) ([]Symbol, error) {
				syms, handled := analyzer.LightweightDocumentSymbols(queryDoc, query)
				if !handled {
					return nil, context.Canceled
				}
				return syms, nil
			}
			pos := ownedFormExpressionPosition(t, queryDoc, "txtName.Cells")
			items, err := analyzer.Completions(queryDoc, pos, []Document{queryDoc})
			if err != nil || !hasCompletion(items, "Cells") {
				t.Fatalf("parameter=%v snapshot=%v: local Cells missing: %+v, %v", parameter, snapshotBacked, items, err)
			}
			pos = ownedFormExpressionPosition(t, queryDoc, "Me.txtName.Text")
			items, err = analyzer.Completions(queryDoc, pos, []Document{queryDoc})
			if err != nil || !hasCompletion(items, "Text") {
				t.Fatalf("explicit Me control lost: %+v, %v", items, err)
			}
		}
	}
}

func TestExplicitOwnedFormControlsRequireCompleteLiteral(t *testing.T) {
	for _, tc := range []struct {
		name string
		args string
		want bool
	}{
		{"literal", `("txtName")`, true},
		{"literal whitespace", `( "txtName" )`, true},
		{"missing name", `("txtNameMissing")`, false},
		{"concatenated missing suffix", `("txtName" & "Missing")`, false},
		{"unevaluated same value", `("txtName" & "")`, false},
		{"variable", `(controlName)`, false},
		{"nested expression", `(CStr("txtName"))`, false},
		{"parenthesized literal", `(("txtName"))`, false},
		{"escaped quote", `("txt""Name")`, false},
		{"extra argument", `("txtName", 1)`, false},
		{"empty extra argument", `("txtName",)`, false},
		{"empty literal", `("")`, false},
		{"missing closing parenthesis", `("txtName"`, false},
		{"missing closing quote", `("txtName)`, false},
		{"second call", `("txtName")("other")`, false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			analyzer := newTestAnalyzer(t)
			analyzer.SourceOnly = true
			// Keep the supplied document valid even for malformed query text,
			// so parser recovery cannot mask the argument-selection boundary.
			doc := explicitOwnedFormDocument(t, ` CustomerForm.txtName.Text = "owned"`)
			line := ownedFormExpressionPosition(t, doc, "CustomerForm.txtName.Text").Line
			expr := "CustomerForm.Controls" + tc.args + ".Text"
			resolver, ready := analyzer.NewDocumentExpressionTypeResolver(doc)
			if !ready {
				t.Fatal("prepared resolver unavailable")
			}
			directType, directKnown := analyzer.ResolveDocumentExpressionTypeAt(doc, expr, line)
			preparedType, preparedKnown := resolver.ResolveAt(expr, line)
			for _, result := range []struct {
				typ   string
				known bool
			}{{directType, directKnown}, {preparedType, preparedKnown}} {
				if result.known != tc.want || result.known && result.typ != "String" {
					t.Fatalf("%s = %q, %v; want known %v", expr, result.typ, result.known, tc.want)
				}
			}
		})
	}
}

func TestExplicitOwnedFormControlsProviderBoundary(t *testing.T) {
	analyzer := newTestAnalyzer(t)
	analyzer.SourceOnly = true
	for _, tc := range []struct {
		expr string
		want bool
	}{
		{`CustomerForm.Controls("txtName").Text`, true},
		{`CustomerForm.Controls("txtName" & "Missing").Text`, false},
		{`CustomerForm.Controls(("txtName")).Text`, false},
		{`CustomerForm.Controls("txt""Name").Text`, false},
		{`CustomerForm.Controls("txtName", 1).Text`, false},
		{`Me.Controls("txtName").Text`, true},
		// Positive Me queries no longer borrow metadata from a quoted prefix.
		{`Me.Controls("txtName" & "Missing").Text`, false},
		{`CustomerForm.txtName.Text`, true},
	} {
		doc := explicitOwnedFormDocument(t, " "+tc.expr+` = "owned"`)
		pos := ownedFormExpressionPosition(t, doc, tc.expr)
		items, err := analyzer.Completions(doc, pos, []Document{doc})
		if err != nil || hasCompletion(items, "Text") != tc.want {
			t.Fatalf("%s completion = %+v, %v; want Text %v", tc.expr, items, err, tc.want)
		}
		hover, err := analyzer.Hover(doc, pos, []Document{doc})
		if err != nil || (hover != nil && strings.Contains(hover.Contents, "MSForms.TextBox.Text As String")) != tc.want {
			t.Fatalf("%s hover = %+v, %v; want TextBox.Text %v", tc.expr, hover, err, tc.want)
		}
	}
}

func TestExplicitOwnedFormControlLiteralDecoding(t *testing.T) {
	for _, tc := range []struct {
		args string
		want string
	}{
		{`("txtName")`, "txtName"},
		{`( "txtName" )`, "txtName"},
		{`("txt""Name")`, `txt"Name`},
		{`("txtName" & "Missing")`, ""},
		{`("txtName", 1)`, ""},
		{`(("txtName"))`, ""},
		{`(key)`, ""},
		{`("txtName"`, ""},
		{`("txtName)`, ""},
		{`("txtName")("other")`, ""},
	} {
		if got := singleFormControlStringArgument(tc.args); got != tc.want {
			t.Errorf("%s = %q, want %q", tc.args, got, tc.want)
		}
	}
}
