package intel

import (
	"context"
	"reflect"
	"strings"
	"sync"
	"testing"

	"github.com/harumiWeb/xlflow/internal/typedb"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func positiveFormPairInput() OwnedFormPairInput {
	code := Document{
		Path: "forms/code/CustomerForm.bas", ModuleKind: "form", Version: 1,
		Source: "Option Explicit\nPrivate Sub UserForm_Initialize()\n" +
			" Me.txtName.Text = \"owned\"\n" +
			" Me.Controls(\"txtName\").Text = \"owned\"\n" +
			" Dim known As MSForms.TextBox\n Set known.Text = \"owned\"\nEnd Sub\n",
	}
	designer := Document{
		Path: "forms/CustomerForm.frm", ModuleKind: "form", Version: 7,
		Source: "VERSION 5.00\nBegin VB.UserForm CustomerForm\n" +
			" Begin MSForms.TextBox txtName\n End\nEnd\n" +
			"Attribute VB_Name = \"CustomerForm\"\nAttribute VB_PredeclaredId = True\n",
	}
	return pinPositiveFormPair(OwnedFormPairInput{
		Code: code, Designer: designer, Component: "CustomerForm",
		Revision:  FormPairRevision{Owner: "owned-project-A", Lifecycle: 1, Generation: 1},
		Assertion: ExplicitOwnedFormPair,
	})
}

func pinPositiveFormPair(input OwnedFormPairInput) OwnedFormPairInput {
	input.CodeSHA256 = positiveFormSourceHash(input.Code.Source)
	input.DesignerSHA256 = positiveFormSourceHash(input.Designer.Source)
	return input
}

func newPositiveFormQueries(t *testing.T, analyzer Analyzer, input OwnedFormPairInput, view *FormPositiveView) *PositiveFormQueries {
	t.Helper()
	if view == nil {
		var err error
		view, err = PrepareOwnedFormPositiveView(input)
		if err != nil {
			t.Fatal(err)
		}
	}
	q, err := analyzer.NewPositiveFormQueries(input, view)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(q.Close)
	return q
}

func TestFormPositiveViewExplicitMeScope(t *testing.T) {
	for _, qualification := range []string{"True", "False", "missing"} {
		t.Run(qualification, func(t *testing.T) {
			input := positiveFormPairInput()
			if qualification == "missing" {
				input.Designer.Source = strings.Replace(input.Designer.Source, "Attribute VB_PredeclaredId = True\n", "", 1)
			} else {
				input.Designer.Source = strings.Replace(input.Designer.Source, "VB_PredeclaredId = True", "VB_PredeclaredId = "+qualification, 1)
			}
			input = pinPositiveFormPair(input)
			q := newPositiveFormQueries(t, newTestAnalyzer(t), input, nil)
			for _, tc := range []struct {
				expr, want string
			}{
				{"Me.Caption", "String"}, {"Me.txtName", "MSForms.TextBox"},
				{"me.TXTNAME.Text", "String"}, {`Me.Controls("txtName").Text`, "String"},
				{`Me.Controls( "txtName" ).Text`, "String"},
				{"CustomerForm.txtName.Text", ""}, {"txtName.Text", ""}, {"known.Text", ""}, {".Text", ""},
				{`Me.Controls("txtName" & "Missing").Text`, ""}, {`Me.Controls(controlName).Text`, ""},
				{`Me.Controls(("txtName")).Text`, ""}, {`Me.Controls("txt""Name").Text`, ""},
				{`Me.Controls("txtName", 1).Text`, ""}, {`Me.Controls("txtNameMissing").Text`, ""},
				{`Me.Controls("txtName")("other").Text`, ""}, {`Me.Controls("txtName"`, ""},
				{`Me.Controls("txtName)`, ""}, {"Me.txtName().Text", ""}, {"Me.unknown.Text", ""},
			} {
				typ, known := q.ResolveAt(tc.expr, 2)
				if known != (tc.want != "") || known && typ != tc.want {
					t.Errorf("%s = %q, %v; want %q", tc.expr, typ, known, tc.want)
				}
			}
		})
	}
}

func TestFormPositiveViewRejectsInvalidPairs(t *testing.T) {
	cases := map[string]func(*OwnedFormPairInput){
		"implicit association": func(p *OwnedFormPairInput) { p.Assertion = "" },
		"event association":    func(p *OwnedFormPairInput) { p.Assertion = "event-only-association" },
		"missing owner":        func(p *OwnedFormPairInput) { p.Revision.Owner = "" },
		"missing lifecycle":    func(p *OwnedFormPairInput) { p.Revision.Lifecycle = 0 },
		"missing generation":   func(p *OwnedFormPairInput) { p.Revision.Generation = 0 },
		"missing component":    func(p *OwnedFormPairInput) { p.Component = "" },
		"wrong component":      func(p *OwnedFormPairInput) { p.Component = "OtherForm" },
		"class code":           func(p *OwnedFormPairInput) { p.Code.ModuleKind = "class" },
		"class Designer":       func(p *OwnedFormPairInput) { p.Designer.ModuleKind = "class" },
		"negative version":     func(p *OwnedFormPairInput) { p.Code.Version = -1 },
		"code path role":       func(p *OwnedFormPairInput) { p.Code.Path = "forms/CustomerForm.frm" },
		"Designer path role":   func(p *OwnedFormPairInput) { p.Designer.Path = "forms/CustomerForm.bas" },
		"aliased path":         func(p *OwnedFormPairInput) { p.Code.Path = "forms/../forms/code/CustomerForm.bas" },
		"URI collision": func(p *OwnedFormPairInput) {
			p.Code.URI, p.Designer.URI = "file:///owned/CustomerForm", "file:///owned/CustomerForm"
		},
		"incomplete code": func(p *OwnedFormPairInput) { p.Code.Source += "???\n" },
		"unknown qualification syntax": func(p *OwnedFormPairInput) {
			p.Designer.Source = strings.Replace(p.Designer.Source, "= True", "= UnknownFlag", 1)
		},
		"conditional code": func(p *OwnedFormPairInput) {
			p.Code.Source = "#If Unknown Then\n" + p.Code.Source + "#End If\n"
		},
		"conditional Designer": func(p *OwnedFormPairInput) {
			p.Designer.Source += "#If Unknown Then\n#End If\n"
		},
		"incomplete Designer": func(p *OwnedFormPairInput) {
			p.Designer.Source = strings.Replace(p.Designer.Source, " End\nEnd\n", " End\n", 1)
		},
		"unknown root": func(p *OwnedFormPairInput) {
			p.Designer.Source = strings.Replace(p.Designer.Source, "VB.UserForm", "Vendor.Unknown", 1)
		},
		"Designer name attribute": func(p *OwnedFormPairInput) {
			p.Designer.Source = strings.Replace(p.Designer.Source, `VB_Name = "CustomerForm"`, `VB_Name = "OtherForm"`, 1)
		},
		"duplicate name attribute": func(p *OwnedFormPairInput) { p.Designer.Source += "Attribute VB_Name = \"CustomerForm\"\n" },
		"code name attribute":      func(p *OwnedFormPairInput) { p.Code.Source = "Attribute VB_Name = \"OtherForm\"\n" + p.Code.Source },
		"duplicate control": func(p *OwnedFormPairInput) {
			p.Designer.Source = strings.Replace(p.Designer.Source, " End\nEnd\n", " End\n Begin MSForms.TextBox txtName\n End\nEnd\n", 1)
		},
		"owner named control": func(p *OwnedFormPairInput) {
			p.Designer.Source = strings.Replace(p.Designer.Source, "TextBox txtName", "TextBox CustomerForm", 1)
		},
	}
	for name, change := range cases {
		t.Run(name, func(t *testing.T) {
			input := positiveFormPairInput()
			change(&input)
			input = pinPositiveFormPair(input)
			if view, err := PrepareOwnedFormPositiveView(input); err == nil || view != nil {
				t.Fatalf("invalid pair accepted: %v, %v", view, err)
			}
		})
	}
	for _, pin := range []string{"code", "Designer"} {
		t.Run(pin+" digest", func(t *testing.T) {
			input := positiveFormPairInput()
			if pin == "code" {
				input.CodeSHA256 = "wrong"
			} else {
				input.DesignerSHA256 = ""
			}
			if _, err := PrepareOwnedFormPositiveView(input); err == nil {
				t.Fatal("invalid digest accepted")
			}
		})
	}
}

func TestFormPositiveViewCohortIsolation(t *testing.T) {
	input := positiveFormPairInput()
	view, err := PrepareOwnedFormPositiveView(input)
	if err != nil {
		t.Fatal(err)
	}
	analyzer := newTestAnalyzer(t)
	old := newPositiveFormQueries(t, analyzer, input, view)
	changes := map[string]func(*OwnedFormPairInput){
		"code version":     func(p *OwnedFormPairInput) { p.Code.Version++ },
		"Designer version": func(p *OwnedFormPairInput) { p.Designer.Version++ },
		"code bytes":       func(p *OwnedFormPairInput) { p.Code.Source += "' edited\n" },
		"Designer bytes": func(p *OwnedFormPairInput) {
			p.Designer.Source = strings.ReplaceAll(p.Designer.Source, "txtName", "txtEdited")
		},
		"same basename":    func(p *OwnedFormPairInput) { p.Code.Path = "other/code/CustomerForm.bas" },
		"foreign Designer": func(p *OwnedFormPairInput) { p.Designer.Path = "other/CustomerForm.frm" },
		"code URI":         func(p *OwnedFormPairInput) { p.Code.URI = "file:///other/CustomerForm.bas" },
		"Designer URI":     func(p *OwnedFormPairInput) { p.Designer.URI = "file:///other/CustomerForm.frm" },
		"other owner":      func(p *OwnedFormPairInput) { p.Revision.Owner = "owned-project-B" },
		"new generation":   func(p *OwnedFormPairInput) { p.Revision.Generation++ },
		"reopen version 1": func(p *OwnedFormPairInput) { p.Revision.Lifecycle++ },
		"new qualification": func(p *OwnedFormPairInput) {
			p.Designer.Source = strings.Replace(p.Designer.Source, "= True", "= False", 1)
		},
	}
	for name, change := range changes {
		t.Run(name, func(t *testing.T) {
			current := input
			change(&current)
			current = pinPositiveFormPair(current)
			q := newPositiveFormQueries(t, analyzer, current, view)
			if typ, known := q.ResolveAt("Me.txtName.Text", 2); known {
				t.Fatalf("stale view supplied %s", typ)
			}
			pos := Position{Line: 2, Character: 13}
			if hover, err := q.Hover(pos); err != nil || hover != nil {
				t.Fatalf("stale hover: %+v, %v", hover, err)
			}
			if items, err := q.Completions(pos); err != nil || len(items) != 0 {
				t.Fatalf("stale completion: %+v, %v", items, err)
			}
			if typ, known := q.ResolveAt("Me.Caption", 2); !known || typ != "String" {
				t.Fatalf("stale metadata suppressed existing Caption: %s, %v", typ, known)
			}
		})
	}
	current := input
	current.Revision.Generation++
	current.Designer.Version++
	current.Designer.Source = strings.ReplaceAll(current.Designer.Source, "txtName", "txtEdited")
	current = pinPositiveFormPair(current)
	newQueries := newPositiveFormQueries(t, analyzer, current, nil)
	for _, check := range []struct {
		q     *PositiveFormQueries
		expr  string
		known bool
	}{{old, "Me.txtName.Text", true}, {old, "Me.txtEdited.Text", false}, {newQueries, "Me.txtEdited.Text", true}, {newQueries, "Me.txtName.Text", false}} {
		if typ, known := check.q.ResolveAt(check.expr, 2); known != check.known || known && typ != "String" {
			t.Errorf("%s = %s, %v; want known %v", check.expr, typ, known, check.known)
		}
	}
}

func TestFormPositiveViewDiagnosticAndLegacyIsolation(t *testing.T) {
	a := newTestAnalyzer(t)
	a.SourceOnly = true
	input := positiveFormPairInput()
	before, compileBefore := a.Diagnostics(input.Code), a.CompileEquivalentDiagnosticsContext(context.Background(), input.Code)
	q := newPositiveFormQueries(t, a, input, nil)
	if typ, known := q.ResolveAt("Me.txtName.Text", 2); !known || typ != "String" {
		t.Fatal("new positive missing")
	}
	if typ, known := a.ResolveDocumentExpressionTypeAt(input.Code, "Me.txtName.Text", 2); known {
		t.Fatalf("ordinary API changed: %s", typ)
	}
	if typ, known := a.ResolveDocumentExpressionTypeForDiagnosticsAt(input.Code, "Me.txtName.Text", 2); known {
		t.Fatalf("diagnostic API changed: %s", typ)
	}
	if !reflect.DeepEqual(before, a.Diagnostics(input.Code)) || !reflect.DeepEqual(compileBefore, a.CompileEquivalentDiagnosticsContext(context.Background(), input.Code)) {
		t.Fatal("diagnostic payload changed")
	}
	for _, diagnostics := range [][]Diagnostic{before, compileBefore} {
		count := 0
		for _, diagnostic := range diagnostics {
			if diagnostic.Code == "VB037" {
				count++
				if diagnostic.Severity != "error" || diagnostic.Rule != "vba/type/set-not-allowed" {
					t.Fatalf("typed Set changed: %+v", diagnostic)
				}
			}
		}
		if count != 1 {
			t.Fatalf("typed Set lost: %+v", diagnostics)
		}
	}
	for _, method := range []string{"Diagnostics", "CompileEquivalentDiagnostics", "ResolveDiagnosticAt"} {
		if _, found := reflect.TypeOf(q).MethodByName(method); found {
			t.Fatalf("diagnostic method exposed: %s", method)
		}
	}
}

func TestFormPositiveViewMissingTypeMetadata(t *testing.T) {
	input := positiveFormPairInput()
	a := newTestAnalyzer(t)
	loaded, err := typedb.LoadEmbeddedForProject(typedb.ReferenceInventory{Complete: false})
	if err != nil {
		t.Fatal(err)
	}
	a.DB = loaded.DB
	q := newPositiveFormQueries(t, a, input, nil)
	if typ, known := q.ResolveAt("Me.txtName.Text", 2); known {
		t.Fatalf("missing type metadata supplied %s", typ)
	}
	a.DB = nil
	q = newPositiveFormQueries(t, a, input, nil)
	if typ, known := q.ResolveAt("Me.txtName.Text", 2); known {
		t.Fatalf("nil metadata supplied %s", typ)
	}
	a = newTestAnalyzer(t)
	input.Designer.Source = strings.Replace(input.Designer.Source, "MSForms.TextBox", "Vendor.Unprovided", 1)
	q = newPositiveFormQueries(t, a, pinPositiveFormPair(input), nil)
	if typ, known := q.ResolveAt("Me.txtName", 2); known {
		t.Fatalf("unknown control type acquired %s", typ)
	}
}

func TestFormPositiveViewOwnsSourceDBAndResults(t *testing.T) {
	input := positiveFormPairInput()
	input.Code.ConditionalConstants = map[string]string{"Owned": "True"}
	input.Code.Snapshot = NewAnalysisSnapshot(input.Code)
	input.Designer.Snapshot = NewAnalysisSnapshot(input.Designer)
	view, err := PrepareOwnedFormPositiveView(input)
	if err != nil {
		t.Fatal(err)
	}
	a := newTestAnalyzer(t)
	q := newPositiveFormQueries(t, a, input, view)
	input.Code.Snapshot.RetireAndWait()
	input.Designer.Snapshot.RetireAndWait()
	input.Code.Source = "changed"
	input.Designer.Source = "changed"
	input.Code.ConditionalConstants["Owned"] = "False"
	for key, typ := range a.DB.Types {
		for index := range typ.Properties {
			typ.Properties[index].ReturnType = "Variant"
			for param := range typ.Properties[index].Parameters {
				typ.Properties[index].Parameters[param].Type = "Variant"
			}
		}
		a.DB.Types[key] = typ
	}
	clear(a.DB.Aliases)
	if typ, known := q.ResolveAt("Me.txtName.Text", 2); !known || typ != "String" {
		t.Fatalf("caller alias mutated query: %s, %v", typ, known)
	}
	pos := Position{Line: 2, Character: 13}
	items, err := q.Completions(pos)
	if err != nil || !hasCompletion(items, "Text") {
		t.Fatalf("completion missing: %+v, %v", items, err)
	}
	for index := range items {
		items[index].Label = "changed"
		if items[index].ReplaceRange != nil {
			items[index].ReplaceRange.Start.Character = 999
		}
	}
	items, err = q.Completions(pos)
	if err != nil || !hasCompletion(items, "Text") {
		t.Fatal("returned result mutation affected query")
	}
	for _, item := range items {
		if item.ReplaceRange != nil && item.ReplaceRange.Start.Character == 999 {
			t.Fatal("replacement range aliased caller data")
		}
	}
}

func TestFormPositiveViewCallerSnapshotMustMatch(t *testing.T) {
	for _, retired := range []bool{false, true} {
		input := positiveFormPairInput()
		snapshot := NewAnalysisSnapshot(input.Code)
		t.Cleanup(snapshot.RetireAndWait)
		input.Code.Snapshot = snapshot
		if retired {
			snapshot.RetireAndWait()
		} else {
			input.Code.Source += "' modified\n"
			input = pinPositiveFormPair(input)
		}
		if _, err := PrepareOwnedFormPositiveView(input); err == nil {
			t.Fatal("unowned/mismatched snapshot accepted")
		}
	}
}

func TestFormPositiveViewConcurrentClose(t *testing.T) {
	q := newPositiveFormQueries(t, newTestAnalyzer(t), positiveFormPairInput(), nil)
	var workers sync.WaitGroup
	for range 8 {
		workers.Go(func() {
			for range 20 {
				typ, known := q.ResolveAt("Me.txtName.Text", 2)
				if known && typ != "String" {
					t.Errorf("mixed query state: %s", typ)
				}
				if _, err := q.Hover(Position{Line: 2, Character: 13}); err != nil {
					t.Error(err)
				}
				if _, err := q.Completions(Position{Line: 2, Character: 13}); err != nil {
					t.Error(err)
				}
			}
		})
	}
	q.Close()
	workers.Wait()
	q.Close()
	if typ, known := q.ResolveAt("Me.txtName.Text", 2); known || typ != "" {
		t.Fatal("closed facade returned a fact")
	}
	if hover, err := q.Hover(Position{Line: 2, Character: 13}); hover != nil || err != nil {
		t.Fatal("closed hover returned data")
	}
	if items, err := q.Completions(Position{Line: 2, Character: 13}); len(items) != 0 || err != nil {
		t.Fatal("closed completion returned data")
	}
	var nilQueries *PositiveFormQueries
	nilQueries.Close()
	if _, known := nilQueries.ResolveAt("Me.txtName.Text", 2); known {
		t.Fatal("nil facade returned a fact")
	}
}

// Keep the DB copy coverage sensitive to nested member/parameter aliases too.
func TestFormPositiveViewDBCopyNestedMembers(t *testing.T) {
	db := vbadb.New()
	db.Types["owned"] = vbadb.TypeInfo{Aliases: []string{"Alias"}, AssignableTo: []string{"Parent"}, Methods: []vbadb.MemberInfo{{Name: "Call", Parameters: []vbadb.ParamInfo{{Name: "argument", Type: "String"}}}}}
	copyDB := copyPositiveFormDB(db)
	typ := db.Types["owned"]
	typ.Aliases[0], typ.AssignableTo[0], typ.Methods[0].Parameters[0].Type = "changed", "changed", "Variant"
	if got := copyDB.Types["owned"]; got.Aliases[0] != "Alias" || got.AssignableTo[0] != "Parent" || got.Methods[0].Parameters[0].Type != "String" {
		t.Fatal("nested DB data was not owned")
	}
}
