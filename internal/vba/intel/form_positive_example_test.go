package intel_test

import (
	"crypto/sha256"
	"fmt"

	"github.com/harumiWeb/xlflow/internal/vba/intel"
	"github.com/harumiWeb/xlflow/internal/vbadb"
)

func ExampleAnalyzer_NewPositiveFormQueries() {
	// The producer already owns both source revisions and their relationship.
	// No basename lookup or sibling file read establishes this assertion.
	pair := intel.OwnedFormPairInput{
		Code: intel.Document{Path: "owned/code.bas", ModuleKind: "form", Version: 1,
			Source: "Private Sub Initialize()\n Me.txtName.Text = \"\"\nEnd Sub\n"},
		Designer: intel.Document{Path: "owned/designer.frm", ModuleKind: "form", Version: 2,
			Source: "VERSION 5.00\nBegin VB.UserForm CustomerForm\n Begin MSForms.TextBox txtName\n End\nEnd\nAttribute VB_Name = \"CustomerForm\"\n"},
		Component: "CustomerForm",
		Revision:  intel.FormPairRevision{Owner: "example-producer", Lifecycle: 1, Generation: 1},
		Assertion: intel.ExplicitOwnedFormPair,
	}
	pair.CodeSHA256 = fmt.Sprintf("%x", sha256.Sum256([]byte(pair.Code.Source)))
	pair.DesignerSHA256 = fmt.Sprintf("%x", sha256.Sum256([]byte(pair.Designer.Source)))
	view, err := intel.PrepareOwnedFormPositiveView(pair)
	if err != nil {
		panic(err)
	}
	db, err := vbadb.LoadBuiltin()
	if err != nil {
		panic(err)
	}
	queries, err := (intel.Analyzer{DB: db}).NewPositiveFormQueries(pair, view)
	if err != nil {
		panic(err)
	}
	defer queries.Close()
	typ, known := queries.ResolveAt("Me.txtName.Text", 1)
	fmt.Println(typ, known)
	_, known = queries.ResolveAt("CustomerForm.txtName.Text", 1)
	fmt.Println("default instance:", known)
	hover, err := queries.Hover(intel.Position{Line: 1, Character: 13})
	fmt.Println("member hover:", err == nil && hover != nil)
	items, err := queries.Completions(intel.Position{Line: 1, Character: 13})
	fmt.Println("member completion:", err == nil && len(items) > 0)
	// Output:
	// String true
	// default instance: false
	// member hover: true
	// member completion: true
}
