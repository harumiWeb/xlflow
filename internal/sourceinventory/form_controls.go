package sourceinventory

import (
	"os"
	"path/filepath"
	"strings"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/vba/userforms"
	forms "github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

// FormControlProjection reads the configured code/Designer relationship. The
// result supplies positive control identities only, never an exhaustive member
// namespace, default-instance qualification or reference-profile evidence.
// read may supply a request-owned editor overlay; an invalid current spec must
// not fall back to saved compatibility artifacts.
func FormControlProjection(root string, cfg config.Config, codePath, code string, read func(string) ([]byte, error)) userforms.Form {
	if read == nil {
		read = os.ReadFile
	}
	base, err := resolveRoot(root, cfg.Src.Forms, false)
	if err != nil {
		return userforms.Form{}
	}
	base, _ = filepath.Abs(base)
	codePath, _ = filepath.Abs(codePath)
	name := strings.TrimSuffix(filepath.Base(codePath), filepath.Ext(codePath))
	if !ValidComponentName(name) {
		return userforms.Form{}
	}
	if strings.EqualFold(filepath.Ext(codePath), ".frm") {
		rel, err := filepath.Rel(base, codePath)
		if err != nil || rel == ".." || strings.HasPrefix(rel, ".."+string(filepath.Separator)) {
			return userforms.Form{}
		}
		return designerFormControls(code, name)
	}
	if !strings.EqualFold(cfg.UserForm.CodeSource, "sidecar") || !samePath(codePath, filepath.Join(base, "code", name+".bas")) {
		return userforms.Form{}
	}
	var specPath string
	var specBody []byte
	for _, ext := range []string{".yaml", ".yml", ".json"} {
		path := filepath.Join(base, "specs", name+ext)
		body, readErr := read(path)
		if os.IsNotExist(readErr) {
			continue
		}
		if readErr != nil || specPath != "" {
			return userforms.Form{}
		}
		specPath, specBody = path, body
	}
	if specPath != "" {
		format := "yaml"
		if strings.EqualFold(filepath.Ext(specPath), ".json") {
			format = "json"
		}
		snapshot, err := loadAuthoredFormSpec(forms.SpecInput{Path: specPath, Format: format}, specBody)
		if err != nil || !strings.EqualFold(snapshot.Form.Name, name) {
			return userforms.Form{}
		}
		form := userforms.Form{Name: snapshot.Form.Name, Complete: true}
		for _, control := range snapshot.Controls {
			contract, known := forms.LookupControlContract(control.Type)
			if progID := strings.TrimSpace(control.ProgID); progID != "" {
				contract, known = forms.LookupControlContractByProgID(progID)
			}
			if known {
				form.Controls = append(form.Controls, userforms.Control{Name: control.Name, Type: "MSForms." + contract.Type})
			}
		}
		return matchingFormControls(form, name)
	}
	body, err := read(filepath.Join(base, name+".frm"))
	if err != nil {
		return userforms.Form{}
	}
	return designerFormControls(string(body), name)
}

func designerFormControls(source, name string) userforms.Form {
	rootKnown := false
	for _, line := range strings.Split(source, "\n") {
		fields := strings.Fields(line)
		if len(fields) > 0 && strings.HasPrefix(fields[0], "#") {
			return userforms.Form{}
		}
		if len(fields) == 3 && strings.EqualFold(fields[0], "Begin") && strings.EqualFold(fields[2], name) {
			rootKnown = strings.EqualFold(fields[1], "VB.UserForm") || strings.EqualFold(fields[1], "{C62A69F0-16DC-11CE-9E98-00AA00574A4F}")
		}
	}
	if !rootKnown {
		return userforms.Form{}
	}
	return matchingFormControls(userforms.Parse(source), name)
}

func matchingFormControls(form userforms.Form, name string) userforms.Form {
	if !form.Complete || !strings.EqualFold(form.Name, name) {
		return userforms.Form{}
	}
	seen := map[string]bool{strings.ToLower(name): true}
	for _, control := range form.Controls {
		key := strings.ToLower(control.Name)
		if key == "" || seen[key] {
			return userforms.Form{}
		}
		seen[key] = true
	}
	return form
}
