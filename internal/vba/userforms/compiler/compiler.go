// Package compiler applies explicit FormSpec differences to an existing,
// lossless MS-OFORMS model. It never opens Excel or consumes FRX artifacts.
package compiler

import (
	"errors"
	"fmt"
	"maps"
	"math"
	"reflect"
	"slices"
	"strings"

	"github.com/harumiWeb/xlflow/internal/vba/userforms/oforms"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/picture"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/projection"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
)

// Error describes a rejected edit. Code is stable; Reason is explanatory text.
type Error struct {
	Code     string
	Form     string
	Control  string
	Property string
	Reason   string
	Cause    error
}

func (e *Error) Error() string {
	return fmt.Sprintf("%s: %s/%s %s: %s", e.Code, e.Form, e.Control, e.Property, e.Reason)
}

func (e *Error) Unwrap() error { return e.Cause }

const (
	Unsupported = "userform_edit_unsupported"
	Invalid     = "userform_edit_invalid"
	Stale       = "userform_edit_stale_input"
	Conflict    = "userform_edit_conflict"
)

type pendingEdit struct {
	oforms.Edit
	path string
}

type compilation struct {
	form     *oforms.Form
	before   spec.FormSpec
	after    spec.FormSpec
	actual   spec.FormSpec
	controls map[string]*oforms.Control
	edits    []pendingEdit
}

// compilePropertyEdits compiles property changes between complete snapshots of the same
// form. Snapshot-only metadata is not authoring input. It returns a newly read,
// signed model; neither snapshots nor base are changed on success or failure.
func compilePropertyEdits(base *oforms.Form, before, after spec.FormSpec, codePage uint16) (*oforms.Form, error) {
	if _, err := oforms.SerializeForm(base, codePage); err != nil {
		return nil, err
	}
	c := compilation{form: base, controls: make(map[string]*oforms.Control)}
	for _, input := range []struct {
		name, coordinateSystem string
	}{
		{"before", before.CoordinateSystem},
		{"after", after.CoordinateSystem},
	} {
		switch input.coordinateSystem {
		case "", "points", "parent-relative":
			// All supported spellings use points relative to the owning parent.
		default:
			return nil, c.fail(Invalid, "", input.name+".coordinateSystem", "geometry requires points or parent-relative coordinates")
		}
	}
	var err error
	c.before, err = normalizedCopy(before)
	if err != nil {
		return nil, c.fail(Invalid, "", validationField(err, "before"), err.Error())
	}
	c.after, err = normalizedCopy(after)
	if err != nil {
		return nil, c.fail(Invalid, "", validationField(err, "after"), err.Error())
	}
	c.actual, err = projection.Project(base)
	if err != nil {
		return nil, err
	}
	if err := c.topology(); err != nil {
		return nil, err
	}
	if err := c.formEdits(); err != nil {
		return nil, err
	}
	afterByID := make(map[string]spec.FormSpecControl, len(c.after.Controls))
	actualByName := make(map[string]spec.FormSpecControl, len(c.actual.Controls))
	for _, control := range c.after.Controls {
		afterByID[control.ID] = control
	}
	for _, control := range c.actual.Controls {
		actualByName[strings.ToLower(control.Name)] = control
	}
	for index, old := range c.before.Controls {
		if err := c.controlEdits(old, afterByID[old.ID], actualByName[strings.ToLower(old.Name)], fmt.Sprintf("controls[%d]", index)); err != nil {
			return nil, err
		}
	}
	edits := make([]oforms.Edit, len(c.edits))
	for i, edit := range c.edits {
		edits[i] = edit.Edit
	}
	result, err := oforms.ApplyEdits(base, edits, codePage)
	if err != nil {
		code := Invalid
		if errors.Is(err, oforms.ErrUnsupportedEdit) {
			code = Unsupported
		}
		control, path := "", ""
		if detail, ok := errors.AsType[*oforms.EditError](err); ok {
			control, path = detail.Control, detail.Property
			for _, edit := range c.edits {
				if edit.Control == control && edit.Property == path {
					path = edit.path
					break
				}
			}
		}
		return nil, &Error{Code: code, Form: base.Name, Control: control, Property: path, Reason: err.Error(), Cause: err}
	}
	for _, edit := range c.edits {
		var got any
		if edit.Control == "" {
			var found bool
			got, found = editedRootProperty(result, edit.Property)
			if !found {
				return nil, c.fail(Invalid, "", edit.path, "edited property is missing after read-back")
			}
		} else {
			control := findModelControl(result.Controls, edit.Control)
			var found bool
			got, found = editedProperty(control, edit.Property)
			if !found {
				return nil, c.fail(Invalid, edit.Control, edit.path, "edited property is missing after read-back")
			}
		}
		matches := reflect.DeepEqual(got, edit.Value)
		if patch, ok := edit.Value.(oforms.Font); ok {
			if actual, ok := got.(oforms.Font); ok {
				matches = fontMatches(patch, actual)
			}
		}
		if !matches {
			return nil, c.fail(Invalid, edit.Control, edit.path, "edited value differs after read-back")
		}
	}
	return result, nil
}

func findModelControl(controls []*oforms.Control, name string) *oforms.Control {
	for _, control := range controls {
		if control.Name == name {
			return control
		}
		if child := findModelControl(control.Children, name); child != nil {
			return child
		}
	}
	return nil
}

func editedRootProperty(form *oforms.Form, name string) (any, bool) {
	if form == nil || len(form.Levels) == 0 || form.Levels[0].Record == nil {
		return nil, false
	}
	root := form.Levels[0].Record
	switch name {
	case "Font":
		font, err := oforms.ReadLevelFont(form.Levels[0])
		if err != nil || font == nil {
			return nil, false
		}
		return *font, true
	case "Caption":
		value, found := root.Strings["Caption"]
		return value.Text, found
	case "Width", "Height":
		size, found := root.Sizes["DisplayedSize"]
		if !found {
			return nil, false
		}
		if name == "Width" {
			return size.Width, true
		}
		return size.Height, true
	default:
		value, found := root.Values[name]
		return value, found
	}
}

func editedProperty(control *oforms.Control, name string) (any, bool) {
	if control == nil {
		return nil, false
	}
	switch name {
	case "MultiLine", "EnterKeyBehavior", "WordWrap":
		if control.Record == nil || control.CLSIDCacheIndex != 23 {
			return nil, false
		}
		bits, found := control.Record.Values["VariousPropertyBits"]
		bit := map[string]int64{"MultiLine": 1 << 31, "EnterKeyBehavior": 1 << 20, "WordWrap": 1 << 23}[name]
		return bits&bit != 0, found
	case "Font":
		font, err := oforms.ReadControlFont(control)
		if err != nil || font == nil {
			return nil, false
		}
		return *font, true
	case "TextAlign":
		if control.Record == nil || control.Record.TextProps == nil {
			return nil, false
		}
		v, ok := control.Record.TextProps.Values["ParagraphAlign"]
		switch v {
		case 2:
			v = 3
		case 3:
			v = 2
		}
		return v, ok
	case "Picture":
		if control.Record == nil {
			return nil, false
		}
		value, found := control.Record.Pictures["Picture"]
		if !found {
			return nil, true
		}
		return value, true
	case "Left", "Top":
		if control.Site.Position == nil {
			return nil, false
		}
		if name == "Left" {
			return control.Site.Position.Left, true
		}
		return control.Site.Position.Top, true
	case "Width", "Height":
		if control.Record == nil {
			return nil, false
		}
		size, found := control.Record.Sizes["Size"]
		if !found {
			size, found = control.Record.Sizes["DisplayedSize"]
		}
		if name == "Width" {
			return size.Width, found
		}
		return size.Height, found
	case "TabIndex":
		if control.TabIndex == nil {
			return nil, false
		}
		return *control.TabIndex, true
	case "Visible":
		v, found := control.Site.Values["BitFlags"]
		return v&(1<<1) != 0, found
	case "Enabled":
		if control.Record == nil {
			return nil, false
		}
		if control.Record.Type == "Form" {
			v, found := control.Record.Values["BooleanProperties"]
			return v&4 != 0, found
		}
		v, found := control.Record.Values["VariousPropertyBits"]
		return v&(1<<1) != 0, found
	default:
		return binaryProperty(control, name)
	}
}

func normalizedCopy(input spec.FormSpec) (spec.FormSpec, error) {
	copied, err := cloneFormSpec(input)
	if err != nil {
		return spec.FormSpec{}, err
	}
	// Normalize topology on the owned copy without turning observed values into
	// authoring intent.
	rawForm := copied.Form
	if copied.Form.Observed != nil {
		copied.Form.Observed = new(*copied.Form.Observed)
	}
	copied = spec.NormalizeFormSpec(copied)
	for i := range copied.Controls {
		promoteLegacyAppearance(&copied.Controls[i])
	}
	for _, issue := range spec.ValidateFormSpecStrict(copied) {
		if issue.Severity == spec.SeverityError {
			return spec.FormSpec{}, &spec.SpecError{Field: issue.Field, Message: fmt.Sprintf("%s: %s", issue.Field, issue.Message)}
		}
	}
	copied.Form = rawForm
	return copied, nil
}

func (c *compilation) fail(code, control, path, reason string) error {
	return &Error{Code: code, Form: c.form.Name, Control: control, Property: path, Reason: reason}
}

func validationField(err error, fallback string) string {
	if detail, ok := errors.AsType[*spec.SpecError](err); ok && detail.Field != "" {
		return detail.Field
	}
	return fallback
}

func (c *compilation) topology() error {
	if c.before.Form.Name != c.form.Name || c.after.Form.Name != c.form.Name {
		return c.fail(Unsupported, "", "form.name", "form rename or mismatched form identity")
	}
	if len(c.before.Controls) != len(c.actual.Controls) || len(c.after.Controls) != len(c.before.Controls) {
		return c.fail(Unsupported, "", "controls", "control addition/removal is not supported")
	}
	var visit func([]*oforms.Control)
	visit = func(controls []*oforms.Control) {
		for _, control := range controls {
			if control.CLSIDCacheIndex == 18 && control.Name == "" {
				continue
			}
			c.controls[strings.ToLower(control.Name)] = control
			visit(control.Children)
		}
	}
	visit(c.form.Controls)
	if len(c.controls) != len(c.actual.Controls) {
		return c.fail(Unsupported, "", "controls", "ambiguous control names")
	}
	oldNames := make(map[string]string)
	actualNames := make(map[string]string)
	for _, control := range c.before.Controls {
		oldNames[control.ID] = control.Name
	}
	for _, control := range c.actual.Controls {
		actualNames[control.ID] = control.Name
	}
	for i, old := range c.before.Controls {
		next, actual := c.after.Controls[i], c.actual.Controls[i]
		path := fmt.Sprintf("controls[%d]", i)
		if old.ID != next.ID || old.Name != next.Name || old.Type != next.Type || old.ProgID != next.ProgID || old.ParentID != next.ParentID || !reflect.DeepEqual(old.ZIndex, next.ZIndex) {
			return c.fail(Unsupported, old.Name, path, "control identity, type, parent, or ordering change")
		}
		if old.Name != actual.Name || !strings.EqualFold(old.Type, actual.Type) || (old.ProgID != "" && !strings.EqualFold(old.ProgID, actual.ProgID)) || oldNames[old.ParentID] != actualNames[actual.ParentID] || !reflect.DeepEqual(old.ZIndex, actual.ZIndex) {
			return c.fail(Stale, old.Name, path, "before topology does not match the binary model")
		}
	}
	return nil
}

func (c *compilation) formEdits() error {
	old, next := c.before.Form, c.after.Form
	if err := c.typedEdits("", "Form", "form", []typedField{
		{"font", old.Font, next.Font, c.actual.Form.Font},
		{"foreColor", old.ForeColor, next.ForeColor, c.actual.Form.ForeColor},
		{"backColor", old.BackColor, next.BackColor, c.actual.Form.BackColor},
		{"borderStyle", old.BorderStyle, next.BorderStyle, c.actual.Form.BorderStyle},
	}); err != nil {
		return err
	}
	for _, field := range []struct {
		name   string
		before *float64
		after  *float64
		actual *float64
	}{
		{name: "width", before: old.Width, after: next.Width, actual: c.actual.Form.Width},
		{name: "height", before: old.Height, after: next.Height, actual: c.actual.Form.Height},
	} {
		if reflect.DeepEqual(field.before, field.after) {
			continue
		}
		path := "form." + field.name
		if field.after == nil {
			return c.fail(Unsupported, "", path, "property reset is not supported")
		}
		if field.before == nil || field.actual == nil {
			return c.fail(Stale, "", path, "before dimension does not match the binary model")
		}
		before, err := dimensionHIMETRIC(*field.before, field.name)
		if err != nil {
			return c.fail(Invalid, "", path, err.Error())
		}
		actual, err := dimensionHIMETRIC(*field.actual, field.name)
		if err != nil || before != actual {
			return c.fail(Stale, "", path, "before dimension does not match the binary model")
		}
		value, err := dimensionHIMETRIC(*field.after, field.name)
		if err != nil {
			return c.fail(Invalid, "", path, err.Error())
		}
		property := strings.ToUpper(field.name[:1]) + field.name[1:]
		if err := c.add("", property, value, path); err != nil {
			return err
		}
	}
	oldCaption, nextCaption := old.Caption, next.Caption
	captionChanged := !reflect.DeepEqual(oldCaption, nextCaption)
	if !captionChanged {
		return nil
	}
	if nextCaption == nil {
		return c.fail(Unsupported, "", "form.caption", "property reset is not supported; use an explicit empty string")
	}
	if oldCaption != nil && (c.actual.Form.Caption == nil && *oldCaption != "" || c.actual.Form.Caption != nil && *oldCaption != *c.actual.Form.Caption) {
		return c.fail(Stale, "", "form.caption", "before caption does not match the binary model")
	}
	return c.add("", "Caption", *nextCaption, "form.caption")
}

func (c *compilation) controlEdits(old, next, actual spec.FormSpecControl, path string) error {
	if err := c.typedEdits(old.Name, old.Type, path, controlTypedFields(old, next, actual)); err != nil {
		return err
	}
	if strings.EqualFold(old.Type, "Page") {
		if !reflect.DeepEqual(old.Left, next.Left) || !reflect.DeepEqual(old.Top, next.Top) || !reflect.DeepEqual(old.Width, next.Width) || !reflect.DeepEqual(old.Height, next.Height) {
			return c.fail(Unsupported, old.Name, path+".geometry", "Page geometry is derived from its MultiPage")
		}
		next.Caption, next.Enabled, next.Visible = old.Caption, old.Enabled, old.Visible
		next.ControlTipText, next.Accelerator = old.ControlTipText, old.Accelerator
		next.Properties = maps.Clone(next.Properties)
		for key := range next.Properties {
			if slices.Contains([]string{"caption", "enabled", "visible", "controltiptext", "accelerator"}, strings.ToLower(strings.TrimSpace(key))) {
				delete(next.Properties, key)
			}
		}
		for key, value := range old.Properties {
			if slices.Contains([]string{"caption", "enabled", "visible", "controltiptext", "accelerator"}, strings.ToLower(strings.TrimSpace(key))) {
				if next.Properties == nil {
					next.Properties = map[string]any{}
				}
				next.Properties[key] = value
			}
		}
	}
	if strings.EqualFold(old.Type, "MultiPage") {
		next.Enabled = old.Enabled
		next.Properties = maps.Clone(next.Properties)
		for key := range next.Properties {
			if strings.EqualFold(strings.TrimSpace(key), "enabled") {
				delete(next.Properties, key)
			}
		}
		for key, value := range old.Properties {
			if strings.EqualFold(strings.TrimSpace(key), "enabled") {
				if next.Properties == nil {
					next.Properties = map[string]any{}
				}
				next.Properties[key] = value
			}
		}
	}
	if strings.EqualFold(old.Type, "MultiPage") || strings.EqualFold(old.Type, "TabStrip") {
		next.SelectedIndex = old.SelectedIndex
	}
	fields := []struct {
		name, persisted   string
		old, next, actual any
	}{
		{"caption", "Caption", pointerValue(old.Caption), pointerValue(next.Caption), pointerValue(actual.Caption)},
		{"tag", "Tag", pointerValue(old.Tag), pointerValue(next.Tag), pointerValue(actual.Tag)},
		{"controlTipText", "ControlTipText", pointerValue(old.ControlTipText), pointerValue(next.ControlTipText), pointerValue(actual.ControlTipText)},
		{"accelerator", "Accelerator", pointerValue(old.Accelerator), pointerValue(next.Accelerator), pointerValue(actual.Accelerator)},
		{"text", "Value", pointerValue(old.Text), pointerValue(next.Text), pointerValue(actual.Text)},
		{"value", "Value", old.Value, next.Value, actual.Value},
		{"left", "Left", pointerValue(old.Left), pointerValue(next.Left), pointerValue(actual.Left)},
		{"top", "Top", pointerValue(old.Top), pointerValue(next.Top), pointerValue(actual.Top)},
		{"width", "Width", pointerValue(old.Width), pointerValue(next.Width), pointerValue(actual.Width)},
		{"height", "Height", pointerValue(old.Height), pointerValue(next.Height), pointerValue(actual.Height)},
		{"tabIndex", "TabIndex", pointerValue(old.TabIndex), pointerValue(next.TabIndex), pointerValue(actual.TabIndex)},
		{"enabled", "Enabled", pointerValue(old.Enabled), pointerValue(next.Enabled), pointerValue(actual.Enabled)},
		{"visible", "Visible", pointerValue(old.Visible), pointerValue(next.Visible), pointerValue(actual.Visible)},
		{"list", "List", old.List, next.List, actual.List},
		{"selectedIndex", "ListIndex", pointerValue(old.SelectedIndex), pointerValue(next.SelectedIndex), pointerValue(actual.SelectedIndex)},
	}
	for _, field := range fields {
		if reflect.DeepEqual(field.old, field.next) {
			continue
		}
		fieldPath := path + "." + field.name
		if !supportedControl(old.Type) {
			return c.fail(Unsupported, old.Name, fieldPath, "control type cannot be edited")
		}
		if !applicableProperty(old.Type, strings.ToLower(field.name)) {
			return c.fail(Unsupported, old.Name, fieldPath, "property is not applicable to this control type")
		}
		if field.next == nil {
			return c.fail(Unsupported, old.Name, fieldPath, "property reset is not supported")
		}
		if field.name == "list" || field.name == "selectedIndex" {
			return c.fail(Unsupported, old.Name, fieldPath, "list/selection persistence is not established")
		}
		if strings.EqualFold(old.Type, "ListBox") && (field.name == "text" || field.name == "value") {
			return c.fail(Unsupported, old.Name, fieldPath, "ListBox value depends on list state that is not persisted for the supported layout")
		}
		if strings.EqualFold(old.Type, "ComboBox") && field.name == "text" {
			field.actual = actual.Value
		}
		previous, err := convertValue(old.Type, field.name, field.old)
		if err != nil {
			return c.fail(Invalid, old.Name, fieldPath, err.Error())
		}
		persisted, err := convertValue(old.Type, field.name, field.actual)
		if err != nil {
			return c.fail(Invalid, old.Name, fieldPath, err.Error())
		}
		if field.old != nil && !sameBaseline(field.name, field.old, field.actual, previous, persisted) {
			return c.fail(Stale, old.Name, fieldPath, "before value does not match the binary model")
		}
		value, err := convertValue(old.Type, field.name, field.next)
		if err != nil {
			return c.fail(Invalid, old.Name, fieldPath, err.Error())
		}
		if err := c.add(old.Name, field.persisted, value, fieldPath); err != nil {
			return err
		}
	}
	if next.Picture != nil && !reflect.DeepEqual(old.Picture, next.Picture) {
		if !strings.EqualFold(old.Type, "Image") {
			return c.fail(Invalid, old.Name, path+".picture", "picture actions apply only to Image controls")
		}
		if next.Picture.Remove {
			if err := c.add(old.Name, "Picture", nil, path+".picture"); err != nil {
				return err
			}
		} else {
			if len(next.Picture.Data) == 0 {
				return c.fail(Invalid, old.Name, path+".picture.path", "picture source bytes were not resolved before compilation")
			}
			raw, err := picture.Encode(next.Picture.Data)
			if err != nil {
				return c.fail(Invalid, old.Name, path+".picture.path", err.Error())
			}
			if err := c.add(old.Name, "Picture", raw, path+".picture"); err != nil {
				return err
			}
		}
	}
	return c.propertyEdits(old, next, actual, path)
}

func pointerValue[T any](value *T) any {
	if value == nil {
		return nil
	}
	return *value
}

func sameBaseline(property string, before, actual, convertedBefore, convertedActual any) bool {
	if property == "left" || property == "top" || property == "width" || property == "height" {
		b, beforeOK := before.(float64)
		a, actualOK := actual.(float64)
		// Excel exposes twips while the persistence model retains HIMETRIC.
		// Match the Designer parity tolerance instead of reporting its rounding
		// as a concurrent source edit.
		return beforeOK && actualOK && math.Abs(b-a) <= 0.05
	}
	return reflect.DeepEqual(convertedBefore, convertedActual)
}

func supportedControl(kind string) bool {
	return slices.Contains([]string{"label", "textbox", "combobox", "listbox", "commandbutton", "checkbox", "optionbutton", "togglebutton", "spinbutton", "scrollbar", "image", "frame", "multipage", "page", "tabstrip"}, strings.ToLower(kind))
}

func convertValue(kind, property string, value any) (any, error) {
	if value == nil {
		return nil, nil
	}
	switch property {
	case "left", "top", "width", "height":
		v, ok := value.(float64)
		if !ok || math.IsNaN(v) || math.IsInf(v, 0) || ((property == "width" || property == "height") && v < 0) {
			return nil, fmt.Errorf("invalid geometry")
		}
		h := math.Round(v * 2540 / 72)
		if h < math.MinInt32 || h > math.MaxInt32 {
			return nil, fmt.Errorf("geometry exceeds HIMETRIC range")
		}
		return int32(h), nil
	case "tabIndex":
		v, ok := value.(int)
		if !ok || v < 0 || v > math.MaxInt16 {
			return nil, fmt.Errorf("tabIndex must be in 0..32767")
		}
		return int16(v), nil
	case "value", "text":
		if strings.EqualFold(kind, "CheckBox") || strings.EqualFold(kind, "OptionButton") {
			switch v := value.(type) {
			case bool:
				if v {
					return "1", nil
				}
				return "0", nil
			case float64:
				if v == 1 || v == -1 {
					return "1", nil
				}
				if v == 0 {
					return "0", nil
				}
			case string:
				switch strings.ToLower(strings.TrimSpace(v)) {
				case "true", "1", "-1":
					return "1", nil
				case "false", "0":
					return "0", nil
				}
			}
			return nil, fmt.Errorf("checked state must be Boolean or 0/1/-1; tri-state is not supported")
		}
		if v, ok := value.(string); ok {
			return v, nil
		}
		return nil, fmt.Errorf("text/value must be a string for this control")
	default:
		return value, nil
	}
}

var propertyNames = map[string]string{
	"accelerator": "Accelerator",
	"tag":         "Tag", "controltiptext": "ControlTipText", "groupname": "GroupName",
	"backcolor": "BackColor", "forecolor": "ForeColor", "bordercolor": "BorderColor",
	"borderstyle": "BorderStyle", "maxlength": "MaxLength",
	"caption": "Caption", "text": "Value", "value": "Value",
	"left": "Left", "top": "Top", "width": "Width", "height": "Height",
	"tabindex": "TabIndex", "enabled": "Enabled", "visible": "Visible",
	"picturealignment": "PictureAlignment", "picturesizemode": "PictureSizeMode",
}

func propertyMap(properties map[string]any) (map[string]any, error) {
	result := make(map[string]any, len(properties))
	for _, key := range slices.Sorted(maps.Keys(properties)) {
		value := properties[key]
		name := strings.ToLower(strings.TrimSpace(key))
		if _, duplicate := result[name]; duplicate {
			return nil, fmt.Errorf("duplicate property alias %q", key)
		}
		result[name] = value
	}
	return result, nil
}

func (c *compilation) propertyEdits(old, next, actual spec.FormSpecControl, path string) error {
	previous, err := propertyMap(old.Properties)
	if err != nil {
		return c.fail(Conflict, old.Name, path+".properties", err.Error())
	}
	desired, err := propertyMap(next.Properties)
	if err != nil {
		return c.fail(Conflict, old.Name, path+".properties", err.Error())
	}
	keys := slices.Collect(maps.Keys(previous))
	for key := range desired {
		if _, exists := previous[key]; !exists {
			keys = append(keys, key)
		}
	}
	slices.Sort(keys)
	for _, key := range keys {
		oldValue, newValue := previous[key], desired[key]
		if hasTypedProperty(next, key) {
			continue
		}
		if reflect.DeepEqual(oldValue, newValue) {
			continue
		}
		fieldPath := path + ".properties." + key
		property, known := propertyNames[key]
		if !known || !supportedControl(old.Type) {
			return c.fail(Unsupported, old.Name, fieldPath, "property is not supported for pure-Go editing")
		}
		if !applicableProperty(old.Type, key) {
			return c.fail(Unsupported, old.Name, fieldPath, "property is not applicable to this control type")
		}
		if newValue == nil {
			return c.fail(Unsupported, old.Name, fieldPath, "property reset is not supported")
		}
		value, err := bagValue(old.Type, key, newValue)
		if err != nil {
			return c.fail(Invalid, old.Name, fieldPath, err.Error())
		}
		if oldValue != nil {
			prior, err := bagValue(old.Type, key, oldValue)
			if err != nil {
				return c.fail(Invalid, old.Name, fieldPath, err.Error())
			}
			actualValue, ok := snapshotProperty(actual, key)
			persisted := actualValue
			if ok {
				persisted, err = convertValue(old.Type, canonicalField(key), persisted)
				if err != nil {
					return c.fail(Invalid, old.Name, fieldPath, err.Error())
				}
			} else {
				persisted, ok = binaryProperty(c.controls[strings.ToLower(old.Name)], property)
			}
			if !ok || !sameBaseline(key, oldValue, actualValue, prior, persisted) {
				return c.fail(Stale, old.Name, fieldPath, "before property does not match the binary model")
			}
		}
		if err := c.add(old.Name, property, value, fieldPath); err != nil {
			return err
		}
	}
	return nil
}

func canonicalField(key string) string {
	if key == "tabindex" {
		return "tabIndex"
	}
	return key
}

func applicableProperty(kind, key string) bool {
	switch key {
	case "picturealignment", "picturesizemode":
		return strings.EqualFold(kind, "Image")
	case "groupname":
		return strings.EqualFold(kind, "OptionButton")
	case "maxlength":
		return strings.EqualFold(kind, "TextBox") || strings.EqualFold(kind, "ComboBox")
	case "caption", "text", "value":
		if strings.EqualFold(kind, "ListBox") && (key == "text" || key == "value") {
			return false
		}
		_, ok := spec.LookupControlProperty(kind, key)
		return ok
	default:
		return true
	}
}

func snapshotProperty(control spec.FormSpecControl, key string) (any, bool) {
	switch key {
	case "caption":
		return pointerValue(control.Caption), true
	case "text":
		if strings.EqualFold(control.Type, "ComboBox") {
			return control.Value, true
		}
		return pointerValue(control.Text), true
	case "value":
		return control.Value, true
	case "left":
		return pointerValue(control.Left), true
	case "top":
		return pointerValue(control.Top), true
	case "width":
		return pointerValue(control.Width), true
	case "height":
		return pointerValue(control.Height), true
	case "tabindex":
		return pointerValue(control.TabIndex), true
	case "enabled":
		return pointerValue(control.Enabled), true
	case "visible":
		return pointerValue(control.Visible), true
	default:
		if value, ok := control.Properties[key]; ok {
			return value, true
		}
		return nil, false
	}
}

func bagValue(kind, key string, value any) (any, error) {
	switch key {
	case "tag", "controltiptext", "groupname", "caption", "accelerator":
		v, ok := value.(string)
		if !ok {
			return nil, fmt.Errorf("property must be a string")
		}
		return v, nil
	case "backcolor", "forecolor", "bordercolor", "borderstyle", "maxlength":
		v, ok := value.(float64)
		if !ok || math.IsNaN(v) || math.IsInf(v, 0) || v != math.Trunc(v) || v < 0 || v > math.MaxUint32 {
			return nil, fmt.Errorf("property must be an unsigned 32-bit integer")
		}
		if key == "borderstyle" && v > 1 {
			return nil, fmt.Errorf("borderStyle must be 0 or 1")
		}
		if key == "maxlength" && v > math.MaxInt32 {
			return nil, fmt.Errorf("maxLength exceeds Excel range")
		}
		return int64(v), nil
	case "picturealignment", "picturesizemode":
		v, ok := numberValue(value)
		if !ok || math.IsNaN(v) || math.IsInf(v, 0) || v != math.Trunc(v) || v < 0 || v > 4 {
			return nil, fmt.Errorf("%s must be an integer in the supported range", key)
		}
		if key == "picturesizemode" && v != 0 && v != 1 && v != 3 {
			return nil, fmt.Errorf("pictureSizeMode must be 0, 1, or 3")
		}
		return int64(v), nil
	case "enabled", "visible":
		v, ok := value.(bool)
		if !ok {
			return nil, fmt.Errorf("property must be Boolean")
		}
		return v, nil
	case "tabindex":
		v, ok := value.(float64)
		if !ok || v != math.Trunc(v) || v < 0 || v > math.MaxInt16 {
			return nil, fmt.Errorf("tabIndex must be in 0..32767")
		}
		return int16(v), nil
	default:
		return convertValue(kind, key, value)
	}
}

func numberValue(value any) (float64, bool) {
	switch number := value.(type) {
	case float64:
		return number, true
	case float32:
		return float64(number), true
	case int:
		return float64(number), true
	case int32:
		return float64(number), true
	case int64:
		return float64(number), true
	case uint:
		return float64(number), true
	case uint32:
		return float64(number), true
	case uint64:
		return float64(number), true
	default:
		return 0, false
	}
}

func binaryProperty(control *oforms.Control, name string) (any, bool) {
	if control == nil {
		return nil, false
	}
	if control.MultiPage != nil && (name == "BackColor" || name == "ForeColor") {
		return binaryProperty(control.MultiPage.Hidden, name)
	}
	if name == "Tag" || name == "ControlTipText" {
		v := control.Site.Strings[name]
		return v.Text, true
	}
	if control.Record == nil {
		return nil, false
	}
	if v, ok := control.Record.Strings[name]; ok {
		return v.Text, true
	}
	if name == "GroupName" {
		return "", true
	}
	v, ok := control.Record.Values[name]
	return v, ok
}

func (c *compilation) add(control, property string, value any, path string) error {
	for _, previous := range c.edits {
		if previous.Control != control || previous.Property != property {
			continue
		}
		if reflect.DeepEqual(previous.Value, value) {
			return nil
		}
		return c.fail(Conflict, control, path, "aliases request different values for the same persisted property")
	}
	c.edits = append(c.edits, pendingEdit{Edit: oforms.Edit{Control: control, Property: property, Value: value}, path: path})
	return nil
}
