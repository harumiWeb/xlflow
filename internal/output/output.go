package output

import (
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"path/filepath"
	"sort"
	"strings"
	"unicode/utf8"

	"github.com/charmbracelet/lipgloss"
)

const (
	StatusOK     = "ok"
	StatusFailed = "failed"

	ExitSuccess     = 0
	ExitValidation  = 1
	ExitConfig      = 2
	ExitEnvironment = 3
)

type Error struct {
	Code        string   `json:"code,omitempty"`
	Message     string   `json:"message"`
	Source      string   `json:"source,omitempty"`
	Number      int      `json:"number,omitempty"`
	Line        int      `json:"line,omitempty"`
	Phase       string   `json:"phase,omitempty"`
	HResult     string   `json:"h_result,omitempty"`
	Details     any      `json:"details,omitempty"`
	Suggestions []string `json:"suggestions,omitempty"`
}

type Envelope struct {
	Status  string   `json:"status"`
	Command string   `json:"command"`
	Error   *Error   `json:"error"`
	Logs    []string `json:"logs"`

	Docs any `json:"docs,omitempty"`

	Diagnostics     any `json:"diagnostics,omitempty"`
	Workbook        any `json:"workbook,omitempty"`
	Backup          any `json:"backup,omitempty"`
	Source          any `json:"source,omitempty"`
	Bridge          any `json:"bridge,omitempty"`
	Macro           any `json:"macro,omitempty"`
	Macros          any `json:"macros,omitempty"`
	Forms           any `json:"forms,omitempty"`
	Issues          any `json:"issues,omitempty"`
	Tests           any `json:"tests,omitempty"`
	TestRun         any `json:"test_run,omitempty"`
	Diff            any `json:"diff,omitempty"`
	Inspect         any `json:"inspect,omitempty"`
	Impact          any `json:"impact,omitempty"`
	Graph           any `json:"graph,omitempty"`
	Runtime         any `json:"runtime,omitempty"`
	GUIBoundaries   any `json:"gui_boundaries,omitempty"`
	Debug           any `json:"debug,omitempty"`
	UI              any `json:"ui,omitempty"`
	Session         any `json:"session,omitempty"`
	Coordination    any `json:"coordination,omitempty"`
	Runner          any `json:"runner,omitempty"`
	Analysis        any `json:"analysis,omitempty"`
	AnalysisMetrics any `json:"analysis_metrics,omitempty"`
	// AnalysisOutcome is set only after standalone analyze completes.
	AnalysisOutcome string `json:"analysis_outcome,omitempty"`
	// Metrics contains the protocol-neutral procedure complexity metrics
	// projection. It is intentionally separate from AnalysisMetrics, which is
	// owned by the diagnostics/analyze command and has different compatibility
	// semantics.
	Metrics        any `json:"metrics,omitempty"`
	Architecture   any `json:"architecture,omitempty"`
	Check          any `json:"check,omitempty"`
	Version        any `json:"version,omitempty"`
	Update         any `json:"update,omitempty"`
	RunDiagnostic  any `json:"run_diagnostic,omitempty"`
	PushDiagnostic any `json:"push_diagnostic,omitempty"`
	Backups        any `json:"backups,omitempty"`
	BackupPrune    any `json:"backup_prune,omitempty"`
	BackupDelete   any `json:"backup_delete,omitempty"`
	Rollback       any `json:"rollback,omitempty"`
	Target         any `json:"target,omitempty"`
	Output         any `json:"output,omitempty"`
	Build          any `json:"build,omitempty"`
	Pack           any `json:"pack,omitempty"`
	Pull           any `json:"pull,omitempty"`
	Push           any `json:"push,omitempty"`
	Spec           any `json:"spec,omitempty"`
	Edit           any `json:"edit,omitempty"`
	Project        any `json:"project,omitempty"`
	State          any `json:"state,omitempty"`
	TypeDB         any `json:"type_db,omitempty"`
	Warnings       any `json:"warnings,omitempty"`
	Hints          any `json:"hints,omitempty"`
	DefaultEntry   any `json:"default_entry,omitempty"`
	Suggestions    any `json:"suggestions,omitempty"`
	Process        any `json:"process,omitempty"`
	Recovery       any `json:"recovery,omitempty"`
	Capabilities   any `json:"capabilities,omitempty"`
	Rules          any `json:"rules,omitempty"`
}

type Options struct {
	JSON        bool
	Interactive bool
	Color       bool
	Verbose     bool
}

type ExitError struct {
	Code int
	Err  error
}

func (e *ExitError) Error() string {
	if e.Err == nil {
		return fmt.Sprintf("exit code %d", e.Code)
	}
	return e.Err.Error()
}

func (e *ExitError) Unwrap() error {
	return e.Err
}

func WithExitCode(code int, err error) error {
	if err == nil {
		return nil
	}
	return &ExitError{Code: code, Err: err}
}

func ExitCode(err error) int {
	if err == nil {
		return ExitSuccess
	}
	var exitErr *ExitError
	if errors.As(err, &exitErr) {
		return exitErr.Code
	}
	return ExitConfig
}

func New(command string) Envelope {
	return Envelope{
		Status:  StatusOK,
		Command: command,
		Error:   nil,
		Logs:    []string{},
	}
}

func Failure(command string, err Error) Envelope {
	return Envelope{
		Status:  StatusFailed,
		Command: command,
		Error:   &err,
		Logs:    []string{},
	}
}

func Write(w io.Writer, env Envelope, jsonOutput bool) error {
	if jsonOutput {
		enc := json.NewEncoder(w)
		enc.SetIndent("", "  ")
		return enc.Encode(env)
	}
	if env.Status == StatusOK {
		if len(env.Logs) == 0 {
			_, err := fmt.Fprintln(w, "ok")
			return err
		}
		for _, line := range env.Logs {
			if _, err := fmt.Fprintln(w, line); err != nil {
				return err
			}
		}
		return nil
	}
	if env.Error != nil {
		for _, line := range env.Logs {
			if _, err := fmt.Fprintln(w, line); err != nil {
				return err
			}
		}
		_, err := fmt.Fprintln(w, env.Error.Message)
		return err
	}
	_, err := fmt.Fprintln(w, "failed")
	return err
}

func WriteWithOptions(w io.Writer, env Envelope, opts Options) error {
	if opts.JSON {
		enc := json.NewEncoder(w)
		enc.SetIndent("", "  ")
		return enc.Encode(jsonPayload(env, opts))
	}
	text := renderHuman(env, opts)
	if text == "" {
		text = renderFallback(env)
	}
	_, err := fmt.Fprint(w, text)
	return err
}

func jsonPayload(env Envelope, opts Options) any {
	if env.Command == "run" {
		return runJSONPayload(env, opts.Verbose)
	}
	return env
}

func runJSONPayload(env Envelope, verbose bool) map[string]any {
	payload := map[string]any{
		"status":  env.Status,
		"command": env.Command,
	}
	if env.Error != nil {
		payload["error"] = env.Error
	}
	addPayloadField(payload, "issues", env.Issues)
	addPayloadField(payload, "analysis", env.Analysis)
	addPayloadField(payload, "gui_boundaries", env.GUIBoundaries)
	if verbose {
		if env.Logs != nil {
			payload["logs"] = env.Logs
		}
		addPayloadField(payload, "diagnostics", env.Diagnostics)
		addPayloadField(payload, "workbook", env.Workbook)
		addPayloadField(payload, "backup", env.Backup)
		addPayloadField(payload, "source", env.Source)
		addPayloadField(payload, "bridge", env.Bridge)
		addPayloadField(payload, "macros", env.Macros)
		addPayloadField(payload, "forms", env.Forms)
		addPayloadField(payload, "tests", env.Tests)
		addPayloadField(payload, "diff", env.Diff)
		addPayloadField(payload, "inspect", env.Inspect)
		addPayloadField(payload, "runtime", env.Runtime)
		addPayloadField(payload, "debug", env.Debug)
		addPayloadField(payload, "ui", env.UI)
		addPayloadField(payload, "runner", env.Runner)
		addPayloadField(payload, "check", env.Check)
		addPayloadField(payload, "version", env.Version)
		addPayloadField(payload, "push_diagnostic", env.PushDiagnostic)
		addPayloadField(payload, "backups", env.Backups)
		addPayloadField(payload, "backup_prune", env.BackupPrune)
		addPayloadField(payload, "backup_delete", env.BackupDelete)
		addPayloadField(payload, "rollback", env.Rollback)
		addPayloadField(payload, "output", env.Output)
		addPayloadField(payload, "spec", env.Spec)
		addPayloadField(payload, "edit", env.Edit)
		addPayloadField(payload, "project", env.Project)
		addPayloadField(payload, "state", env.State)
		addPayloadField(payload, "hints", env.Hints)
		addPayloadField(payload, "default_entry", env.DefaultEntry)
		addPayloadField(payload, "suggestions", env.Suggestions)
		addPayloadField(payload, "process", env.Process)
	}
	if macro := compactRunMacro(env.Macro, verbose); macro != nil {
		payload["macro"] = macro
	}
	if location := runLocation(env); location != nil {
		payload["location"] = location
	}
	if session := runSessionPayload(env.Session, verbose); session != nil {
		payload["session"] = session
	}
	addPayloadField(payload, "recovery", env.Recovery)
	addPayloadField(payload, "target", env.Target)
	addPayloadField(payload, "warnings", env.Warnings)
	if suggestion := runSuggestion(env); suggestion != "" {
		payload["suggestion"] = suggestion
	}
	if verbose {
		if diag := verboseRunDiagnostic(env.RunDiagnostic); diag != nil {
			payload["run_diagnostic"] = diag
		}
	}
	return payload
}

func addPayloadField(payload map[string]any, key string, value any) {
	if value != nil {
		payload[key] = value
	}
}

func compactRunMacro(value any, verbose bool) any {
	macro := clonedObjectMap(value)
	if len(macro) == 0 {
		return nil
	}
	if verbose {
		return macro
	}
	compact := map[string]any{}
	if name, ok := macro["name"]; ok && name != nil {
		compact["name"] = name
	}
	if duration, ok := macro["duration_ms"]; ok && duration != nil {
		compact["duration_ms"] = duration
	}
	if len(compact) == 0 {
		return nil
	}
	return compact
}

func runSessionPayload(value any, verbose bool) any {
	session := clonedObjectMap(value)
	if len(session) == 0 {
		return nil
	}
	if verbose {
		return session
	}
	compact := map[string]any{}
	for _, key := range []string{"active", "mode", "dirty", "save_required", "source_of_truth", "workbook_path"} {
		if item, ok := session[key]; ok && item != nil {
			compact[key] = item
		}
	}
	if len(compact) == 0 {
		return nil
	}
	return compact
}

func runLocation(env Envelope) any {
	diag := clonedObjectMap(env.RunDiagnostic)
	location := clonedObjectMap(diag["location"])
	if len(location) > 0 {
		return location
	}
	if env.Error == nil {
		return nil
	}
	if env.Error.Source == "" && env.Error.Line == 0 {
		return nil
	}
	location = map[string]any{}
	if env.Error.Source != "" {
		location["component"] = env.Error.Source
	}
	if env.Error.Line > 0 {
		location["line"] = env.Error.Line
		location["end_line"] = env.Error.Line
	}
	if len(location) == 0 {
		return nil
	}
	return location
}

func runSuggestion(env Envelope) string {
	diag := clonedObjectMap(env.RunDiagnostic)
	if suggestion, ok := diag["suggestion"].(string); ok {
		return strings.TrimSpace(suggestion)
	}
	return ""
}

func verboseRunDiagnostic(value any) any {
	diag := clonedObjectMap(value)
	if len(diag) == 0 {
		return nil
	}
	if dialogs, ok := diag["dialogs"]; ok && dialogs != nil {
		delete(diag, "dialog")
	}
	return diag
}

func clonedObjectMap(value any) map[string]any {
	if value == nil {
		return nil
	}
	decoded := objectMap(value)
	if len(decoded) == 0 {
		return nil
	}
	clone := make(map[string]any, len(decoded))
	for key, item := range decoded {
		clone[key] = item
	}
	return clone
}

func renderHuman(env Envelope, opts Options) string {
	r := renderer{color: opts.Color}
	if standalone := r.renderInspectStandalone(env); standalone != "" {
		return standalone
	}
	var b strings.Builder
	b.WriteString(r.title(env))
	b.WriteString("\n")
	if env.Status == StatusFailed {
		b.WriteString(r.errorBlock(env))
	}
	b.WriteString(r.renderBridge(env))
	if env.Command != "inspect" && env.Command != "status" {
		b.WriteString(r.renderTargetSession(env))
	}
	switch env.Command {
	case "rules":
		b.WriteString(r.renderRules(env))
	case "version":
		b.WriteString(r.renderVersion(env))
	case "doctor":
		b.WriteString(r.renderDoctor(env))
	case "run":
		if env.Issues != nil {
			b.WriteString(r.renderLint(env))
		}
		if env.Analysis != nil || env.AnalysisMetrics != nil {
			b.WriteString(r.renderAnalysis(env))
		}
		b.WriteString(r.renderRun(env))
	case "test":
		b.WriteString(r.renderTest(env))
	case "lint":
		b.WriteString(r.renderLint(env))
	case "analyze":
		b.WriteString(r.renderAnalysis(env))
	case "metrics":
		b.WriteString(r.renderMetrics(env))
	case "architecture":
		b.WriteString(r.renderArchitecture(env))
	case "check":
		b.WriteString(r.renderCheck(env))
		if env.Issues != nil {
			b.WriteString(r.renderLint(env))
		}
		if env.Analysis != nil || env.AnalysisMetrics != nil {
			b.WriteString(r.renderAnalysis(env))
		}
	case "inspect-gui":
		b.WriteString(r.renderGUIBoundaries(env))
	case "macros":
		b.WriteString(r.renderMacros(env))
	case "list":
		b.WriteString(r.renderList(env))
	case "backup list":
		b.WriteString(r.renderBackupList(env))
	case "backup prune":
		b.WriteString(r.renderBackupPrune(env))
	case "backup delete":
		b.WriteString(r.renderBackupDelete(env))
	case "rollback":
		b.WriteString(r.renderRollback(env))
	case "session":
		b.WriteString(r.renderSession(env))
	case "status":
		b.WriteString(r.renderStatus(env))
	case "recovery clear":
		b.WriteString(r.renderRecovery(env))
	case "type db status", "type db init", "type db refresh", "type db clean":
		b.WriteString(r.renderTypeDB(env))
	case "save":
		b.WriteString(r.renderSave(env))
	case "export-image":
		b.WriteString(r.renderExportImage(env))
	case "pack":
		b.WriteString(r.renderPackIssues(env))
		b.WriteString(r.renderExportImage(env))
	case "build":
		b.WriteString(r.renderBuild(env))
		b.WriteString(r.renderWarningsAndHints(env))
	case "form export-image":
		b.WriteString(r.renderFormExportImage(env))
	case "form snapshot":
		b.WriteString(r.renderFormSnapshot(env))
	case "form build", "form apply":
		b.WriteString(r.renderFormWrite(env))
	case "edit":
		b.WriteString(r.renderEdit(env))
	case "pull", "push", "attach":
		if env.Issues != nil {
			b.WriteString(r.renderLint(env))
		}
		if env.Analysis != nil || env.AnalysisMetrics != nil {
			b.WriteString(r.renderAnalysis(env))
		}
		if env.Issues != nil || env.Analysis != nil || env.AnalysisMetrics != nil {
			b.WriteString(r.renderLogs(env))
		} else {
			b.WriteString(r.renderWorkbookSource(env))
		}
	case "fmt":
		b.WriteString(r.renderFmt(env))
	case "diff":
		b.WriteString(r.renderDiff(env))
	case "formulas inspect":
		b.WriteString(r.renderFormulaInspect(env))
	case "inspect":
		b.WriteString(r.renderInspect(env))
	case "graph dependencies":
		b.WriteString(r.renderGraphDependencies(env))
	case "process list":
		b.WriteString(r.renderProcessList(env))
	case "process cleanup":
		b.WriteString(r.renderProcessCleanup(env))
	case "new", "init", "skill install":
		b.WriteString(r.renderCreated(env))
	default:
		b.WriteString(r.renderLogs(env))
	}
	out := strings.TrimRight(b.String(), "\n")
	return out + "\n"
}

func (r renderer) renderRules(env Envelope) string {
	catalog := objectMap(env.Rules)
	items := listOfObjects(catalog["items"])
	if len(items) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	fmt.Fprintf(&b, "%-6s %-7s %-7s %-17s %-8s %s\n", "ID", "FAMILY", "SEVERITY", "SCOPE", "DEFAULT", "TITLE")
	for _, rule := range items {
		state := "disabled"
		if enabled, ok := rule["default_enabled"].(bool); ok && enabled {
			state = "enabled"
		}
		fmt.Fprintf(
			&b,
			"%-6s %-7s %-7s %-17s %-8s %s\n",
			stringValue(rule, "id"),
			stringValue(rule, "family"),
			stringValue(rule, "default_severity"),
			stringValue(rule, "scope"),
			state,
			stringValue(rule, "title"),
		)
	}
	return b.String()
}

func (r renderer) renderGraphDependencies(env Envelope) string {
	graph := objectMap(env.Graph)
	if len(graph) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(kv("Nodes", fmt.Sprintf("%d", len(listOfObjects(graph["nodes"])))))
	b.WriteString(kv("Confirmed edges", fmt.Sprintf("%d", len(listOfObjects(graph["edges"])))))
	b.WriteString(kv("Uncertain edges", fmt.Sprintf("%d", len(listOfObjects(graph["uncertain_edges"])))))
	for _, edge := range listOfObjects(graph["edges"]) {
		fmt.Fprintf(&b, "- %s: %s -> %s\n", stringValue(edge, "kind"), stringValue(edge, "from"), stringValue(edge, "to"))
	}
	return b.String()
}

func (r renderer) renderGUIBoundaries(env Envelope) string {
	boundaries := listOfObjects(env.GUIBoundaries)
	if env.GUIBoundaries == nil && env.Status == StatusFailed {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if len(boundaries) == 0 {
		b.WriteString("No GUI boundaries found.\n")
		return b.String()
	}
	b.WriteString(kv("Boundaries", fmt.Sprintf("%d", len(boundaries))))
	for _, boundary := range boundaries {
		loc := stringValue(boundary, "file")
		if n, ok := numberValue(boundary, "line"); ok && n > 0 {
			loc = fmt.Sprintf("%s:%d", loc, int(n))
		}
		fmt.Fprintf(&b, "- %s [%s] %s\n", loc, stringValue(boundary, "kind"), stringValue(boundary, "symbol"))
		if suggestion := stringValue(boundary, "suggestion"); suggestion != "" {
			b.WriteString("  ")
			b.WriteString(suggestion)
			b.WriteString("\n")
		}
	}
	return b.String()
}

func renderFallback(env Envelope) string {
	var b strings.Builder
	if env.Status == StatusOK {
		if len(env.Logs) == 0 {
			return "ok\n"
		}
		for _, line := range env.Logs {
			b.WriteString(line)
			b.WriteString("\n")
		}
		return b.String()
	}
	for _, line := range env.Logs {
		b.WriteString(line)
		b.WriteString("\n")
	}
	if env.Error != nil {
		b.WriteString(env.Error.Message)
		b.WriteString("\n")
		return b.String()
	}
	return "failed\n"
}

type renderer struct {
	color bool
}

type kvRow struct {
	Key   string
	Value string
}

func (r renderer) title(env Envelope) string {
	status := env.Status
	if status == "" {
		status = StatusOK
	}
	label := fmt.Sprintf("xlflow %s", env.Command)
	if env.Command == "" {
		label = "xlflow"
	}
	if status == StatusOK {
		if r.color {
			return r.statusBadge(StatusOK) + " " + r.style(label, "", true)
		}
		return "OK " + label
	}
	if r.color {
		return r.statusBadge(StatusFailed) + " " + r.style(label, "", true)
	}
	return "FAILED " + label
}

func (r renderer) section(title string) string {
	if title == "" {
		return "\n"
	}
	return "\n" + r.style(title+":", "39", true) + "\n"
}

func (r renderer) kvRows(rows ...kvRow) string {
	width := 0
	for _, row := range rows {
		if row.Key == "" || row.Value == "" {
			continue
		}
		if len(row.Key) > width {
			width = len(row.Key)
		}
	}
	if width == 0 {
		return ""
	}
	var b strings.Builder
	for _, row := range rows {
		if row.Key == "" || row.Value == "" {
			continue
		}
		label := fmt.Sprintf("%-*s", width+2, row.Key+":")
		b.WriteString(r.style(label, "244", false))
		b.WriteString(row.Value)
		b.WriteString("\n")
	}
	return b.String()
}

func (r renderer) table(headers []string, rows [][]string) string {
	if len(headers) == 0 {
		return ""
	}
	widths := make([]int, len(headers))
	for i, header := range headers {
		widths[i] = visibleLen(header)
	}
	for _, row := range rows {
		for i := range headers {
			value := ""
			if i < len(row) {
				value = row[i]
			}
			if width := visibleLen(value); width > widths[i] {
				widths[i] = width
			}
		}
	}
	for i := range widths {
		if maxWidth := tableColumnMaxWidth(headers[i]); widths[i] > maxWidth {
			widths[i] = maxWidth
		}
	}
	var b strings.Builder
	writeRow := func(row []string, header bool) {
		cells := make([][]string, len(headers))
		lineCount := 1
		for i := range headers {
			value := ""
			if i < len(row) {
				value = row[i]
			}
			cells[i] = wrapVisible(value, widths[i])
			if len(cells[i]) > lineCount {
				lineCount = len(cells[i])
			}
		}
		for line := 0; line < lineCount; line++ {
			for i := range headers {
				if i > 0 {
					b.WriteString("  ")
				}
				value := ""
				if line < len(cells[i]) {
					value = cells[i][line]
				}
				padded := padRightVisible(value, widths[i])
				if header {
					padded = r.style(padded, "244", true)
				}
				b.WriteString(padded)
			}
			b.WriteString("\n")
		}
	}
	writeRow(headers, true)
	separator := make([]string, len(headers))
	for i, width := range widths {
		separator[i] = strings.Repeat("-", width)
	}
	writeRow(separator, false)
	for _, row := range rows {
		writeRow(row, false)
	}
	return b.String()
}

func tableColumnMaxWidth(header string) int {
	switch strings.ToLower(strings.TrimSpace(header)) {
	case "severity":
		return 12
	case "code", "duration":
		return 12
	case "location":
		return 48
	case "message":
		return 88
	case "test":
		return 56
	case "detail":
		return 64
	default:
		return 40
	}
}

func wrapVisible(value string, width int) []string {
	if width <= 0 || visibleLen(value) <= width {
		return []string{value}
	}
	lines := []string{}
	for _, rawLine := range strings.Split(value, "\n") {
		if visibleLen(rawLine) <= width {
			lines = append(lines, rawLine)
			continue
		}
		if strings.Contains(rawLine, "\x1b[") {
			lines = append(lines, rawLine)
			continue
		}
		lines = append(lines, wrapPlainVisible(rawLine, width)...)
	}
	return lines
}

func wrapPlainVisible(value string, width int) []string {
	words := strings.Fields(value)
	if len(words) == 0 {
		return []string{""}
	}
	lines := []string{}
	current := ""
	for _, word := range words {
		if current == "" {
			if visibleLen(word) > width {
				chunks := hardWrapPlain(word, width)
				lines = append(lines, chunks[:len(chunks)-1]...)
				current = chunks[len(chunks)-1]
			} else {
				current = word
			}
			continue
		}
		if visibleLen(current)+1+visibleLen(word) <= width {
			current += " " + word
			continue
		}
		lines = append(lines, current)
		if visibleLen(word) > width {
			chunks := hardWrapPlain(word, width)
			lines = append(lines, chunks[:len(chunks)-1]...)
			current = chunks[len(chunks)-1]
		} else {
			current = word
		}
	}
	if current != "" {
		lines = append(lines, current)
	}
	return lines
}

func hardWrapPlain(value string, width int) []string {
	if width <= 0 {
		return []string{value}
	}
	lines := []string{}
	var b strings.Builder
	count := 0
	for _, r := range value {
		if count >= width {
			lines = append(lines, b.String())
			b.Reset()
			count = 0
		}
		b.WriteRune(r)
		count++
	}
	if b.Len() > 0 {
		lines = append(lines, b.String())
	}
	if len(lines) == 0 {
		return []string{""}
	}
	return lines
}

func padRightVisible(value string, width int) string {
	padding := width - visibleLen(value)
	if padding <= 0 {
		return value
	}
	return value + strings.Repeat(" ", padding)
}

func visibleLen(value string) int {
	count := 0
	inEscape := false
	for i := 0; i < len(value); i++ {
		ch := value[i]
		if inEscape {
			if ch >= '@' && ch <= '~' {
				inEscape = false
			}
			continue
		}
		if ch == 0x1b && i+1 < len(value) && value[i+1] == '[' {
			inEscape = true
			i++
			continue
		}
		if ch < 0x80 {
			count++
			continue
		}
		r, size := utf8.DecodeRuneInString(value[i:])
		if r == utf8.RuneError && size == 1 {
			count++
			continue
		}
		count++
		i += size - 1
	}
	return count
}

func (r renderer) statusBadge(status string) string {
	normalized := strings.ToLower(strings.TrimSpace(status))
	switch normalized {
	case StatusOK, "passed", "pass", "success", "succeeded", "true":
		if r.color {
			return r.style("✓ OK", "42", true)
		}
		return "[ok]"
	case StatusFailed, "fail", "error", "false":
		if r.color {
			return r.style("✖ FAILED", "196", true)
		}
		return "[x]"
	case "warning", "warn", "inconclusive":
		if r.color {
			return r.style("⚠ WARNING", "214", true)
		}
		return "[!]"
	case "info", "hint", "skipped", "skip", "not_run", "not run", "":
		if r.color {
			return r.style("ℹ INFO", "39", true)
		}
		return "[-]"
	default:
		if r.color {
			return r.style("ℹ "+strings.ToUpper(status), "39", true)
		}
		return "[" + status + "]"
	}
}

func (r renderer) renderDoctor(env Envelope) string {
	diag := objectMap(env.Diagnostics)
	if len(diag) == 0 {
		return r.renderLogs(env)
	}
	excel := objectMap(diag["excel"])
	host := objectMap(diag["host"])
	windows := objectMap(diag["windows"])
	pathTranslation := objectMap(diag["path_translation"])
	workbook := objectMap(env.Workbook)
	var b strings.Builder
	b.WriteString(r.section("Diagnostics"))
	execution := objectMap(diag["execution"])
	if len(execution) > 0 {
		b.WriteString(r.kvRows(kvRow{"Execution", stringValue(execution, "target")}, kvRow{"Backend", stringValue(execution, "backend")}, kvRow{"WSL requested", yesNo(boolValue(execution, "wsl_requested"))}))
		if !boolValue(execution, "interop_probed") {
			b.WriteString(r.kvRows(kvRow{"Windows interop", "not probed"}))
		}
		if stringValue(execution, "backend") == "file" && stringValue(execution, "target") == "local" {
			b.WriteString(r.kvRows(kvRow{"Environment", stringValue(host, "os")}, kvRow{"WSL detected", yesNo(boolValue(host, "is_wsl"))}))
			b.WriteString(r.doctorTypeDBLine(env))
			b.WriteString(r.renderWarningsAndHints(env))
			b.WriteString(r.renderLogs(env))
			return b.String()
		}
	}
	if boolValue(host, "is_wsl") {
		distro := stringValue(host, "distro")
		if distro == "" {
			distro = "detected"
		}
		b.WriteString(r.kvRows(kvRow{"WSL", distro}))
	}
	if len(windows) > 0 {
		detail := stringValue(windows, "xlflow_path")
		if version := stringValue(windows, "xlflow_version"); version != "" {
			if detail != "" {
				detail += " "
			}
			detail += "(" + version + ")"
		}
		if detail == "" {
			detail = "Windows xlflow.exe"
		}
		b.WriteString(r.checkLine(boolValue(windows, "xlflow_found"), "Windows xlflow", detail))
		b.WriteString(r.checkLine(boolValue(windows, "bridge_found"), "Windows bridge", "Excel bridge is available"))
	}
	if len(pathTranslation) > 0 {
		detail := stringValue(pathTranslation, "windows_path")
		if detail == "" {
			detail = "Windows-visible project path"
		}
		b.WriteString(r.checkLine(boolValue(pathTranslation, "supported"), "Path translation", detail))
	}
	if selected := stringValue(diag, "selected_bridge"); selected != "" {
		b.WriteString(r.kvRows(kvRow{"Selected bridge", selected}))
	}
	if requested := stringValue(diag, "requested_bridge"); requested != "" {
		b.WriteString(r.kvRows(kvRow{"Requested bridge", requested}))
	}
	if _, ok := boolValueOK(diag, "fallback"); ok {
		b.WriteString(r.kvRows(kvRow{"Fallback", yesNo(boolValue(diag, "fallback"))}))
	}
	if _, ok := boolValueOK(diag, "legacy"); ok {
		role := "primary"
		if boolValue(diag, "legacy") {
			role = "deprecated legacy"
		}
		b.WriteString(r.kvRows(kvRow{"Bridge role", role}))
	}
	b.WriteString(r.checkLine(r.doctorBool(diag, excel, "excel_installed", "com_activation"), "Excel automation", "Excel COM can be created"))
	systemProfileDesktop := objectMap(excel["systemprofile_desktop"])
	if len(systemProfileDesktop) > 0 {
		systemProfileStatus, systemProfileDetail := summarizeSystemProfileDesktop(systemProfileDesktop)
		switch systemProfileStatus {
		case "ok":
			b.WriteString(r.checkLine(true, "Systemprofile Desktop", systemProfileDetail))
		case "warning":
			b.WriteString(r.warnLine("Systemprofile Desktop", systemProfileDetail))
		default:
			b.WriteString(r.checkLine(false, "Systemprofile Desktop", systemProfileDetail))
		}
		if systemProfileStatus == "failed" && (env.Error == nil || env.Error.Code != "systemprofile_desktop_missing") {
			system32Path, syswow64Path := systemProfileDesktopPaths(systemProfileDesktop)
			b.WriteString("\n")
			b.WriteString("systemprofile Desktop directories are missing.\n")
			b.WriteString("Create both directories:\n")
			b.WriteString("- ")
			b.WriteString(system32Path)
			b.WriteString("\n")
			b.WriteString("- ")
			b.WriteString(syswow64Path)
			b.WriteString("\n\n")
			b.WriteString("This is required for Excel COM automation in non-interactive sessions such as SSH, services, or CI.\n")
		}
	}
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(r.checkLine(boolValue(diag, "workbook_openable"), "Workbook", path))
		if _, ok := boolValueOK(diag, "workbook_vbproject_access"); ok {
			detail := "configured workbook VBProject is accessible"
			if err := stringValue(diag, "workbook_vbproject_access_error"); err != "" {
				detail = err
			}
			b.WriteString(r.checkLine(boolValue(diag, "workbook_vbproject_access"), "Workbook VBProject", detail))
		}
	} else {
		b.WriteString(r.skipLine("Workbook", "Not checked; run xlflow doctor --workbook to open the configured workbook"))
	}
	b.WriteString(r.checkLine(r.doctorBool(diag, excel, "vbide_access", ""), "VBIDE access", "VBA project object model is available"))
	if _, ok := boolValueOK(excel, "vbproject_access"); ok {
		detail := "temporary workbook VBProject is accessible"
		if err := stringValue(excel, "vbproject_access_error"); err != "" {
			detail = err
		}
		b.WriteString(r.checkLine(boolValue(excel, "vbproject_access"), "VBProject access", detail))
	}
	if typeDBLine := r.doctorTypeDBLine(env); typeDBLine != "" {
		b.WriteString(typeDBLine)
	}
	if fix := stringValue(diag, "fix"); fix != "" {
		b.WriteString("\n")
		b.WriteString(r.style("Fix:", "214", true))
		b.WriteString(" ")
		b.WriteString(fix)
		b.WriteString("\n")
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) doctorTypeDBLine(env Envelope) string {
	db := objectMap(env.TypeDB)
	if len(db) == 0 {
		return ""
	}
	dir := stringValue(db, "dir")
	if dir == "" {
		dir = "global generated TypeLib DB"
	}
	if !boolValue(db, "manifest_exists") {
		return r.warnLine("Generated Type DB", "not initialized at "+dir)
	}
	if boolValue(db, "stale") {
		reason := stringValue(db, "reason")
		if reason == "" {
			reason = "stale"
		}
		return r.warnLine("Generated Type DB", reason+" at "+dir)
	}
	generatedFiles := stringList(db["generated_files"])
	detail := dir
	if len(generatedFiles) > 0 {
		detail = fmt.Sprintf("%d generated file(s) at %s", len(generatedFiles), dir)
	}
	return r.checkLine(true, "Generated Type DB", detail)
}

func summarizeSystemProfileDesktop(systemProfileDesktop map[string]any) (string, string) {
	system32 := objectMap(systemProfileDesktop["system32"])
	syswow64 := objectMap(systemProfileDesktop["syswow64"])
	system32Status := stringValue(system32, "status")
	syswow64Status := stringValue(syswow64, "status")
	switch {
	case system32Status == "exists" && syswow64Status == "exists":
		return "ok", "systemprofile Desktop directories are available"
	case system32Status == "missing" || syswow64Status == "missing":
		return "failed", "systemprofile Desktop directories are missing"
	case system32Status == "access_denied" && syswow64Status == "access_denied":
		return "warning", "systemprofile Desktop paths could not be inspected without elevated permissions"
	case system32Status == "access_denied":
		return "warning", "System32 path could not be inspected without elevated permissions"
	case syswow64Status == "access_denied":
		return "warning", "SysWOW64 path could not be inspected without elevated permissions"
	default:
		return "warning", "systemprofile Desktop readiness could not be fully inspected"
	}
}

func systemProfileDesktopPaths(systemProfileDesktop map[string]any) (string, string) {
	system32 := objectMap(systemProfileDesktop["system32"])
	syswow64 := objectMap(systemProfileDesktop["syswow64"])
	system32Path := stringValue(system32, "path")
	if system32Path == "" {
		system32Path = "C:\\Windows\\System32\\config\\systemprofile\\Desktop"
	}
	syswow64Path := stringValue(syswow64, "path")
	if syswow64Path == "" {
		syswow64Path = "C:\\Windows\\SysWOW64\\config\\systemprofile\\Desktop"
	}
	return system32Path, syswow64Path
}

func (r renderer) doctorBool(diag map[string]any, excel map[string]any, flatKey string, nestedKey string) bool {
	if v, ok := boolValueOK(diag, flatKey); ok {
		return v
	}
	key := nestedKey
	if key == "" {
		key = flatKey
	}
	if v, ok := boolValueOK(excel, key); ok {
		return v
	}
	return false
}

func (r renderer) renderVersion(env Envelope) string {
	version := objectMap(env.Version)
	if len(version) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if value := stringValue(version, "version"); value != "" {
		b.WriteString(kv("Version", value))
	}
	if value := stringValue(version, "commit"); value != "" {
		b.WriteString(kv("Commit", value))
	}
	if value := stringValue(version, "date"); value != "" {
		b.WriteString(kv("Date", value))
	}
	if value := stringValue(version, "executable_path"); value != "" {
		b.WriteString(kv("Executable", value))
	}
	if value := stringValue(version, "go_version"); value != "" {
		b.WriteString(kv("Go", value))
	}
	if value := stringValue(version, "module_path"); value != "" {
		b.WriteString(kv("Module", value))
	}
	settings := listOfObjects(version["build_settings"])
	if len(settings) > 0 {
		b.WriteString("\n")
		b.WriteString(r.style("Build settings", "", true))
		b.WriteString("\n")
		for _, setting := range settings {
			b.WriteString(kv(stringValue(setting, "key"), stringValue(setting, "value")))
		}
	}
	scripts := listOfObjects(version["scripts"])
	if len(scripts) > 0 {
		b.WriteString("\n")
		b.WriteString(r.style("Scripts", "", true))
		b.WriteString("\n")
		for _, script := range scripts {
			label := stringValue(script, "command")
			summary := stringValue(script, "source")
			if path := stringValue(script, "path"); path != "" {
				summary += " (" + path + ")"
			}
			b.WriteString(kv(label, summary))
		}
	}
	features := listOfObjects(version["features"])
	if len(features) > 0 {
		b.WriteString("\n")
		b.WriteString(r.style("Features", "", true))
		b.WriteString("\n")
		for _, feature := range features {
			fmt.Fprintf(&b, "- %s: %s\n", stringValue(feature, "name"), stringValue(feature, "description"))
		}
	}
	return b.String()
}

func (r renderer) renderTypeDB(env Envelope) string {
	db := objectMap(env.TypeDB)
	if len(db) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if dir := stringValue(db, "dir"); dir != "" {
		b.WriteString(kv("Directory", dir))
	}
	if path := stringValue(db, "manifest_path"); path != "" {
		b.WriteString(kv("Manifest", path))
	}
	if _, ok := boolValueOK(db, "manifest_exists"); ok {
		b.WriteString(kv("Manifest state", yesNo(boolValue(db, "manifest_exists"))))
	}
	if generatedAt := stringValue(db, "generated_at"); generatedAt != "" {
		b.WriteString(kv("Generated at", generatedAt))
	}
	if _, ok := boolValueOK(db, "stale"); ok {
		b.WriteString(kv("Stale", yesNo(boolValue(db, "stale"))))
	}
	if reason := stringValue(db, "reason"); reason != "" {
		b.WriteString(kv("Reason", reason))
	}
	libraries := listOfObjects(db["libraries"])
	if len(libraries) > 0 {
		b.WriteString("Libraries:\n")
		for _, library := range libraries {
			name := stringValue(library, "name")
			if name == "" {
				name = stringValue(library, "libid")
			}
			state := "missing"
			if boolValue(library, "exists") {
				state = "present"
			}
			if boolValue(library, "stale") {
				state += ", stale"
			}
			output := stringValue(library, "output")
			if output != "" {
				output = " -> " + output
			}
			fmt.Fprintf(&b, "- %s (%s)%s\n", name, state, output)
		}
	}
	files := stringList(db["generated_files"])
	if len(files) > 0 {
		b.WriteString("Generated files:\n")
		for _, file := range files {
			b.WriteString("- ")
			b.WriteString(file)
			b.WriteString("\n")
		}
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) checkLine(ok bool, name, detail string) string {
	marker := r.statusBadge(StatusFailed)
	if ok {
		marker = r.statusBadge(StatusOK)
	}
	return fmt.Sprintf("%s %s - %s\n", marker, r.style(name, "", true), detail)
}

func (r renderer) skipLine(name, detail string) string {
	return fmt.Sprintf("%s %s - %s\n", r.statusBadge("info"), r.style(name, "", true), detail)
}

func (r renderer) warnLine(name, detail string) string {
	return fmt.Sprintf("%s %s - %s\n", r.statusBadge("warning"), r.style(name, "", true), detail)
}

func summarizeRuntime(runtime map[string]any) string {
	if len(runtime) == 0 {
		return ""
	}
	mode := stringValue(runtime, "mode_name")
	if mode == "" {
		mode = stringValue(runtime, "mode")
	}
	if mode == "" {
		return ""
	}
	parts := []string{mode}
	if source := stringValue(runtime, "source"); source != "" {
		parts = append(parts, "source="+source)
	}
	if injected, ok := boolValueOK(runtime, "injected"); ok {
		if injected {
			parts = append(parts, "workbook marker injected")
		} else {
			parts = append(parts, "workbook marker not injected")
		}
	}
	return strings.Join(parts, ", ")
}

func (r renderer) renderRun(env Envelope) string {
	macro := objectMap(env.Macro)
	workbook := objectMap(env.Workbook)
	runtime := objectMap(env.Runtime)
	debugResult := objectMap(env.Debug)
	ui := objectMap(env.UI)
	if len(macro) == 0 && len(workbook) == 0 && len(runtime) == 0 && len(debugResult) == 0 && len(ui) == 0 && env.RunDiagnostic == nil {
		var b strings.Builder
		b.WriteString(r.renderLogs(env))
		b.WriteString(r.renderDebug(env))
		b.WriteString(r.renderWarningsAndHints(env))
		return b.String()
	}
	var b strings.Builder
	b.WriteString(r.section("Macro"))
	if name := stringValue(macro, "name"); name != "" {
		b.WriteString(r.kvRows(kvRow{"Name", name}))
	}
	if summary := summarizeRuntime(runtime); summary != "" {
		b.WriteString(r.kvRows(kvRow{"Runtime", summary}))
	}
	if duration, ok := numberValue(macro, "duration_ms"); ok {
		b.WriteString(r.kvRows(kvRow{"Duration", fmt.Sprintf("%dms", int(duration))}))
	}
	workbookRows := []kvRow{}
	if path := stringValue(workbook, "path"); path != "" {
		workbookRows = append(workbookRows, kvRow{"Path", path})
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		workbookRows = append(workbookRows, kvRow{"Session", sessionSummary})
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		workbookRows = append(workbookRows, kvRow{"Save", r.style(save, "214", true)})
	}
	if summary := summarizeRunWorkbookResult(workbook); summary != "" {
		workbookRows = append(workbookRows, kvRow{"Result", summary})
	}
	if len(workbookRows) > 0 {
		b.WriteString(r.section("Workbook"))
		b.WriteString(r.kvRows(workbookRows...))
	}
	b.WriteString(r.renderLogs(env))
	b.WriteString(r.renderUI(env))
	b.WriteString(r.renderDebug(env))
	if diag := objectMap(env.RunDiagnostic); len(diag) > 0 {
		b.WriteString(r.section("Diagnostic"))
		if kind := stringValue(diag, "kind"); kind != "" {
			b.WriteString(r.kvRows(kvRow{"Kind", kind}))
		}
		if messages := stringList(diag["message"]); len(messages) > 0 {
			b.WriteString("Message:\n")
			for _, line := range messages {
				b.WriteString("  ")
				b.WriteString(line)
				b.WriteString("\n")
			}
		} else if message := stringValue(diag, "message"); message != "" {
			b.WriteString(r.kvRows(kvRow{"Message", message}))
		}
		if loc := objectMap(diag["location"]); len(loc) > 0 {
			parts := []string{}
			for _, key := range []string{"module", "procedure", "file", "source_path"} {
				if v := stringValue(loc, key); v != "" {
					parts = append(parts, v)
				}
			}
			if n, ok := numberValue(loc, "line"); ok && n > 0 {
				parts = append(parts, fmt.Sprintf("line %d", int(n)))
			}
			if n, ok := numberValue(loc, "column"); ok && n > 0 {
				parts = append(parts, fmt.Sprintf("column %d", int(n)))
			}
			if token := stringValue(loc, "token"); token != "" {
				parts = append(parts, token)
			} else if text := stringValue(loc, "text"); text != "" {
				parts = append(parts, text)
			}
			if len(parts) > 0 {
				b.WriteString(r.kvRows(kvRow{"Location", strings.Join(parts, " ")}))
			}
		}
		if cause := stringValue(diag, "likely_cause"); cause != "" {
			b.WriteString(r.kvRows(kvRow{"Likely cause", cause}))
		}
		if suggestion := stringValue(diag, "suggestion"); suggestion != "" {
			b.WriteString(r.kvRows(kvRow{"Suggestion", suggestion}))
		}
		if nearby := stringList(diag["nearby_code"]); len(nearby) > 0 {
			b.WriteString("Nearby code:\n")
			for _, line := range nearby {
				b.WriteString("  ")
				b.WriteString(line)
				b.WriteString("\n")
			}
		}
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderTest(env Envelope) string {
	tests := listOfObjects(env.Tests)
	if env.Tests == nil {
		var b strings.Builder
		b.WriteString(r.renderLogs(env))
		b.WriteString(r.renderUI(env))
		b.WriteString(r.renderDebug(env))
		b.WriteString(r.renderWarningsAndHints(env))
		return b.String()
	}
	workbook := objectMap(env.Workbook)
	runtime := objectMap(env.Runtime)
	passed := 0
	failed := 0
	skipped := 0
	todo := 0
	inconclusive := 0
	notRun := 0
	flaky := 0
	attempts := 0
	for _, test := range tests {
		switch stringValue(test, "status") {
		case "passed":
			passed++
		case "failed":
			failed++
		case "skipped":
			skipped++
		case "todo":
			todo++
		case "inconclusive":
			inconclusive++
		case "not_run":
			notRun++
		default:
			notRun++
		}
		if boolValue(test, "flaky") {
			flaky++
		}
		if n, ok := numberValue(test, "attempts"); ok {
			attempts += int(n)
		}
	}
	var b strings.Builder
	b.WriteString(r.section("Summary"))
	summary := fmt.Sprintf("%d passed, %d failed", passed, failed)
	if skipped > 0 {
		summary += fmt.Sprintf(", %d skipped", skipped)
	}
	if todo > 0 {
		summary += fmt.Sprintf(", %d todo", todo)
	}
	if inconclusive > 0 {
		summary += fmt.Sprintf(", %d inconclusive", inconclusive)
	}
	if notRun > 0 {
		summary += fmt.Sprintf(", %d not run", notRun)
	}
	if flaky > 0 {
		summary += fmt.Sprintf(", %d flaky", flaky)
	}
	if attempts > 0 {
		summary += fmt.Sprintf(", %d attempts", attempts)
	}
	summary += fmt.Sprintf(", %d total", len(tests))
	b.WriteString(r.kvRows(kvRow{"Tests", summary}))
	b.WriteString(r.section("Runtime"))
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(r.kvRows(kvRow{"Workbook", path}))
	}
	if summary := summarizeRuntime(runtime); summary != "" {
		b.WriteString(r.kvRows(kvRow{"Runtime", summary}))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(r.kvRows(kvRow{"Session", sessionSummary}))
	}
	if needsSave := summarizeSaveRequirement(workbook); needsSave != "" {
		b.WriteString(r.kvRows(kvRow{"Save", r.style(needsSave, "214", true)}))
	}
	rows := make([][]string, 0, len(tests))
	for _, test := range tests {
		status := stringValue(test, "status")
		marker := testStatusMarker(r, status)
		if status == "passed" && boolValue(test, "flaky") {
			marker = "FLAKY PASS"
		}
		name := stringValue(test, "name")
		module := stringValue(test, "module")
		duration := ""
		if n, ok := numberValue(test, "duration_ms"); ok {
			duration = fmt.Sprintf("%dms", int(n))
		}
		if boolValue(test, "flaky") {
			if n, ok := numberValue(test, "attempts"); ok {
				duration = fmt.Sprintf("after %d attempts", int(n))
			}
		}
		errText := ""
		if errMap := objectMap(test["error"]); len(errMap) > 0 {
			errText = stringValue(errMap, "message")
		}
		if errText == "" {
			errText = stringValue(test, "reason")
		}
		rows = append(rows, []string{marker + " " + strings.Trim(strings.Join([]string{module, name}, "."), "."), duration, errText})
	}
	b.WriteString(r.section("Tests"))
	b.WriteString(r.table([]string{"Test", "Duration", "Message"}, rows))
	b.WriteString(r.renderUI(env))
	b.WriteString(r.renderDebug(env))
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func testStatusMarker(r renderer, status string) string {
	switch status {
	case "passed":
		return r.statusBadge("passed")
	case "failed":
		return r.statusBadge("failed")
	case "skipped":
		if r.color {
			return r.style("SKIP", "39", true)
		}
		return "[s]"
	case "todo":
		if r.color {
			return r.style("TODO", "135", true)
		}
		return "[t]"
	case "inconclusive":
		if r.color {
			return r.style("?", "214", true)
		}
		return "[?]"
	case "not_run":
		if r.color {
			return r.style("NOT RUN", "244", true)
		}
		return "[-]"
	default:
		return r.statusBadge("info")
	}
}

func (r renderer) renderDiagnostic(title string, value any) string {
	diag := objectMap(value)
	if len(diag) == 0 {
		return ""
	}
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.style(title, "", true))
	b.WriteString("\n")
	if kind := stringValue(diag, "kind"); kind != "" {
		b.WriteString(kv("Kind", kind))
	}
	if loc := objectMap(diag["location"]); len(loc) > 0 {
		parts := []string{}
		for _, key := range []string{"module", "component", "procedure", "file", "source_path"} {
			if v := stringValue(loc, key); v != "" {
				parts = append(parts, v)
			}
		}
		if n, ok := numberValue(loc, "line"); ok && n > 0 {
			parts = append(parts, fmt.Sprintf("line %d", int(n)))
		}
		if n, ok := numberValue(loc, "column"); ok && n > 0 {
			parts = append(parts, fmt.Sprintf("column %d", int(n)))
		}
		if text := stringValue(loc, "text"); text != "" {
			parts = append(parts, text)
		}
		if len(parts) > 0 {
			b.WriteString(kv("Location", strings.Join(parts, " ")))
		}
	}
	return b.String()
}

func (r renderer) renderDebug(env Envelope) string {
	debugResult := objectMap(env.Debug)
	events := listOfObjects(debugResult["events"])
	count := len(events)
	if total, ok := numberValue(debugResult, "count"); ok && int(total) > count {
		count = int(total)
	}
	if count == 0 {
		return ""
	}
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.style("Debug", "", true))
	b.WriteString("\n")
	b.WriteString(kv("Events", fmt.Sprintf("%d", count)))
	if boolValue(debugResult, "truncated") {
		b.WriteString(kv("Retention", "truncated to recent events"))
	}
	for _, event := range events {
		b.WriteString("- ")
		b.WriteString(summarizeDebugEvent(event))
		b.WriteString("\n")
	}
	return b.String()
}

func summarizeDebugEvent(event map[string]any) string {
	parts := []string{"log"}
	if message := stringValue(event, "message"); message != "" {
		parts = append(parts, "message="+message)
	}
	if source := stringValue(event, "source"); source != "" {
		parts = append(parts, "source="+source)
	}
	if mode := stringValue(event, "runtime_mode"); mode != "" {
		parts = append(parts, "mode="+mode)
	}
	if errText := stringValue(event, "error"); errText != "" {
		parts = append(parts, "error="+errText)
	}
	return strings.Join(parts, " ")
}

func (r renderer) renderUI(env Envelope) string {
	ui := objectMap(env.UI)
	events := listOfObjects(ui["events"])
	if len(events) == 0 {
		return ""
	}
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.style("UI", "", true))
	b.WriteString("\n")
	b.WriteString(kv("Events", fmt.Sprintf("%d", len(events))))
	for _, event := range events {
		b.WriteString("- ")
		b.WriteString(summarizeUIEvent(event))
		b.WriteString("\n")
	}
	return b.String()
}

func summarizeUIEvent(event map[string]any) string {
	kind := stringValue(event, "kind")
	if kind == "" {
		kind = "dialog"
	}
	id := stringValue(event, "dialog_id")
	parts := []string{kind}
	if id != "" {
		parts = append(parts, "id="+id)
	}
	if source := stringValue(event, "response_source"); source != "" {
		parts = append(parts, "source="+source)
	}
	if result := stringValue(event, "resolved_result"); result != "" {
		parts = append(parts, "result="+result)
	}
	if value := stringValue(event, "resolved_value"); value != "" {
		if boolValue(event, "redacted") {
			value = "[redacted]"
		}
		parts = append(parts, "value="+value)
	}
	if errText := stringValue(event, "error"); errText != "" {
		parts = append(parts, "error="+errText)
	}
	return strings.Join(parts, " ")
}

func (r renderer) renderLint(env Envelope) string {
	issues := listOfObjects(env.Issues)
	if env.Issues == nil && env.Status == StatusFailed {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString(r.section("Lint"))
	if len(issues) == 0 {
		b.WriteString("No lint issues found.\n")
		b.WriteString(r.renderWarningsAndHints(env))
		return b.String()
	}
	b.WriteString(r.kvRows(kvRow{"Issues", fmt.Sprintf("%d", len(issues))}))
	rows := make([][]string, 0, len(issues))
	for _, issue := range issues {
		rows = append(rows, []string{
			r.severityBadge(stringValue(issue, "severity")),
			stringValue(issue, "code"),
			lintIssueLocation(issue),
			lintIssueMessage(issue),
		})
	}
	b.WriteString(r.table([]string{"Severity", "Code", "Location", "Message"}, rows))
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func lintIssueLocation(issue map[string]any) string {
	loc := stringValue(issue, "file")
	if n, ok := numberValue(issue, "line"); ok && n > 0 {
		loc = fmt.Sprintf("%s:%d", loc, int(n))
	}
	if n, ok := numberValue(issue, "column"); ok && n > 0 {
		loc = fmt.Sprintf("%s:%d", loc, int(n))
	}
	return loc
}

func lintIssueMessage(issue map[string]any) string {
	message := stringValue(issue, "message")
	if stringValue(issue, "code") == "VB014" {
		details := make([]string, 0, 2)
		if node := stringValue(issue, "parser_node"); node != "" {
			detail := "Parser recovery: " + node
			if token := stringValue(issue, "parser_token"); token != "" {
				detail += " near " + formatLintSourceExcerpt(token)
			}
			details = append(details, detail+".")
		}
		if context := stringValue(issue, "context"); context != "" {
			details = append(details, "Context: "+formatLintSourceExcerpt(context))
		}
		if len(details) > 0 {
			message = strings.TrimSpace(message + " " + strings.Join(details, " "))
		}
	}
	if suggestion := stringValue(issue, "suggestion"); suggestion != "" {
		message = strings.TrimSpace(message + " Suggestion: " + suggestion)
	}
	return message
}

func formatLintSourceExcerpt(value string) string {
	return fmt.Sprintf("%q", value)
}

func (r renderer) renderAnalysis(env Envelope) string {
	findings := listOfObjects(env.Analysis)
	if env.Analysis == nil && env.Status == StatusFailed {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString(r.section("Analysis"))
	if len(findings) == 0 {
		b.WriteString("No analysis findings found.\n")
		b.WriteString(r.renderAnalysisMetrics(env.AnalysisMetrics))
		b.WriteString(r.renderWarningsAndHints(env))
		return b.String()
	}
	b.WriteString(r.kvRows(kvRow{"Findings", fmt.Sprintf("%d", len(findings))}))
	rows := make([][]string, 0, len(findings))
	for _, finding := range findings {
		loc := stringValue(finding, "file")
		if n, ok := numberValue(finding, "line"); ok && n > 0 {
			loc = fmt.Sprintf("%s:%d", loc, int(n))
		}
		message := stringValue(finding, "message")
		if suggestion := stringValue(finding, "suggestion"); suggestion != "" {
			message += " Suggestion: " + suggestion
		}
		rows = append(rows, []string{
			r.severityBadge(stringValue(finding, "severity")),
			stringValue(finding, "code"),
			loc,
			message,
		})
	}
	b.WriteString(r.table([]string{"Severity", "Code", "Location", "Message"}, rows))
	b.WriteString(r.renderAnalysisMetrics(env.AnalysisMetrics))
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderAnalysisMetrics(value any) string {
	metrics := objectMap(value)
	state := objectMap(metrics["module_state"])
	fields := listOfObjects(state["fields"])
	if len(fields) == 0 {
		return ""
	}
	var b strings.Builder
	b.WriteString("Module state metrics:\n")
	b.WriteString(r.kvRows(kvRow{"Fields", fmt.Sprintf("%d", len(fields))}))
	limit := len(fields)
	if limit > 10 {
		limit = 10
	}
	rows := make([][]string, 0, limit)
	for _, field := range fields[:limit] {
		rows = append(rows, []string{
			stringValue(field, "module") + "." + stringValue(field, "name"),
			fmt.Sprintf("%d", intNumber(field, "reader_count")),
			fmt.Sprintf("%d", intNumber(field, "writer_count")),
			fmt.Sprintf("%d", intNumber(field, "root_count")),
			stringValue(field, "classification"),
		})
	}
	b.WriteString(r.table([]string{"Field", "Readers", "Writers", "Roots", "Class"}, rows))
	if len(fields) > limit {
		fmt.Fprintf(&b, "%d more field(s); use --json for the complete metrics.\n", len(fields)-limit)
	}
	return b.String()
}

// renderMetrics renders the standalone procedure-complexity projection. The
// metrics command deliberately has its own renderer so that the existing
// analyze/module-state presentation remains unchanged.
func (r renderer) renderMetrics(env Envelope) string {
	metrics := objectMap(env.Metrics)
	procedures := listOfObjects(metrics["procedures"])
	var b strings.Builder
	b.WriteString(r.section("Procedure metrics"))
	if version, ok := numberValue(metrics, "schema_version"); ok {
		b.WriteString(r.kvRows(kvRow{"Schema", fmt.Sprintf("v%d", int(version))}))
	}
	if len(procedures) == 0 {
		b.WriteString("No procedures found.\n")
	} else {
		headers := []string{
			"Procedure", "Complexity", "Nesting", "Statements", "Source lines",
			"Branches", "Loops", "GoTo", "Exits", "Parameters", "ByRef",
			"Locals", "Fan-out", "Boolean params", "Optional Boolean",
			"Vague Boolean", "Boolean branches", "Boolean statements",
		}
		rows := make([][]string, 0, len(procedures))
		for _, procedure := range procedures {
			rows = append(rows, []string{
				metricsProcedureLocation(procedure),
				metricsNumber(procedure, "cyclomatic_complexity"),
				metricsNumber(procedure, "max_nesting_depth"),
				metricsNumber(procedure, "statement_count"),
				metricsNumber(procedure, "source_line_count"),
				metricsNumber(procedure, "branch_count"),
				metricsNumber(procedure, "loop_count"),
				metricsNumber(procedure, "goto_count"),
				metricsNumber(procedure, "exit_point_count", "exit_points"),
				metricsNumber(procedure, "parameter_count", "parameters"),
				metricsNumber(procedure, "byref_parameter_count", "byref_parameters"),
				metricsNumber(procedure, "local_variable_count", "local_variables"),
				metricsNumber(procedure, "call_fan_out"),
				metricsNumber(procedure, "boolean_parameter_count"),
				metricsNumber(procedure, "optional_boolean_parameter_count"),
				metricsNumber(procedure, "vague_boolean_parameter_count"),
				metricsNumber(procedure, "boolean_control_branch_count"),
				metricsNumber(procedure, "boolean_controlled_statement_count"),
			})
		}
		b.WriteString(r.table(headers, rows))
	}
	if diagnostics := listOfObjects(env.Diagnostics); len(diagnostics) > 0 {
		renderDiagnostics := func(title string, selected []map[string]any, hotspot bool) {
			if len(selected) == 0 {
				return
			}
			b.WriteString(r.section(title))
			rows := make([][]string, 0, len(selected))
			for _, diagnostic := range selected {
				label := stringValue(diagnostic, "metric")
				if hotspot {
					score, _ := numberValue(diagnostic, "score")
					label = fmt.Sprintf("rank %d / score %.2f", intNumber(diagnostic, "rank"), score)
				}
				rows = append(rows, []string{r.severityBadge(stringValue(diagnostic, "severity")), label, metricsDiagnosticLocation(diagnostic), metricsDiagnosticMessage(diagnostic)})
			}
			b.WriteString(r.table([]string{"Severity", "Metric", "Location", "Message"}, rows))
		}
		thresholds := make([]map[string]any, 0)
		hotspotDiagnostics := make([]map[string]any, 0)
		for _, diagnostic := range diagnostics {
			if stringValue(diagnostic, "code") == "MX002" {
				hotspotDiagnostics = append(hotspotDiagnostics, diagnostic)
			} else {
				thresholds = append(thresholds, diagnostic)
			}
		}
		renderDiagnostics("Thresholds", thresholds, false)
		renderDiagnostics("Hotspot selections", hotspotDiagnostics, true)
	}
	if hotspots := objectMap(metrics["hotspots"]); len(hotspots) > 0 {
		b.WriteString(r.section("Architectural hotspots"))
		for _, kind := range []string{"procedures", "modules"} {
			entities := listOfObjects(hotspots[kind])
			if len(entities) == 0 {
				continue
			}
			limit := len(entities)
			if limit > 10 {
				limit = 10
			}
			rows := make([][]string, 0, limit)
			for _, entity := range entities[:limit] {
				score, _ := numberValue(entity, "score")
				label := metricsProcedureLocation(entity)
				if kind == "modules" {
					label = metricsHotspotModuleLocation(entity)
				}
				rows = append(rows, []string{
					fmt.Sprintf("%d", intNumber(entity, "rank")),
					label,
					fmt.Sprintf("%.2f", score),
					fmt.Sprintf("%d", intNumber(entity, "active_signal_count")),
				})
			}
			fmt.Fprintf(&b, "%s:\n", titleCaseASCII(kind))
			b.WriteString(r.table([]string{"Rank", "Entity", "Score", "Signals"}, rows))
			if len(entities) > limit {
				fmt.Fprintf(&b, "%d more %s hotspot(s); use --json for the complete metrics.\n", len(entities)-limit, kind)
			}
		}
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func titleCaseASCII(value string) string {
	if value == "" {
		return value
	}
	return strings.ToUpper(value[:1]) + value[1:]
}

func metricsProcedureLocation(procedure map[string]any) string {
	name := stringValue(procedure, "name")
	if name == "" {
		name = stringValue(procedure, "procedure")
	}
	module := stringValue(procedure, "module")
	if module != "" {
		name = module + "." + name
	}
	file := stringValue(procedure, "file")
	line := intNumber(procedure, "start_line")
	if line == 0 {
		line = intNumber(procedure, "startLine")
	}
	if line == 0 {
		line = intNumber(procedure, "line")
	}
	if line == 0 {
		declaration := objectMap(procedure["declaration_range"])
		line = intNumber(declaration, "startLine")
		if line == 0 {
			line = intNumber(declaration, "start_line")
		}
	}
	if file != "" && line > 0 {
		return fmt.Sprintf("%s:%d %s", file, line, name)
	}
	if file != "" && name != "" {
		return file + " " + name
	}
	return name
}

func metricsHotspotModuleLocation(module map[string]any) string {
	file := stringValue(module, "file")
	name := stringValue(module, "module")
	line := intNumber(module, "line")
	if file != "" && line > 0 {
		return fmt.Sprintf("%s:%d %s", file, line, name)
	}
	if file != "" && name != "" {
		return file + " " + name
	}
	if file != "" {
		return file
	}
	return name
}

func metricsNumber(procedure map[string]any, keys ...string) string {
	for _, key := range keys {
		if value, ok := numberValue(procedure, key); ok {
			return fmt.Sprintf("%d", int(value))
		}
	}
	// A collector may group the scalar values under a metrics object. Accept
	// that representation as well; this keeps the renderer forward compatible
	// while the JSON contract remains explicit at the envelope level.
	if nested := objectMap(procedure["metrics"]); len(nested) > 0 {
		for _, key := range keys {
			if value, ok := numberValue(nested, key); ok {
				return fmt.Sprintf("%d", int(value))
			}
		}
	}
	return "0"
}

func metricsDiagnosticLocation(diagnostic map[string]any) string {
	file := stringValue(diagnostic, "file")
	line := intNumber(diagnostic, "line")
	if file != "" && line > 0 {
		return fmt.Sprintf("%s:%d", file, line)
	}
	return file
}

func metricsDiagnosticMessage(diagnostic map[string]any) string {
	if message := stringValue(diagnostic, "message"); message != "" {
		return message
	}
	metric := stringValue(diagnostic, "metric")
	value := metricsNumber(diagnostic, "value")
	threshold := metricsNumber(diagnostic, "threshold")
	return fmt.Sprintf("%s = %s exceeds threshold %s", metric, value, threshold)
}

func (r renderer) renderCheck(env Envelope) string {
	check := objectMap(env.Check)
	if len(check) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString(r.section("Check"))
	rows := [][]string{}
	for _, name := range []string{"lint", "analyze", "doctor"} {
		item := objectMap(check[name])
		if len(item) == 0 {
			continue
		}
		status := stringValue(item, "status")
		if status == "" {
			status = "ok"
		}
		count := ""
		if n, ok := numberValue(item, "count"); ok {
			count = fmt.Sprintf(" (%d)", int(n))
		}
		rows = append(rows, []string{name, r.statusBadge(status), strings.TrimSpace(status + count)})
	}
	if len(rows) > 0 {
		b.WriteString(r.table([]string{"Check", "Status", "Detail"}, rows))
	}
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) severityBadge(severity string) string {
	switch strings.ToLower(strings.TrimSpace(severity)) {
	case "error":
		if r.color {
			return r.style("✖ error", "196", true)
		}
		return "[error]"
	case "warning", "warn":
		if r.color {
			return r.style("⚠ warning", "214", true)
		}
		return "[warning]"
	case "information", "info", "":
		if r.color {
			return r.style("ℹ info", "39", true)
		}
		return "[info]"
	default:
		if r.color {
			return r.style("ℹ "+severity, "39", true)
		}
		return "[" + severity + "]"
	}
}

func (r renderer) renderMacros(env Envelope) string {
	macros := listOfObjects(env.Macros)
	if env.Macros == nil && env.Status == StatusFailed {
		return r.renderLogs(env)
	}
	workbook := objectMap(env.Workbook)
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(kv("Session", sessionSummary))
	}
	b.WriteString(kv("Entrypoints", fmt.Sprintf("%d", len(macros))))
	for _, macro := range macros {
		name := stringValue(macro, "qualified_name")
		if name == "" {
			name = strings.Trim(strings.Join([]string{stringValue(macro, "module"), stringValue(macro, "name")}, "."), ".")
		}
		args := strings.Join(stringList(macro["args"]), ", ")
		if args != "" {
			args = "(" + args + ")"
		}
		kind := stringValue(macro, "kind")
		if kind != "" {
			kind = " [" + kind + "]"
		}
		fmt.Fprintf(&b, "- %s%s%s\n", name, args, kind)
		runnable := boolValue(macro, "runnable")
		if runnable {
			b.WriteString("    Runnable: yes\n")
			if cmd := stringValue(macro, "run_command"); cmd != "" {
				fmt.Fprintf(&b, "    Run: %s\n", cmd)
			}
		} else {
			reason := stringValue(macro, "reason_not_runnable")
			if reason == "" {
				reason = "unknown"
			}
			fmt.Fprintf(&b, "    Runnable: no\n    Reason: %s\n", reason)
		}
	}
	if entry, ok := env.DefaultEntry.(string); ok && entry != "" {
		b.WriteString("\n")
		fmt.Fprintf(&b, "Default entry:\n  %s\n", entry)
	}
	suggestions := listOfObjects(env.Suggestions)
	if len(suggestions) > 0 {
		b.WriteString("\nNext:\n")
		for _, s := range suggestions {
			title := stringValue(s, "title")
			cmd := stringValue(s, "command")
			if title != "" {
				fmt.Fprintf(&b, "  %s:\n", title)
			}
			if cmd != "" {
				fmt.Fprintf(&b, "    %s\n", cmd)
			}
		}
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderList(env Envelope) string {
	forms := listOfObjects(env.Forms)
	workbook := objectMap(env.Workbook)
	if env.Forms == nil && len(workbook) == 0 && env.Warnings == nil && env.Hints == nil {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(kv("Session", sessionSummary))
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		b.WriteString(kv("Save", save))
	}
	if env.Forms == nil {
		b.WriteString(kv("Forms", "unavailable"))
	} else {
		b.WriteString(kv("Forms", fmt.Sprintf("%d", len(forms))))
	}
	for _, form := range forms {
		name := stringValue(form, "name")
		if name == "" {
			continue
		}
		details := []string{}
		if value, ok := boolValueOK(form, "has_frx"); ok && value {
			details = append(details, "has .frx")
		}
		if path := stringValue(form, "source_path"); path != "" {
			details = append(details, path)
		}
		if len(details) == 0 {
			fmt.Fprintf(&b, "- %s\n", name)
			continue
		}
		fmt.Fprintf(&b, "- %s (%s)\n", name, strings.Join(details, ", "))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderBackupList(env Envelope) string {
	backups := listOfObjects(env.Backups)
	if env.Backups == nil {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(kv("Backups", fmt.Sprintf("%d", len(backups))))
	for _, item := range backups {
		line := []string{stringValue(item, "id")}
		if created := stringValue(item, "created_at"); created != "" {
			line = append(line, created)
		}
		if reason := stringValue(item, "reason"); reason != "" {
			line = append(line, reason)
		}
		if workbook := stringValue(item, "workbook"); workbook != "" {
			line = append(line, workbook)
		}
		if path := stringValue(item, "path"); path != "" {
			line = append(line, path)
		}
		b.WriteString("- ")
		b.WriteString(strings.Join(line, " | "))
		b.WriteString("\n")
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderBackupPrune(env Envelope) string {
	prune := objectMap(env.BackupPrune)
	if len(prune) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	dryRun := boolValue(prune, "dry_run")
	b.WriteString(kv("Dry run", yesNo(dryRun)))
	b.WriteString(kv("Candidates", fmt.Sprintf("%d", intNumber(prune, "matched"))))
	b.WriteString(kv("Deleted", fmt.Sprintf("%d", intNumber(prune, "deleted"))))
	b.WriteString(kv("Failed", fmt.Sprintf("%d", intNumber(prune, "failed"))))
	b.WriteString(kv("Freed", formatBytes(int64Number(prune, "freed_bytes"))))
	if dryRun {
		b.WriteString("No files were deleted.\n")
	}
	candidates := listOfObjects(prune["candidates"])
	for _, item := range candidates {
		line := []string{stringValue(item, "id")}
		if reasons := stringList(item["reasons"]); len(reasons) > 0 {
			line = append(line, strings.Join(reasons, ","))
		}
		if path := stringValue(item, "path"); path != "" {
			line = append(line, path)
		}
		b.WriteString("- ")
		b.WriteString(strings.Join(line, " | "))
		b.WriteString("\n")
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderBackupDelete(env Envelope) string {
	deleted := objectMap(env.BackupDelete)
	if len(deleted) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if id := stringValue(deleted, "id"); id != "" {
		b.WriteString(kv("Backup ID", id))
	}
	if path := stringValue(deleted, "path"); path != "" {
		b.WriteString(kv("Deleted", path))
	}
	b.WriteString(kv("Freed", formatBytes(int64Number(deleted, "freed_bytes"))))
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderRollback(env Envelope) string {
	rollback := objectMap(env.Rollback)
	target := objectMap(env.Target)
	if len(rollback) == 0 && len(target) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if summary := summarizeTarget(target); summary != "" {
		b.WriteString(kv("Target", summary))
	}
	restored := objectMap(rollback["restored_from"])
	if id := stringValue(restored, "id"); id != "" {
		b.WriteString(kv("Backup ID", id))
	}
	if path := stringValue(restored, "path"); path != "" {
		b.WriteString(kv("Restored from", path))
	}
	if reason := stringValue(restored, "reason"); reason != "" {
		b.WriteString(kv("Reason", reason))
	}
	if created := stringValue(restored, "created_at"); created != "" {
		b.WriteString(kv("Created", created))
	}
	safety := objectMap(rollback["safety_backup"])
	if id := stringValue(safety, "id"); id != "" {
		b.WriteString(kv("Safety backup", id))
	}
	if path := stringValue(safety, "path"); path != "" {
		b.WriteString(kv("Safety path", path))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderWorkbookSource(env Envelope) string {
	workbook := objectMap(env.Workbook)
	backup := objectMap(env.Backup)
	source := objectMap(env.Source)
	pull := objectMap(env.Pull)
	push := objectMap(env.Push)
	if len(workbook) == 0 && len(backup) == 0 && len(source) == 0 && len(pull) == 0 && len(push) == 0 && env.PushDiagnostic == nil && env.Warnings == nil && env.Hints == nil {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if path := stringValue(backup, "path"); path != "" {
		b.WriteString(kv("Backup", path))
	}
	if path := stringValue(source, "path"); path != "" {
		b.WriteString(kv("Source", path))
	}
	if backend := stringValue(pull, "backend"); backend != "" {
		b.WriteString(kv("Backend", backend))
	} else if backend := stringValue(push, "backend"); backend != "" {
		b.WriteString(kv("Backend", backend))
	}
	if authority := stringValue(pull, "source"); authority != "" {
		b.WriteString(kv("Authority", authority))
	}
	if validation := stringValue(push, "vbe_validation"); validation == "not_performed" {
		b.WriteString(kv("VBE validation", "not performed"))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(kv("Session", sessionSummary))
	}
	if summary := summarizeWorkbookSourceResult(env.Command, workbook, source); summary != "" {
		b.WriteString(kv("Result", summary))
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		b.WriteString(kv("Save", save))
	}
	if updated, ok := boolValueOK(source, "updated"); ok {
		b.WriteString(kv("Source updated", fmt.Sprintf("%t", updated)))
	}
	b.WriteString(r.renderDiagnostic("Diagnostic", env.PushDiagnostic))
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderExportImage(env Envelope) string {
	workbook := objectMap(env.Workbook)
	target := objectMap(env.Target)
	outputPayload := objectMap(env.Output)
	if len(workbook) == 0 && len(target) == 0 && len(outputPayload) == 0 && env.Warnings == nil && env.Hints == nil {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	} else if path := stringValue(target, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if summary := summarizeExportImageTarget(target); summary != "" {
		b.WriteString(kv("Export target", summary))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(kv("Session", sessionSummary))
	}
	if sheet := stringValue(target, "sheet"); sheet != "" {
		b.WriteString(kv("Sheet", sheet))
	}
	if cellRange := stringValue(target, "range"); cellRange != "" {
		b.WriteString(kv("Selection", cellRange))
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		b.WriteString(kv("Save", save))
	}
	if path := stringValue(outputPayload, "path"); path != "" {
		b.WriteString(kv("Output", path))
	}
	if format := stringValue(outputPayload, "format"); format != "" {
		b.WriteString(kv("Format", strings.ToUpper(format)))
	}
	if width, ok := numberValue(outputPayload, "width_px"); ok {
		if height, ok := numberValue(outputPayload, "height_px"); ok {
			b.WriteString(kv("Size", fmt.Sprintf("%d x %d px", int(width), int(height))))
		}
	}
	if value, ok := boolValueOK(outputPayload, "default"); ok {
		b.WriteString(kv("Default path", fmt.Sprintf("%t", value)))
	}
	if value, ok := boolValueOK(outputPayload, "created_parent_dirs"); ok {
		b.WriteString(kv("Created dirs", fmt.Sprintf("%t", value)))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderFormSnapshot(env Envelope) string {
	workbook := objectMap(env.Workbook)
	target := objectMap(env.Target)
	form := objectMap(env.Forms)
	outputPayload := objectMap(env.Output)
	if len(workbook) == 0 && len(target) == 0 && len(form) == 0 && len(outputPayload) == 0 && env.Warnings == nil && env.Hints == nil {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	} else if path := stringValue(target, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if summary := summarizeTarget(target); summary != "" {
		b.WriteString(kv("Snapshot target", summary))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(kv("Session", sessionSummary))
	}
	if name := stringValue(form, "name"); name != "" {
		b.WriteString(kv("Form", name))
	}
	if basis := stringValue(form, "basis"); basis != "" {
		b.WriteString(kv("Basis", basis))
	}
	if caption := stringValue(form, "caption"); caption != "" {
		b.WriteString(kv("Caption", caption))
	}
	if coord := stringValue(form, "coordinate_system"); coord != "" {
		b.WriteString(kv("Coordinates", coord))
	}
	if count, ok := numberValue(form, "control_count"); ok {
		b.WriteString(kv("Controls", fmt.Sprintf("%d", int(count))))
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		b.WriteString(kv("Save", save))
	}
	if path := stringValue(outputPayload, "path"); path != "" {
		b.WriteString(kv("Output", path))
	}
	if format := stringValue(outputPayload, "format"); format != "" {
		b.WriteString(kv("Format", strings.ToUpper(format)))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderFormExportImage(env Envelope) string {
	workbook := objectMap(env.Workbook)
	target := objectMap(env.Target)
	form := objectMap(env.Forms)
	outputPayload := objectMap(env.Output)
	if len(workbook) == 0 && len(target) == 0 && len(form) == 0 && len(outputPayload) == 0 && env.Warnings == nil && env.Hints == nil {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	} else if path := stringValue(target, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if summary := summarizeTarget(target); summary != "" {
		b.WriteString(kv("Export target", summary))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(kv("Session", sessionSummary))
	}
	if name := stringValue(form, "name"); name != "" {
		b.WriteString(kv("Form", name))
	} else if name := stringValue(target, "form"); name != "" {
		b.WriteString(kv("Form", name))
	}
	if basis := stringValue(form, "basis"); basis != "" {
		b.WriteString(kv("Basis", basis))
	}
	if initializer := stringValue(form, "initializer"); initializer != "" {
		b.WriteString(kv("Initializer", initializer))
	}
	if captureState := stringValue(target, "capture_state"); captureState != "" {
		b.WriteString(kv("Capture", captureState))
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		b.WriteString(kv("Save", save))
	}
	if path := stringValue(outputPayload, "path"); path != "" {
		b.WriteString(kv("Output", path))
	}
	if format := stringValue(outputPayload, "format"); format != "" {
		b.WriteString(kv("Format", strings.ToUpper(format)))
	}
	if width, ok := numberValue(outputPayload, "width_px"); ok {
		if height, ok := numberValue(outputPayload, "height_px"); ok {
			b.WriteString(kv("Size", fmt.Sprintf("%d x %d px", int(width), int(height))))
		}
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderFormWrite(env Envelope) string {
	workbook := objectMap(env.Workbook)
	target := objectMap(env.Target)
	form := objectMap(env.Forms)
	spec := objectMap(env.Spec)
	if len(workbook) == 0 && len(target) == 0 && len(form) == 0 && len(spec) == 0 && env.Warnings == nil && env.Hints == nil {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	} else if path := stringValue(target, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if summary := summarizeTarget(target); summary != "" {
		b.WriteString(kv("Write target", summary))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(kv("Session", sessionSummary))
	}
	if action := stringValue(form, "action"); action != "" {
		b.WriteString(kv("Action", action))
	}
	if name := stringValue(form, "name"); name != "" {
		b.WriteString(kv("Form", name))
	}
	if basis := stringValue(form, "basis"); basis != "" {
		b.WriteString(kv("Basis", basis))
	}
	if coord := stringValue(form, "coordinate_system"); coord != "" {
		b.WriteString(kv("Coordinates", coord))
	}
	if count, ok := numberValue(form, "control_count"); ok {
		b.WriteString(kv("Controls", fmt.Sprintf("%d", int(count))))
	}
	if specPath := stringValue(form, "spec_path"); specPath != "" {
		b.WriteString(kv("Spec", specPath))
	}
	if overwrite, ok := boolValueOK(form, "overwrite"); ok {
		b.WriteString(kv("Overwrite", fmt.Sprintf("%t", overwrite)))
	}
	if len(spec) > 0 && stringValue(form, "spec_path") == "" {
		b.WriteString(renderSpecMetadata(spec))
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		b.WriteString(kv("Save", save))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	if suggestion := stringValue(spec, "suggestion"); suggestion != "" {
		b.WriteString(kv("Remediation", suggestion))
	}
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderEdit(env Envelope) string {
	workbook := objectMap(env.Workbook)
	target := objectMap(env.Target)
	edit := objectMap(env.Edit)
	if len(workbook) == 0 && len(target) == 0 && len(edit) == 0 && env.Warnings == nil && env.Hints == nil {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	} else if path := stringValue(target, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if summary := summarizeTarget(target); summary != "" {
		b.WriteString(kv("Edit target", summary))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(kv("Session", sessionSummary))
	}
	if selector := summarizeEditSelector(edit); selector != "" {
		b.WriteString(kv("Selection", selector))
	}
	if summary := summarizeEditMutation(edit); summary != "" {
		b.WriteString(kv("Mutation", summary))
	}
	if events := summarizeEditEvents(edit); events != "" {
		b.WriteString(kv("Events", events))
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		b.WriteString(kv("Save", save))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderProcessList(env Envelope) string {
	processes := listOfObjects(env.Process)
	if env.Process == nil && env.Status == StatusFailed {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if env.Process == nil {
		b.WriteString(kv("Processes", "unavailable"))
		return b.String()
	}
	b.WriteString(kv("Processes", fmt.Sprintf("%d", len(processes))))
	for _, proc := range processes {
		pid := intNumber(proc, "pid")
		hasWorkbook, workbookKnown := boolValueOK(proc, "has_workbook")
		workbookLabel := "unknown"
		if workbookKnown {
			if hasWorkbook {
				workbookLabel = "has workbook"
			} else {
				workbookLabel = "no workbook"
			}
		}
		fmt.Fprintf(&b, "- PID %d %s\n", pid, workbookLabel)
	}
	if len(processes) == 0 {
		b.WriteString("0 processes found.\n")
	}
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderProcessCleanup(env Envelope) string {
	if env.Process == nil && env.Status == StatusFailed {
		return r.renderLogs(env)
	}
	payload := objectMap(env.Process)
	var b strings.Builder
	b.WriteString("\n")
	if env.Process == nil {
		b.WriteString("Process cleanup result unavailable.\n")
		return b.String()
	}
	mode := stringValue(payload, "mode")
	if mode == "" {
		mode = "unknown"
	}
	total := intNumber(payload, "total")
	results := listOfObjects(payload["results"])
	terminatedCount := 0
	failedCount := 0
	for _, res := range results {
		if boolValue(res, "terminated") {
			terminatedCount++
		} else {
			failedCount++
		}
	}
	b.WriteString(kv("Mode", mode))
	b.WriteString(kv("Total", fmt.Sprintf("%d", total)))
	for _, res := range results {
		pid := intNumber(res, "pid")
		method := stringValue(res, "method")
		terminated := boolValue(res, "terminated")
		statusLabel := "terminated"
		if !terminated {
			statusLabel = "failed"
		}
		fmt.Fprintf(&b, "- PID: %d %s (%s)\n", pid, statusLabel, method)
	}
	fmt.Fprintf(&b, "%d terminated, %d failed\n", terminatedCount, failedCount)
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderFmt(env Envelope) string {
	output := objectMap(env.Output)
	warnings := listOfObjects(env.Warnings)
	hints := listOfObjects(env.Hints)
	if len(output) == 0 && len(warnings) == 0 && len(hints) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")

	changed, _ := numberValue(output, "changed")
	unchanged, _ := numberValue(output, "unchanged")
	skipped, _ := numberValue(output, "skipped")
	total, _ := numberValue(output, "total")
	mode := stringValue(output, "mode")

	summaryParts := []string{}
	if changed > 0 {
		summaryParts = append(summaryParts, fmt.Sprintf("%d %s", int(changed), fmtSummaryLabel(mode, int(changed))))
	}
	if unchanged > 0 {
		summaryParts = append(summaryParts, fmt.Sprintf("%d unchanged", int(unchanged)))
	}
	if skipped > 0 {
		summaryParts = append(summaryParts, fmt.Sprintf("%d skipped", int(skipped)))
	}
	if total > 0 {
		summaryParts = append(summaryParts, fmt.Sprintf("%d total", int(total)))
	}
	if len(summaryParts) > 0 {
		b.WriteString(kv("Summary", strings.Join(summaryParts, ", ")))
	}

	if paths := stringList(output["changed_paths"]); len(paths) > 0 {
		b.WriteString("Changed:\n")
		for _, p := range paths {
			fmt.Fprintf(&b, "- %s\n", p)
		}
	}
	if paths := stringList(output["skipped_paths"]); len(paths) > 0 {
		b.WriteString("Skipped:\n")
		for _, p := range paths {
			fmt.Fprintf(&b, "- %s\n", p)
		}
	}

	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func fmtSummaryLabel(mode string, count int) string {
	switch mode {
	case "write":
		return pluralize(count, "formatted")
	case "check":
		return pluralize(count, "not formatted")
	case "diff":
		return pluralize(count, "would be reformatted")
	case "inspect", "":
		return pluralize(count, "would be formatted")
	default:
		return pluralize(count, "changed")
	}
}

func pluralize(count int, label string) string {
	return label
}

func (r renderer) renderDiff(env Envelope) string {
	diff := objectMap(env.Diff)
	if len(diff) == 0 {
		return r.renderLogs(env)
	}
	summary := objectMap(diff["summary"])
	var b strings.Builder
	b.WriteString("\n")
	total, _ := numberValue(summary, "total_diffs")
	b.WriteString(kv("Total diffs", fmt.Sprintf("%d", int(total))))
	for _, key := range []string{"sheet_diffs", "cell_diffs", "vba_diffs"} {
		if value, ok := numberValue(summary, key); ok {
			b.WriteString(kv(labelFromKey(key), fmt.Sprintf("%d", int(value))))
		}
	}
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderFormulaInspect(env Envelope) string {
	outputPayload := objectMap(env.Output)
	payload := objectMap(outputPayload["formulas_inspect"])
	if len(payload) == 0 {
		return r.renderLogs(env)
	}
	switch stringValue(payload, "view") {
	case "summary":
		return r.renderFormulaInspectSummary(payload)
	case "sheet":
		return r.renderFormulaInspectSheet(payload)
	case "cell":
		return r.renderFormulaInspectCell(payload)
	case "range":
		return r.renderFormulaInspectRange(payload)
	default:
		return r.renderLogs(env)
	}
}

func (r renderer) renderFormulaInspectSummary(payload map[string]any) string {
	var b strings.Builder
	b.WriteString("\nFormula summary\n\n")
	if workbook := stringValue(payload, "workbook"); workbook != "" {
		b.WriteString(kv("Workbook", workbook))
	}
	if dir := stringValue(payload, "dir"); dir != "" {
		b.WriteString(kv("Snapshot", dir))
	}
	sheets := listOfObjects(payload["sheets"])
	if len(sheets) == 0 {
		b.WriteString("\nNo formula regions found.\n")
	} else {
		b.WriteString("\nSheets:\n")
		for _, sheet := range sheets {
			fmt.Fprintf(&b, "  %s\n", stringValue(sheet, "name"))
			fmt.Fprintf(&b, "    formula regions: %d\n", intNumber(sheet, "formula_region_count"))
			fmt.Fprintf(&b, "    formula cells: %d\n", intNumber(sheet, "formula_cell_count"))
			b.WriteString("    parse: " + formulaParseStatusText(objectMap(sheet["parse_status"])) + "\n")
			writeIndentedStringList(&b, "    features:", stringList(sheet["features"]), "      ")
			writeIndentedStringList(&b, "    depends on sheets:", stringList(sheet["depends_on_sheets"]), "      ")
			b.WriteString("\n")
		}
	}
	names := listOfObjects(payload["defined_names"])
	if len(names) > 0 {
		b.WriteString("Defined names:\n")
		for _, name := range names {
			scope := stringValue(name, "scope")
			label := stringValue(name, "name")
			if scope != "" && scope != "workbook" {
				label = scope + "!" + label
			}
			fmt.Fprintf(&b, "  %s -> %s\n", label, stringValue(name, "refers_to"))
		}
	}
	return b.String()
}

func (r renderer) renderFormulaInspectSheet(payload map[string]any) string {
	var b strings.Builder
	sheet := stringValue(payload, "sheet")
	if sheet == "" {
		sheet = "Sheet"
	}
	fmt.Fprintf(&b, "\n%s formulas\n\n", sheet)
	for _, region := range listOfObjects(payload["regions"]) {
		writeFormulaInspectRegion(&b, region, true)
	}
	return b.String()
}

func (r renderer) renderFormulaInspectCell(payload map[string]any) string {
	var b strings.Builder
	cell := stringValue(payload, "cell")
	fmt.Fprintf(&b, "\n%s\n\n", cell)
	region := objectMap(payload["region"])
	if len(region) == 0 {
		fmt.Fprintf(&b, "%s is not part of any formula region.\n", cell)
		return b.String()
	}
	b.WriteString("Region:\n")
	fmt.Fprintf(&b, "  %s\n\n", stringValue(region, "range"))
	if pattern := stringValue(region, "formula_r1c1"); pattern != "" {
		b.WriteString("Formula pattern:\n")
		fmt.Fprintf(&b, "  %s\n\n", pattern)
	} else if formula := stringValue(region, "formula"); formula != "" {
		b.WriteString("Formula:\n")
		fmt.Fprintf(&b, "  %s\n\n", formula)
	}
	if exampleCell := stringValue(region, "example_cell"); exampleCell != "" {
		b.WriteString("Example:\n")
		fmt.Fprintf(&b, "  %s = %s\n\n", exampleCell, strings.TrimPrefix(stringValue(region, "example_formula"), "="))
	}
	if expanded := stringValue(payload, "expanded_formula"); expanded != "" {
		fmt.Fprintf(&b, "Expanded formula at %s:\n", cell)
		fmt.Fprintf(&b, "  %s\n\n", expanded)
	}
	b.WriteString("Parse:\n")
	fmt.Fprintf(&b, "  %s\n", stringValue(region, "parse_status"))
	writeIndentedStringList(&b, "Features:", stringList(region["features"]), "  ")
	writeIndentedStringList(&b, "Depends on:", stringList(region["depends_on_sheets"]), "  ")
	return b.String()
}

func (r renderer) renderFormulaInspectRange(payload map[string]any) string {
	var b strings.Builder
	fmt.Fprintf(&b, "\nFormula regions overlapping %s\n\n", stringValue(payload, "range"))
	regions := listOfObjects(payload["regions"])
	if len(regions) == 0 {
		b.WriteString("No formula regions overlap this range.\n")
		return b.String()
	}
	for _, region := range regions {
		writeFormulaInspectRegion(&b, region, false)
	}
	return b.String()
}

func writeFormulaInspectRegion(b *strings.Builder, region map[string]any, includeDetails bool) {
	fmt.Fprintf(b, "%s\n", stringValue(region, "range"))
	if pattern := stringValue(region, "formula_r1c1"); pattern != "" {
		fmt.Fprintf(b, "  pattern: %s\n", pattern)
	} else if formula := stringValue(region, "formula"); formula != "" {
		fmt.Fprintf(b, "  formula: %s\n", formula)
	}
	if exampleCell := stringValue(region, "example_cell"); exampleCell != "" {
		fmt.Fprintf(b, "  example: %s = %s\n", exampleCell, strings.TrimPrefix(stringValue(region, "example_formula"), "="))
	}
	if includeDetails {
		fmt.Fprintf(b, "  cells: %d\n", intNumber(region, "count"))
		fmt.Fprintf(b, "  parse: %s\n", stringValue(region, "parse_status"))
		writeIndentedStringList(b, "  features:", stringList(region["features"]), "    ")
		writeIndentedStringList(b, "  depends on:", stringList(region["depends_on_sheets"]), "    ")
	}
	b.WriteString("\n")
}

func writeIndentedStringList(b *strings.Builder, label string, values []string, itemIndent string) {
	if len(values) == 0 {
		return
	}
	b.WriteString(label)
	b.WriteString("\n")
	for _, value := range values {
		fmt.Fprintf(b, "%s%s\n", itemIndent, value)
	}
}

func formulaParseStatusText(status map[string]any) string {
	return fmt.Sprintf("ok %d, partial %d, failed %d", intNumber(status, "ok"), intNumber(status, "partial"), intNumber(status, "failed"))
}

func (r renderer) renderInspectStandalone(env Envelope) string {
	if env.Command != "inspect" || env.Status != StatusOK {
		return ""
	}
	payload := objectMap(env.Inspect)
	if len(payload) == 0 {
		return ""
	}
	switch stringValue(payload, "format") {
	case "json":
		standalone := map[string]any{}
		for key, value := range payload {
			standalone[key] = value
		}
		if env.Target != nil {
			standalone["target_state"] = env.Target
		}
		if env.Session != nil {
			standalone["session"] = env.Session
		}
		if env.Warnings != nil {
			standalone["warnings"] = env.Warnings
		}
		if env.Hints != nil {
			standalone["hints"] = env.Hints
		}
		data, err := json.MarshalIndent(standalone, "", "  ")
		if err != nil {
			return ""
		}
		return string(data) + "\n"
	case "markdown":
		text := strings.TrimRight(r.renderInspectMarkdown(env, payload), "\n")
		if text == "" {
			return ""
		}
		return text + "\n"
	default:
		return ""
	}
}

func (r renderer) renderInspect(env Envelope) string {
	payload := objectMap(env.Inspect)
	if len(payload) == 0 {
		return r.renderLogs(env)
	}
	switch stringValue(payload, "target") {
	case "workbook":
		return r.renderInspectWorkbook(env, payload)
	case "sheets":
		return r.renderInspectSheets(env, payload)
	case "form":
		return r.renderInspectForm(env, payload)
	case "range", "used-range":
		return r.renderInspectRange(env, payload)
	case "cell":
		return r.renderInspectCell(env, payload)
	case "calls":
		return r.renderInspectCalls(env, payload)
	case "symbols":
		return r.renderInspectSymbols(env, payload)
	default:
		return r.renderLogs(env)
	}
}

func (r renderer) renderInspectWorkbook(env Envelope, payload map[string]any) string {
	workbook := objectMap(payload["workbook"])
	if len(workbook) == 0 {
		return ""
	}
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.renderInspectTargetSession(env))
	b.WriteString(renderInspectTargetInfo(payload))
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if name := stringValue(workbook, "name"); name != "" {
		b.WriteString(kv("Name", name))
	}
	if active := stringValue(workbook, "active_sheet"); active != "" {
		b.WriteString(kv("Active sheet", active))
	}
	sheets := listOfObjects(workbook["sheets"])
	b.WriteString(kv("Sheets", fmt.Sprintf("%d", len(sheets))))
	for _, sheet := range sheets {
		fmt.Fprintf(
			&b,
			"- %d. %s (%s, used %s, %d row(s) x %d column(s))\n",
			intNumber(sheet, "index"),
			stringValue(sheet, "name"),
			visibleLabel(sheet),
			emptyDash(stringValue(sheet, "used_range")),
			intNumber(sheet, "row_count"),
			intNumber(sheet, "column_count"),
		)
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderInspectSheets(env Envelope, payload map[string]any) string {
	sheets := listOfObjects(payload["sheets"])
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.renderInspectTargetSession(env))
	b.WriteString(renderInspectTargetInfo(payload))
	b.WriteString(kv("Sheets", fmt.Sprintf("%d", len(sheets))))
	for _, sheet := range sheets {
		fmt.Fprintf(
			&b,
			"- %d. %s (%s, used %s, %d row(s) x %d column(s))\n",
			intNumber(sheet, "index"),
			stringValue(sheet, "name"),
			visibleLabel(sheet),
			emptyDash(stringValue(sheet, "used_range")),
			intNumber(sheet, "row_count"),
			intNumber(sheet, "column_count"),
		)
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderInspectRange(env Envelope, payload map[string]any) string {
	snapshot := objectMap(payload["range"])
	if len(snapshot) == 0 {
		return ""
	}
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.renderInspectTargetSession(env))
	b.WriteString(renderInspectTargetInfo(payload))
	if sheet := stringValue(snapshot, "sheet"); sheet != "" {
		b.WriteString(kv("Sheet", sheet))
	}
	if value := stringValue(snapshot, "range"); value != "" {
		b.WriteString(kv("Range", value))
	}
	if value := stringValue(snapshot, "used_range"); value != "" {
		b.WriteString(kv("Used range", value))
	}
	if value := stringValue(snapshot, "returned_range"); value != "" {
		b.WriteString(kv("Returned", value))
	}
	b.WriteString(kv("Size", fmt.Sprintf("%d row(s) x %d column(s)", intNumber(snapshot, "row_count"), intNumber(snapshot, "column_count"))))
	if boolValue(snapshot, "truncated") {
		b.WriteString(kv("Truncated", "true"))
	}
	if boolValue(snapshot, "style_included") {
		b.WriteString(kv("Style", "included"))
	}
	for _, warning := range stringList(snapshot["warnings"]) {
		b.WriteString("! ")
		b.WriteString(warning)
		b.WriteString("\n")
	}
	values := matrixStrings(snapshot["values"])
	if len(values) == 0 {
		b.WriteString("Values: <empty>\n")
		b.WriteString(r.renderWarningsAndHints(env))
		return b.String()
	}
	b.WriteString("Values:\n")
	for _, row := range values {
		b.WriteString("  ")
		b.WriteString(strings.Join(row, " | "))
		b.WriteString("\n")
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderInspectCell(env Envelope, payload map[string]any) string {
	cell := objectMap(payload["cell"])
	if len(cell) == 0 {
		return ""
	}
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.renderInspectTargetSession(env))
	b.WriteString(renderInspectTargetInfo(payload))
	if sheet := stringValue(cell, "sheet"); sheet != "" {
		b.WriteString(kv("Sheet", sheet))
	}
	if address := stringValue(cell, "address"); address != "" {
		b.WriteString(kv("Cell", address))
	}
	b.WriteString(kv("Value", emptyDash(stringValue(cell, "value"))))
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderInspectForm(env Envelope, payload map[string]any) string {
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.renderInspectTargetSession(env))
	b.WriteString(renderInspectTargetInfo(payload))
	if form := objectMap(payload["form"]); len(form) > 0 {
		b.WriteString(renderInspectFormSnapshot(form, ""))
		b.WriteString(r.renderWarningsAndHints(env))
		return b.String()
	}
	forms := objectMap(payload["forms"])
	if len(forms) == 0 {
		b.WriteString(kv("Forms", "unavailable"))
		b.WriteString(r.renderWarningsAndHints(env))
		return b.String()
	}
	for _, basis := range []string{"runtime", "designer"} {
		snapshot := objectMap(forms[basis])
		if len(snapshot) == 0 {
			continue
		}
		if b.Len() > 1 {
			b.WriteString("\n")
		}
		b.WriteString(renderInspectFormSnapshot(snapshot, basis))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderInspectMarkdown(env Envelope, payload map[string]any) string {
	switch stringValue(payload, "target") {
	case "workbook":
		workbook := objectMap(payload["workbook"])
		if len(workbook) == 0 {
			return ""
		}
		var b strings.Builder
		b.WriteString(renderInspectTargetSessionMarkdown(env))
		if info := renderInspectTargetInfoMarkdown(payload); info != "" {
			b.WriteString(info)
		}
		if path := stringValue(workbook, "path"); path != "" {
			b.WriteString("Workbook: ")
			b.WriteString(path)
			b.WriteString("\n")
		}
		if active := stringValue(workbook, "active_sheet"); active != "" {
			b.WriteString("Active sheet: ")
			b.WriteString(active)
			b.WriteString("\n\n")
		} else {
			b.WriteString("\n")
		}
		b.WriteString(markdownSheetTable(listOfObjects(workbook["sheets"])))
		b.WriteString(renderWarningsAndHintsMarkdown(env))
		return b.String()
	case "sheets":
		return renderInspectTargetSessionMarkdown(env) + renderInspectTargetInfoMarkdown(payload) + markdownSheetTable(listOfObjects(payload["sheets"])) + renderWarningsAndHintsMarkdown(env)
	case "range", "used-range":
		snapshot := objectMap(payload["range"])
		if len(snapshot) == 0 {
			return ""
		}
		var b strings.Builder
		b.WriteString(renderInspectTargetSessionMarkdown(env))
		if info := renderInspectTargetInfoMarkdown(payload); info != "" {
			b.WriteString(info)
		}
		if sheet := stringValue(snapshot, "sheet"); sheet != "" {
			b.WriteString("Sheet: ")
			b.WriteString(sheet)
			b.WriteString("\n")
		}
		if value := stringValue(snapshot, "range"); value != "" {
			b.WriteString("Range: ")
			b.WriteString(value)
			b.WriteString("\n")
		}
		if value := stringValue(snapshot, "used_range"); value != "" {
			b.WriteString("Used range: ")
			b.WriteString(value)
			b.WriteString("\n")
		}
		if value := stringValue(snapshot, "returned_range"); value != "" {
			b.WriteString("Returned range: ")
			b.WriteString(value)
			b.WriteString("\n")
		}
		if boolValue(snapshot, "style_included") {
			b.WriteString("Style: included\n")
		}
		for _, warning := range stringList(snapshot["warnings"]) {
			b.WriteString("\n> ")
			b.WriteString(warning)
			b.WriteString("\n")
		}
		values := matrixStrings(snapshot["values"])
		if len(values) == 0 {
			b.WriteString("\n_No values_\n")
			b.WriteString(renderWarningsAndHintsMarkdown(env))
			return b.String()
		}
		b.WriteString("\n")
		b.WriteString(markdownMatrixTable(values))
		b.WriteString(renderWarningsAndHintsMarkdown(env))
		return b.String()
	case "cell":
		cell := objectMap(payload["cell"])
		if len(cell) == 0 {
			return ""
		}
		prefix := renderInspectTargetSessionMarkdown(env) + renderInspectTargetInfoMarkdown(payload)
		rows := [][]string{
			{"Sheet", stringValue(cell, "sheet")},
			{"Cell", stringValue(cell, "address")},
			{"Value", emptyDash(stringValue(cell, "value"))},
		}
		return prefix + markdownTable([]string{"Field", "Value"}, rows) + renderWarningsAndHintsMarkdown(env)
	case "form":
		var b strings.Builder
		b.WriteString(renderInspectTargetSessionMarkdown(env))
		if info := renderInspectTargetInfoMarkdown(payload); info != "" {
			b.WriteString(info)
		}
		if form := objectMap(payload["form"]); len(form) > 0 {
			b.WriteString(markdownInspectFormSnapshot(form, ""))
			b.WriteString(renderWarningsAndHintsMarkdown(env))
			return b.String()
		}
		forms := objectMap(payload["forms"])
		for _, basis := range []string{"runtime", "designer"} {
			snapshot := objectMap(forms[basis])
			if len(snapshot) == 0 {
				continue
			}
			b.WriteString(markdownInspectFormSnapshot(snapshot, basis))
		}
		b.WriteString(renderWarningsAndHintsMarkdown(env))
		return b.String()
	case "calls":
		return renderInspectCallsMarkdown(env, payload)
	case "symbols":
		return renderInspectSymbolsMarkdown(env, payload)
	default:
		return ""
	}
}

func (r renderer) renderInspectSymbols(env Envelope, payload map[string]any) string {
	files := listOfObjects(payload["files"])
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.renderInspectTargetSession(env))
	if root := stringValue(payload, "root"); root != "" {
		b.WriteString(kv("Source", root))
	}
	summary := objectMap(payload["summary"])
	if len(summary) > 0 {
		b.WriteString(kv("Files", fmt.Sprintf("%d", intNumber(summary, "files"))))
		b.WriteString(kv("Symbols", fmt.Sprintf("%d", intNumber(summary, "symbols"))))
	}
	if len(files) == 0 {
		b.WriteString("No symbols found.\n")
		b.WriteString(r.renderWarningsAndHints(env))
		return b.String()
	}
	for _, file := range files {
		path := stringValue(file, "path")
		if path == "" {
			path = "<unknown>"
		}
		b.WriteString(path)
		b.WriteString("\n")
		moduleName := stringValue(file, "moduleName")
		if moduleName == "" {
			moduleName = strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
		}
		moduleKind := stringValue(file, "moduleKind")
		if moduleKind == "" {
			moduleKind = "module"
		}
		fmt.Fprintf(&b, "  %s %s\n", inspectModuleKindLabel(moduleKind), moduleName)
		parse := objectMap(file["parse"])
		if boolValue(parse, "hasError") || boolValue(parse, "hasMissing") {
			recovery := []string{}
			if boolValue(parse, "hasError") {
				recovery = append(recovery, "ERROR")
			}
			if boolValue(parse, "hasMissing") {
				recovery = append(recovery, "MISSING")
			}
			fmt.Fprintf(&b, "  Parse recovery: %s\n", strings.Join(recovery, ", "))
		}
		for _, symbol := range listOfObjects(file["symbols"]) {
			if stringValue(symbol, "kind") == "module" {
				continue
			}
			line := inspectSymbolLine(symbol)
			if line == "" {
				continue
			}
			b.WriteString("  ")
			b.WriteString(line)
			b.WriteString("\n")
		}
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderInspectCalls(env Envelope, payload map[string]any) string {
	calls := listOfObjects(payload["calls"])
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.renderInspectTargetSession(env))
	if root := stringValue(payload, "root"); root != "" {
		b.WriteString(kv("Source", root))
	}
	summary := objectMap(payload["summary"])
	if len(summary) > 0 {
		b.WriteString(kv("Files", fmt.Sprintf("%d", intNumber(summary, "files"))))
		b.WriteString(kv("Calls", fmt.Sprintf("%d", intNumber(summary, "calls"))))
	}
	if len(calls) == 0 {
		b.WriteString("No calls found.\n")
		b.WriteString(r.renderWarningsAndHints(env))
		return b.String()
	}
	for _, fileGroup := range groupInspectCalls(calls) {
		b.WriteString(fileGroup.file)
		b.WriteString("\n")
		for _, callerGroup := range fileGroup.callers {
			b.WriteString(callerGroup.caller)
			b.WriteString("\n")
			for _, call := range callerGroup.calls {
				callee := objectMap(call["callee"])
				name := stringValue(callee, "text")
				if name == "" {
					name = "<unknown>"
				}
				fmt.Fprintf(&b, "  -> %-28s %s:%d\n", name, stringValue(call, "file"), intNumber(objectMap(call["range"]), "startLine"))
			}
		}
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func renderInspectCallsMarkdown(env Envelope, payload map[string]any) string {
	calls := listOfObjects(payload["calls"])
	var b strings.Builder
	b.WriteString(renderInspectTargetSessionMarkdown(env))
	if root := stringValue(payload, "root"); root != "" {
		b.WriteString("Source: ")
		b.WriteString(root)
		b.WriteString("\n")
	}
	summary := objectMap(payload["summary"])
	if len(summary) > 0 {
		fmt.Fprintf(&b, "Files: %d\nCalls: %d\n\n", intNumber(summary, "files"), intNumber(summary, "calls"))
	}
	if len(calls) == 0 {
		b.WriteString("_No calls found._\n")
		b.WriteString(renderWarningsAndHintsMarkdown(env))
		return b.String()
	}
	for _, fileGroup := range groupInspectCalls(calls) {
		fmt.Fprintf(&b, "### `%s`\n\n", fileGroup.file)
		for _, callerGroup := range fileGroup.callers {
			fmt.Fprintf(&b, "#### `%s`\n\n", callerGroup.caller)
			for _, call := range callerGroup.calls {
				callee := objectMap(call["callee"])
				name := stringValue(callee, "text")
				if name == "" {
					name = "<unknown>"
				}
				fmt.Fprintf(&b, "- `%s` at `%s:%d`\n", name, stringValue(call, "file"), intNumber(objectMap(call["range"]), "startLine"))
			}
			b.WriteString("\n")
		}
	}
	b.WriteString(renderWarningsAndHintsMarkdown(env))
	return b.String()
}

type inspectCallFileGroup struct {
	file    string
	callers []inspectCallCallerGroup
}

type inspectCallCallerGroup struct {
	caller string
	calls  []map[string]any
}

func groupInspectCalls(calls []map[string]any) []inspectCallFileGroup {
	fileIndex := map[string]int{}
	result := []inspectCallFileGroup{}
	for _, call := range calls {
		file := stringValue(call, "file")
		if file == "" {
			file = "<unknown>"
		}
		fi, ok := fileIndex[file]
		if !ok {
			fi = len(result)
			fileIndex[file] = fi
			result = append(result, inspectCallFileGroup{file: file})
		}
		caller := inspectCallCallerLabel(call)
		ci := -1
		for i, group := range result[fi].callers {
			if group.caller == caller {
				ci = i
				break
			}
		}
		if ci < 0 {
			ci = len(result[fi].callers)
			result[fi].callers = append(result[fi].callers, inspectCallCallerGroup{caller: caller})
		}
		result[fi].callers[ci].calls = append(result[fi].callers[ci].calls, call)
	}
	return result
}

func inspectCallCallerLabel(call map[string]any) string {
	caller := objectMap(call["caller"])
	if qualified := stringValue(caller, "qualifiedName"); qualified != "" {
		return qualified
	}
	if name := stringValue(caller, "name"); name != "" {
		return name
	}
	if module := stringValue(call, "module"); module != "" {
		return module
	}
	return "<module>"
}

func renderInspectSymbolsMarkdown(env Envelope, payload map[string]any) string {
	files := listOfObjects(payload["files"])
	var b strings.Builder
	b.WriteString(renderInspectTargetSessionMarkdown(env))
	if root := stringValue(payload, "root"); root != "" {
		b.WriteString("Source: ")
		b.WriteString(root)
		b.WriteString("\n")
	}
	summary := objectMap(payload["summary"])
	if len(summary) > 0 {
		fmt.Fprintf(&b, "Files: %d\nSymbols: %d\n\n", intNumber(summary, "files"), intNumber(summary, "symbols"))
	}
	if len(files) == 0 {
		b.WriteString("_No symbols found._\n")
		b.WriteString(renderWarningsAndHintsMarkdown(env))
		return b.String()
	}
	for _, file := range files {
		path := stringValue(file, "path")
		if path == "" {
			path = "<unknown>"
		}
		fmt.Fprintf(&b, "### `%s`\n\n", path)
		moduleName := stringValue(file, "moduleName")
		if moduleName == "" {
			moduleName = strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
		}
		moduleKind := stringValue(file, "moduleKind")
		if moduleKind == "" {
			moduleKind = "module"
		}
		fmt.Fprintf(&b, "- %s %s\n", inspectModuleKindLabel(moduleKind), moduleName)
		parse := objectMap(file["parse"])
		if boolValue(parse, "hasError") || boolValue(parse, "hasMissing") {
			recovery := []string{}
			if boolValue(parse, "hasError") {
				recovery = append(recovery, "ERROR")
			}
			if boolValue(parse, "hasMissing") {
				recovery = append(recovery, "MISSING")
			}
			fmt.Fprintf(&b, "- Parse recovery: %s\n", strings.Join(recovery, ", "))
		}
		for _, symbol := range listOfObjects(file["symbols"]) {
			if stringValue(symbol, "kind") == "module" {
				continue
			}
			if line := inspectSymbolLine(symbol); line != "" {
				fmt.Fprintf(&b, "- `%s`\n", line)
			}
		}
		b.WriteString("\n")
	}
	b.WriteString(renderWarningsAndHintsMarkdown(env))
	return b.String()
}

func inspectSymbolLine(symbol map[string]any) string {
	if signature := stringValue(symbol, "signature"); signature != "" {
		return signature
	}
	kind := strings.ReplaceAll(stringValue(symbol, "kind"), "_", " ")
	name := stringValue(symbol, "name")
	if kind == "" {
		return name
	}
	if name == "" {
		return kind
	}
	return titleCase(kind) + " " + name
}

func titleCase(value string) string {
	value = strings.TrimSpace(value)
	if value == "" {
		return ""
	}
	parts := strings.Fields(strings.ReplaceAll(value, "_", " "))
	for i, part := range parts {
		lower := strings.ToLower(part)
		parts[i] = strings.ToUpper(lower[:1]) + lower[1:]
	}
	return strings.Join(parts, " ")
}

func inspectModuleKindLabel(kind string) string {
	if strings.EqualFold(kind, "standard") {
		return "Module"
	}
	return titleCase(kind)
}

func renderInspectFormSnapshot(snapshot map[string]any, heading string) string {
	var b strings.Builder
	label := stringValue(snapshot, "basis")
	if heading != "" {
		label = heading
	}
	if label != "" {
		b.WriteString(kv("Basis", label))
	}
	if name := stringValue(snapshot, "name"); name != "" {
		b.WriteString(kv("Form", name))
	}
	if caption := stringValue(snapshot, "caption"); caption != "" {
		b.WriteString(kv("Caption", caption))
	}
	if width, ok := numberValue(snapshot, "width"); ok {
		if height, okHeight := numberValue(snapshot, "height"); okHeight {
			b.WriteString(kv("Size", fmt.Sprintf("%.0f x %.0f", width, height)))
		}
	}
	if coord := stringValue(snapshot, "coordinate_system"); coord != "" {
		b.WriteString(kv("Coordinates", coord))
	}
	controls := listOfObjects(snapshot["controls"])
	b.WriteString(kv("Controls", fmt.Sprintf("%d", len(controls))))
	for _, control := range controls {
		renderInspectControlLine(&b, control, 0)
	}
	return b.String()
}

func renderInspectControlLine(b *strings.Builder, control map[string]any, depth int) {
	indent := strings.Repeat("  ", depth)
	name := stringValue(control, "name")
	kind := stringValue(control, "type")
	summary := inspectControlSummary(control)
	if name == "" {
		name = "<unnamed>"
	}
	line := fmt.Sprintf("%s- %s [%s]", indent, name, kind)
	if summary != "" {
		line += " " + summary
	}
	b.WriteString(line)
	b.WriteString("\n")
	for _, child := range listOfObjects(control["controls"]) {
		renderInspectControlLine(b, child, depth+1)
	}
}

func inspectControlSummary(control map[string]any) string {
	parts := make([]string, 0, 4)
	if caption := stringValue(control, "caption"); caption != "" {
		parts = append(parts, "caption="+caption)
	}
	if value := stringValue(control, "value"); value != "" {
		parts = append(parts, "value="+value)
	}
	if text := stringValue(control, "text"); text != "" && text != stringValue(control, "value") {
		parts = append(parts, "text="+text)
	}
	if left, ok := numberValue(control, "left"); ok {
		if top, okTop := numberValue(control, "top"); okTop {
			parts = append(parts, fmt.Sprintf("@ %.0f,%.0f", left, top))
		}
	}
	return strings.Join(parts, " | ")
}

func markdownInspectFormSnapshot(snapshot map[string]any, heading string) string {
	var b strings.Builder
	label := stringValue(snapshot, "basis")
	if heading != "" {
		label = heading
	}
	if label != "" {
		b.WriteString("Basis: ")
		b.WriteString(label)
		b.WriteString("\n")
	}
	rows := [][]string{
		{"Form", stringValue(snapshot, "name")},
		{"Caption", stringValue(snapshot, "caption")},
		{"Coordinates", stringValue(snapshot, "coordinate_system")},
		{"Controls", fmt.Sprintf("%d", len(listOfObjects(snapshot["controls"])))},
	}
	if width, ok := numberValue(snapshot, "width"); ok {
		if height, okHeight := numberValue(snapshot, "height"); okHeight {
			rows = append(rows, []string{"Size", fmt.Sprintf("%.0f x %.0f", width, height)})
		}
	}
	b.WriteString(markdownTable([]string{"Field", "Value"}, rows))
	controls := flattenInspectControls(listOfObjects(snapshot["controls"]), 0)
	if len(controls) > 0 {
		b.WriteString("\n")
		b.WriteString(markdownTable([]string{"Control", "Type", "Summary"}, controls))
	}
	b.WriteString("\n")
	return b.String()
}

func flattenInspectControls(controls []map[string]any, depth int) [][]string {
	rows := make([][]string, 0, len(controls))
	for _, control := range controls {
		name := stringValue(control, "name")
		if name == "" {
			name = "<unnamed>"
		}
		rows = append(rows, []string{
			strings.Repeat("  ", depth) + name,
			stringValue(control, "type"),
			inspectControlSummary(control),
		})
		rows = append(rows, flattenInspectControls(listOfObjects(control["controls"]), depth+1)...)
	}
	return rows
}

func renderInspectTargetInfo(payload map[string]any) string {
	info := objectMap(payload["target_info"])
	if len(info) == 0 {
		return ""
	}
	var b strings.Builder
	if kind := stringValue(info, "kind"); kind != "" {
		label := kind
		switch kind {
		case "file":
			label = "saved workbook file"
		case "live_session":
			label = "live session workbook"
		}
		b.WriteString(kv("Snapshot", label))
	}
	if path := stringValue(info, "path"); path != "" {
		b.WriteString(kv("Path", path))
	}
	if note := stringValue(info, "note"); note != "" {
		b.WriteString(kv("Note", note))
	}
	return b.String()
}

func renderInspectTargetInfoMarkdown(payload map[string]any) string {
	info := objectMap(payload["target_info"])
	if len(info) == 0 {
		return ""
	}
	var b strings.Builder
	if kind := stringValue(info, "kind"); kind != "" {
		label := kind
		switch kind {
		case "file":
			label = "saved workbook file"
		case "live_session":
			label = "live session workbook"
		}
		b.WriteString("Snapshot: ")
		b.WriteString(label)
		b.WriteString("\n")
	}
	if path := stringValue(info, "path"); path != "" {
		b.WriteString("Path: ")
		b.WriteString(path)
		b.WriteString("\n")
	}
	if note := stringValue(info, "note"); note != "" {
		b.WriteString("Note: ")
		b.WriteString(note)
		b.WriteString("\n\n")
	}
	return b.String()
}

func (r renderer) renderCreated(env Envelope) string {
	var b strings.Builder
	b.WriteString("\n")
	b.WriteString(r.renderLogs(env))
	if workbook := objectMap(env.Workbook); len(workbook) > 0 {
		for _, key := range sortedKeys(workbook) {
			if value := stringValue(workbook, key); value != "" {
				b.WriteString(kv(labelFromKey(key), value))
			}
		}
	}
	b.WriteString(r.renderWarningsAndHints(env))
	return b.String()
}

func (r renderer) renderSession(env Envelope) string {
	session := objectMap(env.Session)
	workbook := objectMap(env.Workbook)
	coordination := objectMap(env.Coordination)
	if len(session) == 0 && len(workbook) == 0 && len(coordination) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if running, ok := boolValueOK(session, "running"); ok {
		b.WriteString(kv("Running", fmt.Sprintf("%t", running)))
	}
	if open, ok := boolValueOK(session, "workbook_open"); ok {
		b.WriteString(kv("Workbook open", fmt.Sprintf("%t", open)))
	}
	if busy, ok := boolValueOK(coordination, "busy"); ok {
		value := "idle"
		if busy {
			value = "busy"
		}
		b.WriteString(kv("Coordination", value))
		if busy {
			owner := make([]string, 0, 4)
			if command := stringValue(coordination, "command"); command != "" {
				owner = append(owner, command)
			}
			if kind := stringValue(coordination, "operation_kind"); kind != "" {
				owner = append(owner, "kind "+kind)
			}
			if pid, ok := numberValue(coordination, "pid"); ok {
				owner = append(owner, fmt.Sprintf("PID %d", int(pid)))
			}
			if started := stringValue(coordination, "started_at"); started != "" {
				owner = append(owner, "since "+started)
			}
			if len(owner) > 0 {
				b.WriteString(kv("Coordination owner", strings.Join(owner, ", ")))
			}
		}
	}
	if required, ok := boolValueOK(coordination, "recovery_required"); ok && required {
		b.WriteString(kv("Recovery", r.style("REQUIRED", "196", true)))
		if recovery := objectMap(coordination["recovery"]); len(recovery) > 0 {
			if reason := stringValue(recovery, "reason"); reason != "" {
				b.WriteString(kv("Recovery reason", reason))
			}
			if operation := stringValue(recovery, "operation"); operation != "" {
				b.WriteString(kv("Previous operation", operation))
			}
			if pid, ok := numberValue(recovery, "excel_pid"); ok {
				b.WriteString(kv("Affected Excel PID", fmt.Sprintf("%d", int(pid))))
			}
		}
	}
	if source := stringValue(session, "source_of_truth"); source != "" {
		b.WriteString(kv("Source of truth", source))
	}
	if known, ok := boolValueOK(session, "userforms_known"); ok && !known {
		b.WriteString(kv("UserForms", "unknown"))
	} else if present, ok := boolValueOK(session, "userforms_present"); ok {
		value := "false"
		if present {
			value = "true"
			if count, ok := numberValue(session, "userform_count"); ok {
				value = fmt.Sprintf("true (%d)", int(count))
			}
		}
		b.WriteString(kv("UserForms", value))
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		b.WriteString(kv("Save", save))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderSave(env Envelope) string {
	workbook := objectMap(env.Workbook)
	if len(workbook) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if path := stringValue(workbook, "path"); path != "" {
		b.WriteString(kv("Workbook", path))
	}
	if sessionSummary := summarizeSessionUsage(workbook); sessionSummary != "" {
		b.WriteString(kv("Session", sessionSummary))
	}
	if saved, ok := boolValueOK(workbook, "saved"); ok && saved {
		b.WriteString(kv("Result", "saved live session workbook to disk"))
	}
	if save := summarizeSaveRequirement(workbook); save != "" {
		b.WriteString(kv("Save", save))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderStatus(env Envelope) string {
	project := objectMap(env.Project)
	session := objectMap(env.Session)
	state := objectMap(env.State)
	coordination := objectMap(env.Coordination)
	if len(project) == 0 && len(session) == 0 && len(state) == 0 && len(coordination) == 0 {
		return r.renderLogs(env)
	}
	var b strings.Builder
	if len(project) > 0 {
		b.WriteString(r.section("Project"))
		b.WriteString(r.kvRows(
			kvRow{"Root", stringValue(project, "root")},
			kvRow{"Workbook", stringValue(project, "workbook_path")},
		))
		srcPaths := stringList(project["src_paths"])
		for _, srcPath := range srcPaths {
			b.WriteString(r.kvRows(kvRow{"Source", srcPath}))
		}
	}
	if len(session) > 0 {
		b.WriteString(r.section("Session"))
		if active, ok := boolValueOK(session, "active"); ok {
			dirty, dirtyKnown := boolValueOK(session, "dirty")
			b.WriteString(r.kvRows(kvRow{"Status", sessionSummary(active, dirty, dirtyKnown)}))
		}
		if dirty, ok := boolValueOK(session, "dirty"); ok && dirty {
			b.WriteString(r.kvRows(kvRow{"Dirty", r.style("true", "214", true)}))
		}
	}
	if len(state) > 0 {
		b.WriteString(r.section("State"))
		if srcNewer, ok := boolValueOK(state, "src_newer_than_workbook"); ok {
			b.WriteString(r.kvRows(kvRow{"Source newer", fmt.Sprintf("%t", srcNewer)}))
		}
		if liveNewer, ok := boolValueOK(state, "live_session_newer_than_disk"); ok {
			value := fmt.Sprintf("%t", liveNewer)
			if liveNewer {
				value = r.style(value, "214", true)
			}
			b.WriteString(r.kvRows(kvRow{"Live newer", value}))
		}
		if saved, ok := boolValueOK(state, "workbook_saved"); ok {
			b.WriteString(r.kvRows(kvRow{"Workbook saved", fmt.Sprintf("%t", saved)}))
		}
		if sourceOfTruth := stringValue(state, "source_of_truth"); sourceOfTruth != "" {
			b.WriteString(r.kvRows(kvRow{"Source of truth", sourceOfTruth}))
		}
		if mtime := stringValue(state, "workbook_last_modified_at"); mtime != "" {
			b.WriteString(r.kvRows(kvRow{"Workbook mtime", mtime}))
		}
		if mtime := stringValue(state, "latest_source_modified_at"); mtime != "" {
			b.WriteString(r.kvRows(kvRow{"Source mtime", mtime}))
		}
		if mtime := stringValue(state, "push_state_last_modified_at"); mtime != "" {
			b.WriteString(r.kvRows(kvRow{"Push state mtime", mtime}))
		}
	}
	if len(coordination) > 0 {
		b.WriteString(r.section("Coordination"))
		if busy, ok := boolValueOK(coordination, "busy"); ok {
			b.WriteString(r.kvRows(kvRow{"Busy", fmt.Sprintf("%t", busy)}))
		}
		if required, ok := boolValueOK(coordination, "recovery_required"); ok {
			value := fmt.Sprintf("%t", required)
			if required {
				value = r.style("REQUIRED", "196", true)
			}
			b.WriteString(r.kvRows(kvRow{"Recovery", value}))
		}
		if recovery := objectMap(coordination["recovery"]); len(recovery) > 0 {
			if reason := stringValue(recovery, "reason"); reason != "" {
				b.WriteString(r.kvRows(kvRow{"Reason", reason}))
			}
			if operation := stringValue(recovery, "operation"); operation != "" {
				b.WriteString(r.kvRows(kvRow{"Previous operation", operation}))
			}
		}
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func (r renderer) renderRecovery(env Envelope) string {
	recovery := objectMap(env.Recovery)
	if len(recovery) == 0 {
		return r.renderLogs(env) + r.renderWarningsAndHints(env)
	}
	var b strings.Builder
	b.WriteString("\n")
	if required, ok := boolValueOK(recovery, "required"); ok {
		b.WriteString(kv("Recovery required", fmt.Sprintf("%t", required)))
	}
	if cleared, ok := boolValueOK(recovery, "cleared"); ok {
		b.WriteString(kv("Marker cleared", fmt.Sprintf("%t", cleared)))
	}
	if forced, ok := boolValueOK(recovery, "forced"); ok {
		b.WriteString(kv("Force cleared", fmt.Sprintf("%t", forced)))
	}
	if workbook := stringValue(recovery, "workbook"); workbook != "" {
		b.WriteString(kv("Workbook", workbook))
	}
	b.WriteString(r.renderWarningsAndHints(env))
	b.WriteString(r.renderLogs(env))
	return b.String()
}

func sessionSummary(active, dirty, dirtyKnown bool) string {
	if !active {
		return "inactive"
	}
	if !dirtyKnown {
		return "active"
	}
	if dirty {
		return "active, dirty"
	}
	return "active, clean"
}

func (r renderer) renderLogs(env Envelope) string {
	return r.renderLogsSkipping(env, nil)
}

func (r renderer) renderLogsSkipping(env Envelope, skip map[string]bool) string {
	if len(env.Logs) == 0 {
		return ""
	}
	var b strings.Builder
	for _, line := range env.Logs {
		if skip[line] {
			continue
		}
		if strings.HasPrefix(line, "diff ") ||
			strings.HasPrefix(line, "+++ b/") ||
			strings.HasPrefix(line, "--- a/") ||
			strings.HasPrefix(line, "@@ ") ||
			strings.HasPrefix(line, "+") ||
			strings.HasPrefix(line, "-") ||
			strings.HasPrefix(line, " ") {
			b.WriteString(line)
		} else {
			b.WriteString("- ")
			b.WriteString(line)
		}
		b.WriteString("\n")
	}
	return b.String()
}

func (r renderer) renderTargetSession(env Envelope) string {
	target := objectMap(env.Target)
	session := objectMap(env.Session)
	if len(target) == 0 && len(session) == 0 {
		return ""
	}
	var b strings.Builder
	if len(target) > 0 {
		b.WriteString(kv("Target", summarizeTarget(target)))
	}
	if len(session) > 0 {
		b.WriteString(kv("Session state", summarizeSessionState(session)))
	}
	if note := summarizeStateNote(target, session, listOfObjects(env.Warnings)); note != "" {
		b.WriteString(kv("State note", note))
	}
	return b.String()
}

func (r renderer) renderInspectTargetSession(env Envelope) string {
	text := r.renderTargetSession(env)
	if text == "" {
		return ""
	}
	return text
}

func (r renderer) renderWarningsAndHints(env Envelope) string {
	warnings := listOfObjects(env.Warnings)
	hints := listOfObjects(env.Hints)
	if len(warnings) == 0 && len(hints) == 0 {
		return ""
	}
	var b strings.Builder
	if len(warnings) > 0 {
		b.WriteString(r.section("Warnings"))
		for _, warning := range warnings {
			b.WriteString(r.statusBadge("warning"))
			b.WriteString(" ")
			if code := stringValue(warning, "code"); code != "" {
				b.WriteString("[")
				b.WriteString(code)
				b.WriteString("] ")
			}
			b.WriteString(stringValue(warning, "message"))
			b.WriteString("\n")
		}
	}
	if len(hints) > 0 {
		b.WriteString(r.section("Hints"))
		for _, hint := range hints {
			b.WriteString(r.statusBadge("hint"))
			b.WriteString(" ")
			if code := stringValue(hint, "code"); code != "" {
				b.WriteString("[")
				b.WriteString(code)
				b.WriteString("] ")
			}
			b.WriteString(stringValue(hint, "message"))
			b.WriteString("\n")
		}
	}
	return b.String()
}

func renderInspectTargetSessionMarkdown(env Envelope) string {
	target := objectMap(env.Target)
	session := objectMap(env.Session)
	if len(target) == 0 && len(session) == 0 {
		return ""
	}
	var b strings.Builder
	if len(target) > 0 {
		b.WriteString("Target: ")
		b.WriteString(summarizeTarget(target))
		b.WriteString("\n")
	}
	if len(session) > 0 {
		b.WriteString("Session state: ")
		b.WriteString(summarizeSessionState(session))
		b.WriteString("\n")
	}
	if note := summarizeStateNote(target, session, listOfObjects(env.Warnings)); note != "" {
		b.WriteString("State note: ")
		b.WriteString(note)
		b.WriteString("\n")
	}
	if b.Len() > 0 {
		b.WriteString("\n")
	}
	return b.String()
}

func renderWarningsAndHintsMarkdown(env Envelope) string {
	warnings := listOfObjects(env.Warnings)
	hints := listOfObjects(env.Hints)
	if len(warnings) == 0 && len(hints) == 0 {
		return ""
	}
	var b strings.Builder
	if len(warnings) > 0 {
		for _, warning := range warnings {
			b.WriteString("\n> Warning")
			if code := stringValue(warning, "code"); code != "" {
				b.WriteString(" [")
				b.WriteString(code)
				b.WriteString("]")
			}
			b.WriteString(": ")
			b.WriteString(stringValue(warning, "message"))
			b.WriteString("\n")
		}
	}
	if len(hints) > 0 {
		for _, hint := range hints {
			b.WriteString("\n> Hint")
			if code := stringValue(hint, "code"); code != "" {
				b.WriteString(" [")
				b.WriteString(code)
				b.WriteString("]")
			}
			b.WriteString(": ")
			b.WriteString(stringValue(hint, "message"))
			b.WriteString("\n")
		}
	}
	return b.String()
}

func (r renderer) renderBridge(env Envelope) string {
	bridge := objectMap(env.Bridge)
	if len(bridge) == 0 {
		return ""
	}
	summary := stringValue(bridge, "host")
	details := make([]string, 0, 2)
	if summary == "" {
		summary = stringValue(bridge, "name")
	}
	if edition := stringValue(bridge, "edition"); edition != "" {
		details = append(details, edition)
	}
	if version := stringValue(bridge, "version"); version != "" {
		details = append(details, version)
	}
	if runtime := stringValue(bridge, "runtime"); runtime != "" {
		details = append(details, runtime)
	}
	if arch := stringValue(bridge, "architecture"); arch != "" {
		details = append(details, arch)
	}
	if summary == "" && len(details) == 0 {
		return ""
	}
	if len(details) > 0 {
		if summary != "" {
			summary += " (" + strings.Join(details, " ") + ")"
		} else {
			summary = strings.Join(details, " ")
		}
	}
	return kv("Bridge", summary)
}

func summarizeRunWorkbookResult(workbook map[string]any) string {
	if len(workbook) == 0 {
		return ""
	}
	if saveAs := stringValue(workbook, "save_as"); saveAs != "" {
		return "copied to " + saveAs
	}
	saved, ok := boolValueOK(workbook, "saved")
	if !ok {
		return ""
	}
	session := boolValue(workbook, "session")
	if saved {
		if session {
			return "saved live session workbook to disk"
		}
		return "saved in place"
	}
	return "left unchanged on disk"
}

func summarizeWorkbookSourceResult(command string, workbook, source map[string]any) string {
	if len(workbook) == 0 {
		return ""
	}
	session := boolValue(workbook, "session")
	if save := summarizeSaveRequirement(workbook); save != "" {
		return save
	}
	saved, savedKnown := boolValueOK(workbook, "saved")
	switch command {
	case "push":
		changedOnly, _ := boolValueOK(source, "changed_only")
		changed, changedKnown := boolValueOK(source, "changed")
		if changedOnly && changedKnown && !changed {
			return "skipped workbook import; source unchanged"
		}
		if savedKnown && saved {
			if session {
				return "saved live session workbook to disk"
			}
			return "saved workbook in place"
		}
	case "pull":
		if session {
			return "exported from live session workbook"
		}
	case "attach":
		return "inspected the active workbook"
	}
	return ""
}

func summarizeExportImageTarget(target map[string]any) string {
	switch stringValue(target, "kind") {
	case "live_session":
		return "live session workbook"
	case "file":
		return "saved workbook file"
	default:
		return ""
	}
}

func summarizeEditSelector(edit map[string]any) string {
	if len(edit) == 0 {
		return ""
	}
	sheet := stringValue(edit, "sheet")
	for _, key := range []string{"cell", "range", "rows", "columns"} {
		if selector := stringValue(edit, key); selector != "" {
			if sheet != "" {
				return sheet + "!" + selector
			}
			return selector
		}
	}
	return sheet
}

func summarizeEditMutation(edit map[string]any) string {
	if stringValue(edit, "kind") == "sheet" {
		if created, ok := boolValueOK(edit, "created"); ok {
			if created {
				parts := []string{"worksheet created"}
				if before := stringValue(edit, "before"); before != "" {
					parts = append(parts, "before="+before)
				}
				if after := stringValue(edit, "after"); after != "" {
					parts = append(parts, "after="+after)
				}
				return strings.Join(parts, ", ")
			}
			return "worksheet already exists"
		}
	}
	mutation := objectMap(edit["mutation"])
	if len(mutation) == 0 {
		return ""
	}
	if worksheet := objectMap(mutation["worksheet"]); len(worksheet) > 0 {
		if boolValue(worksheet, "created") {
			if name := stringValue(worksheet, "name"); name != "" {
				return "worksheet created -> " + name
			}
			return "worksheet created"
		}
	}
	if formula := objectMap(mutation["formula"]); len(formula) > 0 {
		parts := []string{"formula"}
		if mode := stringValue(formula, "formula_mode"); mode != "" {
			parts = append(parts, "mode="+strings.ToUpper(mode))
		}
		if cells, ok := numberValue(formula, "cells_updated"); ok {
			parts = append(parts, fmt.Sprintf("cells=%d", int(cells)))
		}
		if calculated, ok := boolValueOK(formula, "calculated"); ok {
			parts = append(parts, "calculated="+yesNo(calculated))
		}
		after := stringValue(formula, "after")
		if after == "" {
			after = stringValue(formula, "formula")
		}
		return strings.Join(parts, ", ") + " -> " + after
	}
	if value := objectMap(mutation["value"]); len(value) > 0 {
		return "value -> " + stringValue(value, "after")
	}
	if style := objectMap(mutation["style"]); len(style) > 0 {
		if fill := objectMap(style["fill"]); len(fill) > 0 {
			return "fill -> " + stringValue(fill, "after")
		}
		if clear := stringValue(style, "cleared"); clear != "" {
			return "clear " + clear
		}
	}
	if clear := objectMap(mutation["clear"]); len(clear) > 0 {
		if mode := stringValue(clear, "mode"); mode != "" {
			return "clear " + mode
		}
	}
	if rowHeight := objectMap(mutation["row_height"]); len(rowHeight) > 0 {
		return "row height -> " + stringValue(rowHeight, "after")
	}
	if columnWidth := objectMap(mutation["column_width"]); len(columnWidth) > 0 {
		return "column width -> " + stringValue(columnWidth, "after")
	}
	return ""
}

func summarizeEditEvents(edit map[string]any) string {
	events := objectMap(edit["events"])
	if len(events) == 0 {
		return ""
	}
	parts := []string{}
	if mode := stringValue(events, "mode"); mode != "" {
		parts = append(parts, "mode="+mode)
	}
	if before, ok := boolValueOK(events, "enable_events_before"); ok {
		parts = append(parts, "before="+yesNo(before))
	}
	if after, ok := boolValueOK(events, "enable_events_after"); ok {
		parts = append(parts, "after="+yesNo(after))
	}
	if restored, ok := boolValueOK(events, "restored"); ok {
		parts = append(parts, "restored="+yesNo(restored))
	}
	return strings.Join(parts, ", ")
}

func summarizeSessionUsage(workbook map[string]any) string {
	if len(workbook) == 0 || !boolValue(workbook, "session") {
		return ""
	}
	switch stringValue(workbook, "session_mode") {
	case "explicit":
		return "explicit xlflow session workbook"
	case "auto":
		return "auto-reused matching xlflow session workbook"
	case "managed":
		return "managed xlflow session workbook"
	default:
		return "xlflow session workbook"
	}
}

func summarizeTarget(target map[string]any) string {
	if len(target) == 0 {
		return ""
	}
	kind := stringValue(target, "kind")
	description := stringValue(target, "description")
	path := stringValue(target, "path")
	if description == "" {
		switch kind {
		case "source":
			description = "source files"
		case "file":
			description = "saved file"
		case "live_session":
			description = "live session"
		}
	}
	if path != "" {
		if description != "" {
			return description + " (" + path + ")"
		}
		return path
	}
	return description
}

func summarizeSessionState(session map[string]any) string {
	if len(session) == 0 {
		return ""
	}
	parts := make([]string, 0, 4)
	if active, ok := boolValueOK(session, "active"); ok {
		if active {
			parts = append(parts, "active")
		} else {
			parts = append(parts, "inactive")
		}
	}
	if dirty, ok := boolValueOK(session, "dirty"); ok && dirty {
		parts = append(parts, "dirty")
	}
	if saveRequired, ok := boolValueOK(session, "live_newer_than_disk"); ok && saveRequired {
		parts = append(parts, "SAVE REQUIRED")
		parts = append(parts, "live workbook is newer than disk")
	} else if saveRequired, ok := boolValueOK(session, "save_required"); ok && saveRequired {
		parts = append(parts, "SAVE REQUIRED")
		parts = append(parts, "live workbook is newer than disk")
	}
	if len(parts) == 0 {
		return ""
	}
	return strings.Join(parts, ", ")
}

func summarizeSaveRequirement(workbook map[string]any) string {
	if len(workbook) == 0 || !boolValue(workbook, "needs_save") {
		return ""
	}
	return "SAVE REQUIRED: live workbook is newer than disk; run xlflow save before session stop"
}

func summarizeStateNote(target, session map[string]any, warnings []map[string]any) string {
	if len(session) == 0 && len(target) == 0 {
		return ""
	}
	liveNewer := boolValue(session, "live_newer_than_disk") || boolValue(session, "save_required")
	userFormsPresent := boolValue(session, "userforms_present")
	userFormsKnown, userFormsKnownSet := boolValueOK(session, "userforms_known")
	if !userFormsPresent {
		for _, warning := range warnings {
			switch stringValue(warning, "code") {
			case "userform_state_partial", "userform_unsaved_session_state", "userform_inspect_saved_file":
				userFormsPresent = true
			case "userform_detection_unavailable":
				userFormsKnown = false
				userFormsKnownSet = true
			}
		}
	}
	if liveNewer && userFormsPresent {
		return "UserForm project: save before disk inspect/pull review."
	}
	if liveNewer && userFormsKnownSet && !userFormsKnown {
		return "Workbook may contain UserForms; save before disk inspect/pull review."
	}
	if note := stringValue(target, "note"); note != "" {
		return note
	}
	if stringValue(target, "capture_state") == "temporary_copy" {
		return "Runtime inspection/export used a temporary workbook copy."
	}
	return ""
}

func visibleLabel(m map[string]any) string {
	if boolValue(m, "visible") {
		return "visible"
	}
	return "hidden"
}

func emptyDash(value string) string {
	if value == "" {
		return "-"
	}
	return value
}

func intNumber(m map[string]any, key string) int {
	n, _ := numberValue(m, key)
	return int(n)
}

func int64Number(m map[string]any, key string) int64 {
	n, _ := numberValue(m, key)
	return int64(n)
}

func matrixStrings(value any) [][]string {
	if value == nil {
		return nil
	}
	rows, ok := value.([]any)
	if !ok {
		data, err := json.Marshal(value)
		if err != nil {
			return nil
		}
		if err := json.Unmarshal(data, &rows); err != nil {
			return nil
		}
	}
	out := make([][]string, 0, len(rows))
	for _, rawRow := range rows {
		row, ok := rawRow.([]any)
		if !ok {
			data, err := json.Marshal(rawRow)
			if err != nil {
				continue
			}
			if err := json.Unmarshal(data, &row); err != nil {
				continue
			}
		}
		line := make([]string, 0, len(row))
		for _, cell := range row {
			if cell == nil {
				line = append(line, "")
				continue
			}
			line = append(line, fmt.Sprint(cell))
		}
		out = append(out, line)
	}
	return out
}

func markdownSheetTable(sheets []map[string]any) string {
	rows := make([][]string, 0, len(sheets))
	for _, sheet := range sheets {
		rows = append(rows, []string{
			fmt.Sprintf("%d", intNumber(sheet, "index")),
			stringValue(sheet, "name"),
			fmt.Sprintf("%t", boolValue(sheet, "visible")),
			emptyDash(stringValue(sheet, "used_range")),
			fmt.Sprintf("%d", intNumber(sheet, "row_count")),
			fmt.Sprintf("%d", intNumber(sheet, "column_count")),
		})
	}
	return markdownTable([]string{"Index", "Name", "Visible", "Used range", "Rows", "Columns"}, rows)
}

func markdownMatrixTable(values [][]string) string {
	width := 0
	for _, row := range values {
		if len(row) > width {
			width = len(row)
		}
	}
	if width == 0 {
		return "_No values_\n"
	}
	headers := make([]string, 0, width)
	rows := make([][]string, 0, len(values))
	for i := 1; i <= width; i++ {
		headers = append(headers, fmt.Sprintf("C%d", i))
	}
	for _, row := range values {
		line := make([]string, width)
		copy(line, row)
		rows = append(rows, line)
	}
	return markdownTable(headers, rows)
}

func markdownTable(headers []string, rows [][]string) string {
	if len(headers) == 0 {
		return ""
	}
	var b strings.Builder
	b.WriteString("| ")
	for i, header := range headers {
		if i > 0 {
			b.WriteString(" | ")
		}
		b.WriteString(escapeMarkdownTableCell(header))
	}
	b.WriteString(" |\n| ")
	for i := range headers {
		if i > 0 {
			b.WriteString(" | ")
		}
		b.WriteString("---")
	}
	b.WriteString(" |\n")
	for _, row := range rows {
		b.WriteString("| ")
		for i := range headers {
			if i > 0 {
				b.WriteString(" | ")
			}
			value := ""
			if i < len(row) {
				value = row[i]
			}
			b.WriteString(escapeMarkdownTableCell(value))
		}
		b.WriteString(" |\n")
	}
	return b.String()
}

func escapeMarkdownTableCell(value string) string {
	replacer := strings.NewReplacer("|", "\\|", "\n", "<br>", "\r", "")
	return replacer.Replace(value)
}

func yesNo(v bool) string {
	if v {
		return "yes"
	}
	return "no"
}

func formatBytes(v int64) string {
	return fmt.Sprintf("%d bytes", v)
}

func (r renderer) errorBlock(env Envelope) string {
	if env.Error == nil {
		return r.section("Error") + "command failed\n"
	}
	var b strings.Builder
	b.WriteString(r.section("Error"))
	b.WriteString(r.statusBadge(StatusFailed))
	b.WriteString(" ")
	b.WriteString(env.Error.Message)
	b.WriteString("\n")
	if env.Error.Code != "" {
		b.WriteString(r.kvRows(kvRow{"Code", env.Error.Code}))
	}
	if env.Error.Phase != "" {
		b.WriteString(r.kvRows(kvRow{"Phase", env.Error.Phase}))
	}
	if env.Error.Source != "" {
		b.WriteString(r.kvRows(kvRow{"Source", env.Error.Source}))
	}
	if env.Error.Number != 0 {
		b.WriteString(r.kvRows(kvRow{"Number", fmt.Sprintf("%d", env.Error.Number)}))
	}
	if env.Error.Line != 0 {
		b.WriteString(r.kvRows(kvRow{"Line", fmt.Sprintf("%d", env.Error.Line)}))
	}
	wroteSuggestion := false
	for _, suggestion := range env.Error.Suggestions {
		if strings.TrimSpace(suggestion) == "" {
			continue
		}
		if !wroteSuggestion {
			b.WriteString("\nNext:\n")
			wroteSuggestion = true
		}
		fmt.Fprintf(&b, "  %s\n", suggestion)
	}
	return b.String()
}

func (r renderer) style(s, color string, bold bool) string {
	if !r.color {
		return s
	}
	style := lipgloss.NewStyle()
	if color != "" {
		style = style.Foreground(lipgloss.Color(color))
	}
	if bold {
		style = style.Bold(true)
	}
	rendered := style.Render(s)
	if (color != "" || bold) && !strings.Contains(rendered, "\x1b[") {
		return ansiStyle(s, color, bold)
	}
	return rendered
}

func ansiStyle(s, color string, bold bool) string {
	codes := []string{}
	if bold {
		codes = append(codes, "1")
	}
	if code := ansiColorCode(color); code != "" {
		codes = append(codes, code)
	}
	if len(codes) == 0 {
		return s
	}
	return "\x1b[" + strings.Join(codes, ";") + "m" + s + "\x1b[0m"
}

func ansiColorCode(color string) string {
	switch color {
	case "42":
		return "32"
	case "196":
		return "31"
	case "214":
		return "33"
	case "244":
		return "90"
	case "39":
		return "36"
	default:
		return ""
	}
}

func kv(key, value string) string {
	if value == "" {
		return ""
	}
	return fmt.Sprintf("%-14s %s\n", key+":", value)
}

func renderSpecMetadata(spec map[string]any) string {
	if len(spec) == 0 {
		return ""
	}
	var b strings.Builder
	if path := stringValue(spec, "path"); path != "" {
		b.WriteString(kv("Spec", path))
	}
	if format := stringValue(spec, "format"); format != "" {
		b.WriteString(kv("Spec format", strings.ToUpper(format)))
	}
	if field := stringValue(spec, "field"); field != "" {
		b.WriteString(kv("Spec field", field))
	}
	line, lineOK := numberValue(spec, "line")
	column, columnOK := numberValue(spec, "column")
	if lineOK && columnOK {
		b.WriteString(kv("Spec location", fmt.Sprintf("line %d, column %d", int(line), int(column))))
	} else if lineOK {
		b.WriteString(kv("Spec location", fmt.Sprintf("line %d", int(line))))
	}
	return b.String()
}

func objectMap(value any) map[string]any {
	if value == nil {
		return map[string]any{}
	}
	switch v := value.(type) {
	case map[string]any:
		return v
	case map[string]string:
		out := make(map[string]any, len(v))
		for key, item := range v {
			out[key] = item
		}
		return out
	default:
		data, err := json.Marshal(value)
		if err != nil {
			return map[string]any{}
		}
		var out map[string]any
		if err := json.Unmarshal(data, &out); err != nil {
			return map[string]any{}
		}
		if out == nil {
			return map[string]any{}
		}
		return out
	}
}

func listOfObjects(value any) []map[string]any {
	if value == nil {
		return nil
	}
	switch v := value.(type) {
	case []map[string]any:
		return v
	case []any:
		out := make([]map[string]any, 0, len(v))
		for _, item := range v {
			out = append(out, objectMap(item))
		}
		return out
	default:
		data, err := json.Marshal(value)
		if err != nil {
			return nil
		}
		var out []map[string]any
		if err := json.Unmarshal(data, &out); err != nil {
			return nil
		}
		return out
	}
}

func stringList(value any) []string {
	switch v := value.(type) {
	case []string:
		return v
	case []any:
		out := make([]string, 0, len(v))
		for _, item := range v {
			out = append(out, fmt.Sprint(item))
		}
		return out
	default:
		return nil
	}
}

func stringValue(m map[string]any, key string) string {
	value, ok := m[key]
	if !ok || value == nil {
		return ""
	}
	switch v := value.(type) {
	case string:
		return v
	default:
		return fmt.Sprint(v)
	}
}

func boolValue(m map[string]any, key string) bool {
	value, _ := boolValueOK(m, key)
	return value
}

func boolValueOK(m map[string]any, key string) (bool, bool) {
	value, ok := m[key]
	if !ok {
		return false, false
	}
	switch v := value.(type) {
	case bool:
		return v, true
	default:
		return false, false
	}
}

func numberValue(m map[string]any, key string) (float64, bool) {
	value, ok := m[key]
	if !ok {
		return 0, false
	}
	switch v := value.(type) {
	case float64:
		return v, true
	case float32:
		return float64(v), true
	case int:
		return float64(v), true
	case int64:
		return float64(v), true
	case json.Number:
		n, err := v.Float64()
		return n, err == nil
	default:
		return 0, false
	}
}

func sortedKeys(m map[string]any) []string {
	keys := make([]string, 0, len(m))
	for key := range m {
		keys = append(keys, key)
	}
	sort.Strings(keys)
	return keys
}

func labelFromKey(key string) string {
	parts := strings.Split(key, "_")
	for i, part := range parts {
		if part == "" {
			continue
		}
		if strings.EqualFold(part, "vba") {
			parts[i] = "VBA"
			continue
		}
		parts[i] = strings.ToUpper(part[:1]) + part[1:]
	}
	return strings.Join(parts, " ")
}
