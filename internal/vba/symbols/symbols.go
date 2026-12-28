package symbols

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"sort"
	"strings"

	"github.com/harumiWeb/xlflow/internal/config"
	"github.com/harumiWeb/xlflow/internal/sourcepath"
	vbaast "github.com/harumiWeb/xlflow/internal/vba/ast"
	"github.com/harumiWeb/xlflow/internal/vba/conditional"
	"github.com/harumiWeb/xlflow/internal/vba/doccomments"
	"github.com/harumiWeb/xlflow/internal/vba/procedureir"
	tree_sitter "github.com/tree-sitter/go-tree-sitter"
)

type Options struct {
	RootDir        string
	Config         config.Config
	Path           string
	IncludePrivate bool
	IncludeLabels  bool
	Module         string
	// DeclarationOnly stops traversal at procedure declarations after their
	// signatures and parameters have been collected. It is used by the LSP
	// interactive index; ordinary symbol extraction keeps the full walk.
	DeclarationOnly bool
}

type Result struct {
	Root    string        `json:"root"`
	Files   []FileResult  `json:"files"`
	Summary ResultSummary `json:"summary"`
}

type ResultSummary struct {
	Files        int `json:"files"`
	Symbols      int `json:"symbols"`
	ParseErrors  int `json:"parseErrors"`
	MissingNodes int `json:"missingNodes"`
}

type FileResult struct {
	Path       string       `json:"path"`
	ModuleName string       `json:"moduleName"`
	ModuleKind string       `json:"moduleKind"`
	Parse      ParseSummary `json:"parse"`
	Symbols    []Symbol     `json:"symbols"`
}

type ParseSummary struct {
	HasError   bool `json:"hasError"`
	HasMissing bool `json:"hasMissing"`
}

type Symbol struct {
	Name          string                           `json:"name"`
	Kind          string                           `json:"kind"`
	Visibility    string                           `json:"visibility,omitempty"`
	Module        string                           `json:"module"`
	ModuleKind    string                           `json:"-"`
	File          string                           `json:"file"`
	Parent        string                           `json:"parent,omitempty"`
	StartLine     int                              `json:"startLine"`
	StartColumn   int                              `json:"startColumn"`
	EndLine       int                              `json:"endLine"`
	EndColumn     int                              `json:"endColumn"`
	StartByte     int                              `json:"startByte"`
	EndByte       int                              `json:"endByte"`
	Signature     string                           `json:"signature,omitempty"`
	Attributes    []Attribute                      `json:"attributes,omitempty"`
	Static        bool                             `json:"static,omitempty"`
	ReturnType    string                           `json:"returnType,omitempty"`
	IsArray       bool                             `json:"is_array,omitempty"`
	Parameters    []Parameter                      `json:"parameters,omitempty"`
	Documentation *doccomments.SymbolDocumentation `json:"documentation,omitempty"`
	DocStartLine  int                              `json:"docStartLine,omitempty"`
	// ConditionalBranches is internal resolver metadata. The JSON symbol
	// contract intentionally remains unchanged; full procedure IR retains the
	// exact branch details when semantic analysis is available.
	ConditionalBranches []procedureir.ConditionalBranch `json:"-"`
}

type Attribute struct {
	Name  string `json:"name"`
	Value string `json:"value,omitempty"`
}

type Parameter struct {
	Name       string  `json:"name"`
	Type       string  `json:"type,omitempty"`
	IsArray    bool    `json:"is_array,omitempty"`
	Passing    string  `json:"passing,omitempty"`
	Optional   bool    `json:"optional,omitempty"`
	ParamArray bool    `json:"param_array,omitempty"`
	Default    *string `json:"default"`
}

type fileCandidate struct {
	path       string
	moduleKind string
}

// SourceFile is a configured VBA source file together with the module kind
// inferred from its configured source root.
//
// It is intentionally a small value type so callers that need incremental
// discovery (such as the language server) can share the same source-root and
// sidecar rules as Inspect without depending on its parser lifecycle.
type SourceFile struct {
	Path       string
	ModuleKind string
}

type SourceOptions struct {
	RootDir              string
	Path                 string
	ModuleKind           string
	IncludePrivate       bool
	IncludeLabels        bool
	DeclarationOnly      bool
	ConditionalConstants map[string]string
}

type extractor struct {
	ctx              context.Context
	err              error
	visited          uint64
	opts             Options
	rootDir          string
	source           []byte
	sourceLines      []string
	conditionalLines map[int]bool
	file             string
	moduleName       string
	moduleKind       string
	attrs            []Attribute
	symbols          []Symbol
}

var attrRe = regexp.MustCompile(`(?i)^\s*Attribute\s+([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)\s*$`)

func Inspect(opts Options) (*Result, error) {
	return InspectContext(context.Background(), opts)
}

// InspectContext is the cancellable variant of Inspect. Cancellation is
// checked while discovering files, parsing each document, and walking symbols.
func InspectContext(ctx context.Context, opts Options) (*Result, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	rootDir := opts.RootDir
	if rootDir == "" {
		rootDir = "."
	}
	rootDir, err := filepath.Abs(rootDir)
	if err != nil {
		return nil, err
	}
	opts.RootDir = rootDir
	displayRoot := opts.Path
	if strings.TrimSpace(displayRoot) == "" {
		displayRoot = "src"
	}

	files, err := discoverFilesContext(ctx, opts)
	if err != nil {
		return nil, err
	}
	parser, err := vbaast.NewParser()
	if err != nil {
		return nil, err
	}
	defer parser.Close()

	result := &Result{
		Root:  filepath.ToSlash(displayRoot),
		Files: []FileResult{},
	}
	moduleFilter := strings.TrimSpace(opts.Module)
	for _, file := range files {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		source, err := os.ReadFile(file.path)
		if err != nil {
			return nil, err
		}
		source = conditional.Project(source, opts.Config.VBA.ConditionalConstants)
		parsed, err := parser.ParseChecked(file.path, source)
		if err != nil {
			return nil, err
		}
		if err := ctx.Err(); err != nil {
			parsed.Close()
			return nil, err
		}
		rel := displayPath(rootDir, file.path)
		moduleName, attrs := moduleMetadata(file.path, parsed.Source)
		if moduleFilter != "" && !strings.EqualFold(moduleFilter, moduleName) {
			parsed.Close()
			continue
		}
		ext := extractor{
			ctx:              ctx,
			opts:             opts,
			rootDir:          rootDir,
			source:           parsed.Source,
			sourceLines:      doccomments.NormalizedLines(string(parsed.Source)),
			conditionalLines: conditionalSourceLines(parsed.Source),
			file:             rel,
			moduleName:       moduleName,
			moduleKind:       file.moduleKind,
			attrs:            attrs,
		}
		fileSymbols := ext.extract(parsed.Root)
		result.Files = append(result.Files, FileResult{
			Path:       rel,
			ModuleName: moduleName,
			ModuleKind: file.moduleKind,
			Parse: ParseSummary{
				HasError:   parsed.HasError,
				HasMissing: parsed.HasMissing,
			},
			Symbols: fileSymbols,
		})
		result.Summary.Symbols += len(fileSymbols)
		if parsed.HasError {
			result.Summary.ParseErrors++
		}
		if parsed.HasMissing {
			result.Summary.MissingNodes++
		}
		parsed.Close()
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	result.Summary.Files = len(result.Files)
	return result, ctx.Err()
}

// DiscoverSourceFiles returns the VBA files included by the configured source
// roots. The result is absolute-path deduplicated and deterministically sorted.
func DiscoverSourceFiles(opts Options) ([]SourceFile, error) {
	return DiscoverSourceFilesContext(context.Background(), opts)
}

// DiscoverSourceFilesContext is the cancellable variant of DiscoverSourceFiles.
// It checks ctx while traversing each configured source root so callers that
// own a short-lived workspace scan can stop without waiting for a full walk.
func DiscoverSourceFilesContext(ctx context.Context, opts Options) ([]SourceFile, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	rootDir := opts.RootDir
	if rootDir == "" {
		rootDir = "."
	}
	absRoot, err := filepath.Abs(rootDir)
	if err != nil {
		return nil, err
	}
	opts.RootDir = absRoot
	files, err := discoverFilesContext(ctx, opts)
	if err != nil {
		return nil, err
	}
	out := make([]SourceFile, len(files))
	for i, file := range files {
		out[i] = SourceFile{Path: file.path, ModuleKind: file.moduleKind}
	}
	return out, nil
}

// SourceFileForPath reports whether path is a configured VBA source file and,
// when it is, returns the same module kind that DiscoverSourceFiles would use.
// It deliberately does not require the file to exist so watcher deletion events
// can still be classified.
func SourceFileForPath(rootDir string, cfg config.Config, path string) (SourceFile, bool, error) {
	if rootDir == "" {
		rootDir = "."
	}
	rootDir, err := filepath.Abs(rootDir)
	if err != nil {
		return SourceFile{}, false, err
	}
	if !filepath.IsAbs(path) {
		path = filepath.Join(rootDir, path)
	}
	path, err = filepath.Abs(path)
	if err != nil {
		return SourceFile{}, false, err
	}
	path = filepath.Clean(path)
	if cfg.PicturePaths[sourcepath.Key(path)] {
		return SourceFile{}, false, nil
	}
	ext := strings.ToLower(filepath.Ext(path))
	if ext != ".bas" && ext != ".cls" && ext != ".frm" {
		return SourceFile{}, false, nil
	}

	dirs := []struct {
		path string
		kind string
	}{
		{cfg.Src.Workbook, "document"},
		{cfg.Src.Forms, "form"},
		{cfg.Src.Classes, "class"},
		{cfg.Src.Modules, "standard"},
	}
	for _, dir := range dirs {
		if strings.TrimSpace(dir.path) == "" {
			continue
		}
		sourceRoot := filepath.Join(rootDir, dir.path)
		if dir.kind == "form" {
			sourceRoot = resolvePath(rootDir, dir.path)
		}
		if !isPathInsideRoot(path, sourceRoot) {
			continue
		}
		if shouldSkipFormArtifact(rootDir, cfg, path) {
			return SourceFile{}, false, nil
		}
		kind := dir.kind
		if kind == "form" {
			kind = formFileKind(rootDir, cfg, path)
		}
		return SourceFile{Path: path, ModuleKind: kind}, true, nil
	}
	return SourceFile{}, false, nil
}

// RelatedSourcePaths returns the path plus any UserForm sidecar counterpart
// whose eligibility changes when path is created, changed, or deleted.
func RelatedSourcePaths(rootDir string, cfg config.Config, path string) ([]string, error) {
	if rootDir == "" {
		rootDir = "."
	}
	rootDir, err := filepath.Abs(rootDir)
	if err != nil {
		return nil, err
	}
	if !filepath.IsAbs(path) {
		path = filepath.Join(rootDir, path)
	}
	path, err = filepath.Abs(path)
	if err != nil {
		return nil, err
	}
	path = filepath.Clean(path)
	out := []string{path}
	if !strings.EqualFold(cfg.UserForm.CodeSource, "sidecar") {
		return out, nil
	}
	formsRoot := filepath.Clean(resolvePath(rootDir, cfg.Src.Forms))
	if !isPathInsideRoot(path, formsRoot) {
		return out, nil
	}
	base := strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
	if base == "" {
		return out, nil
	}
	codePath := filepath.Join(formsRoot, "code", base+".bas")
	formPath := filepath.Join(formsRoot, base+".frm")
	if strings.EqualFold(filepath.Clean(path), filepath.Clean(codePath)) {
		return append(out, formPath), nil
	}
	if strings.EqualFold(filepath.Clean(path), filepath.Clean(formPath)) {
		return append(out, codePath), nil
	}
	return out, nil
}

func InspectSource(opts SourceOptions, source []byte) (FileResult, error) {
	return InspectSourceContext(context.Background(), opts, source)
}

// InspectSourceContext is the cancellable variant of InspectSource.
func InspectSourceContext(ctx context.Context, opts SourceOptions, source []byte) (FileResult, error) {
	if err := ctx.Err(); err != nil {
		return FileResult{}, err
	}
	path := opts.Path
	if strings.TrimSpace(path) == "" {
		path = "Untitled.bas"
	}
	source = conditional.Project(source, opts.ConditionalConstants)
	doc, err := vbaast.ParseDocument(path, source)
	if err != nil {
		return FileResult{}, err
	}
	defer doc.Close()
	return InspectParsedContext(ctx, opts, doc)
}

// InspectParsed extracts symbols from a caller-owned parsed VBA document. It
// does not close doc or retain tree-sitter nodes after its read callback.
func InspectParsed(opts SourceOptions, doc *vbaast.ParsedDocument) (FileResult, error) {
	return InspectParsedContext(context.Background(), opts, doc)
}

// InspectParsedContext extracts symbols with cooperative cancellation. A
// cancellation returned from inside ParsedDocument.Read releases the tree read
// lease before this function returns.
func InspectParsedContext(ctx context.Context, opts SourceOptions, doc *vbaast.ParsedDocument) (FileResult, error) {
	if err := ctx.Err(); err != nil {
		return FileResult{}, err
	}
	rootDir := opts.RootDir
	if rootDir == "" {
		rootDir = "."
	}
	rootDir, err := filepath.Abs(rootDir)
	if err != nil {
		return FileResult{}, err
	}
	var result FileResult
	err = doc.ReadContext(ctx, func(view vbaast.ParsedView) error {
		path := opts.Path
		if strings.TrimSpace(path) == "" {
			path = view.Path
		}
		if strings.TrimSpace(path) == "" {
			path = "Untitled.bas"
		}
		moduleKind := opts.ModuleKind
		if moduleKind == "" {
			moduleKind = kindForPath(rootDir, config.Config{}, path)
		}
		rel := displayPath(rootDir, path)
		if !filepath.IsAbs(path) {
			rel = filepath.ToSlash(path)
		}
		moduleName, attrs := moduleMetadata(path, view.Source)
		ext := extractor{
			ctx: ctx,
			opts: Options{
				RootDir:         rootDir,
				IncludePrivate:  opts.IncludePrivate,
				IncludeLabels:   opts.IncludeLabels,
				DeclarationOnly: opts.DeclarationOnly,
			},
			rootDir:          rootDir,
			source:           view.Source,
			sourceLines:      doccomments.NormalizedLines(string(view.Source)),
			conditionalLines: conditionalSourceLines(view.Source),
			file:             rel,
			moduleName:       moduleName,
			moduleKind:       moduleKind,
			attrs:            attrs,
		}
		symbols := ext.extract(view.Root)
		if ext.err != nil {
			return ext.err
		}
		result = FileResult{
			Path:       rel,
			ModuleName: moduleName,
			ModuleKind: moduleKind,
			Parse:      ParseSummary{HasError: view.HasError, HasMissing: view.HasMissing},
			Symbols:    symbols,
		}
		return nil
	})
	return result, err
}

// InspectParsedDeclarationsContext extracts only module and procedure-level
// declarations from a parsed document. Procedure bodies are deliberately not
// walked, making this suitable for latency-sensitive interactive lookups.
// The returned ranges and metadata retain the same conventions as
// InspectParsedContext; callers that need locals can inspect one procedure
// separately through the regular extractor.
func InspectParsedDeclarationsContext(ctx context.Context, opts SourceOptions, doc *vbaast.ParsedDocument) (FileResult, error) {
	opts.DeclarationOnly = true
	return InspectParsedContext(ctx, opts, doc)
}

func discoverFilesContext(ctx context.Context, opts Options) ([]fileCandidate, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if strings.TrimSpace(opts.Path) != "" {
		root := resolvePath(opts.RootDir, opts.Path)
		return collectFilesContext(ctx, root, opts)
	}
	cfg := opts.Config
	dirs := []struct {
		path string
		kind string
	}{
		{cfg.Src.Workbook, "document"},
		{cfg.Src.Forms, "form"},
		{cfg.Src.Classes, "class"},
		{cfg.Src.Modules, "standard"},
	}
	seen := make(map[string]bool)
	files := make([]fileCandidate, 0)
	for _, dir := range dirs {
		if strings.TrimSpace(dir.path) == "" {
			continue
		}
		sourceRoot := filepath.Join(opts.RootDir, dir.path)
		if dir.kind == "form" {
			sourceRoot = resolvePath(opts.RootDir, dir.path)
		}
		collected, err := collectFilesContext(ctx, sourceRoot, opts)
		if err != nil {
			return nil, err
		}
		for _, file := range collected {
			if dir.kind == "form" {
				file.moduleKind = formFileKind(opts.RootDir, cfg, file.path)
			} else {
				file.moduleKind = dir.kind
			}
			abs, err := filepath.Abs(file.path)
			if err != nil {
				return nil, err
			}
			if seen[abs] {
				continue
			}
			seen[abs] = true
			files = append(files, file)
		}
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	sort.Slice(files, func(i, j int) bool {
		return files[i].path < files[j].path
	})
	return files, nil
}

func collectFilesContext(ctx context.Context, root string, opts Options) ([]fileCandidate, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	info, err := os.Stat(root)
	if err != nil {
		if os.IsNotExist(err) {
			return nil, nil
		}
		return nil, err
	}
	if !info.IsDir() {
		if opts.Config.PicturePaths[sourcepath.Key(root)] {
			return nil, nil
		}
		ext := strings.ToLower(filepath.Ext(root))
		if ext != ".bas" && ext != ".cls" && ext != ".frm" {
			return nil, fmt.Errorf("unsupported source extension: %s", ext)
		}
		return []fileCandidate{{path: root, moduleKind: kindForPath(opts.RootDir, opts.Config, root)}}, nil
	}
	files := make([]fileCandidate, 0)
	err = filepath.WalkDir(root, func(path string, d os.DirEntry, walkErr error) error {
		if err := ctx.Err(); err != nil {
			return err
		}
		if walkErr != nil {
			return walkErr
		}
		if d.IsDir() {
			return nil
		}
		if opts.Config.PicturePaths[sourcepath.Key(path)] {
			return nil
		}
		ext := strings.ToLower(filepath.Ext(path))
		if ext != ".bas" && ext != ".cls" && ext != ".frm" {
			return nil
		}
		if shouldSkipFormArtifact(opts.RootDir, opts.Config, path) {
			return nil
		}
		files = append(files, fileCandidate{path: path, moduleKind: kindForPath(opts.RootDir, opts.Config, path)})
		return nil
	})
	if err != nil {
		return nil, err
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	sort.Slice(files, func(i, j int) bool {
		return files[i].path < files[j].path
	})
	return files, nil
}

func shouldSkipFormArtifact(root string, cfg config.Config, path string) bool {
	if !strings.EqualFold(cfg.UserForm.CodeSource, "sidecar") || !strings.EqualFold(filepath.Ext(path), ".frm") {
		return false
	}
	formsRoot := filepath.Clean(resolvePath(root, cfg.Src.Forms))
	cleanPath := filepath.Clean(path)
	if !isPathInsideRoot(cleanPath, formsRoot) {
		return false
	}
	sidecar := filepath.Join(formsRoot, "code", strings.TrimSuffix(filepath.Base(cleanPath), filepath.Ext(cleanPath))+".bas")
	_, err := os.Stat(sidecar)
	return err == nil
}

func kindForPath(root string, cfg config.Config, path string) string {
	ext := strings.ToLower(filepath.Ext(path))
	workbookRoot := filepath.Clean(filepath.Join(root, cfg.Src.Workbook))
	formsRoot := filepath.Clean(resolvePath(root, cfg.Src.Forms))
	classesRoot := filepath.Clean(filepath.Join(root, cfg.Src.Classes))
	if isPathInsideRoot(path, workbookRoot) {
		return "document"
	}
	switch ext {
	case ".frm":
		return "form"
	case ".cls":
		return "class"
	}
	if isPathInsideRoot(path, filepath.Join(formsRoot, "code")) {
		// In sidecar mode the configured forms/code root is authoritative even
		// when the exported .frm designer artifact is not checked in (for
		// example, source-only projects that keep form metadata elsewhere).
		if strings.EqualFold(cfg.UserForm.CodeSource, "sidecar") || matchingFormArtifact(formsRoot, path) {
			return "form"
		}
	}
	if isPathInsideRoot(path, classesRoot) {
		return "class"
	}
	return "standard"
}

func formFileKind(root string, cfg config.Config, path string) string {
	formsRoot := resolvePath(root, cfg.Src.Forms)
	if strings.EqualFold(filepath.Ext(path), ".bas") && isPathInsideRoot(path, filepath.Join(formsRoot, "code")) {
		if strings.EqualFold(cfg.UserForm.CodeSource, "sidecar") || matchingFormArtifact(formsRoot, path) {
			return "form"
		}
	}
	return kindForPath(root, cfg, path)
}

func matchingFormArtifact(formsRoot, path string) bool {
	formName := strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
	_, err := os.Stat(filepath.Join(formsRoot, formName+".frm"))
	return err == nil
}

func (e *extractor) extract(root *tree_sitter.Node) []Symbol {
	if root == nil {
		return nil
	}
	if e.ctx == nil {
		e.ctx = context.Background()
	}
	moduleRange := vbaast.NodeRange(root)
	e.symbols = append(e.symbols, Symbol{
		Name:        e.moduleName,
		Kind:        "module",
		Module:      e.moduleName,
		File:        e.file,
		StartLine:   moduleRange.StartLine,
		StartColumn: moduleRange.StartColumn,
		EndLine:     moduleRange.EndLine,
		EndColumn:   moduleRange.EndColumn,
		StartByte:   moduleRange.StartByte,
		EndByte:     moduleRange.EndByte,
		Signature:   "Module " + e.moduleName,
		Attributes:  e.attrs,
	})
	if doc, ok := doccomments.ModuleDocumentationLines(e.sourceLines); ok {
		e.symbols[len(e.symbols)-1].Documentation = &doc
	}
	for i := uint(0); i < root.NamedChildCount(); i++ {
		e.visit(root.NamedChild(i), "")
		if e.err != nil {
			return nil
		}
	}
	for i := range e.symbols {
		if i&0xff == 0 {
			if err := e.ctx.Err(); err != nil {
				e.err = err
				return nil
			}
		}
		e.symbols[i].ModuleKind = e.moduleKind
	}
	return e.symbols
}

func (e *extractor) visit(node *tree_sitter.Node, parentProc string) {
	if node == nil || e.err != nil {
		return
	}
	e.visited++
	if e.visited&0xff == 0 {
		if err := e.ctx.Err(); err != nil {
			e.err = err
			return
		}
	}
	switch node.Kind() {
	case "sub_declaration", "function_declaration", "property_declaration", "property_get_declaration", "property_let_declaration", "property_set_declaration":
		sym := e.procedureSymbol(node)
		e.attachDocumentation(&sym, "symbol")
		if e.includeSymbol(sym) {
			e.symbols = append(e.symbols, sym)
		}
		for _, param := range e.parameterSymbols(node, sym.Name) {
			if e.includeSymbol(param) {
				e.symbols = append(e.symbols, param)
			}
		}
		parentProc = sym.Name
		if e.opts.DeclarationOnly {
			return
		}
	case "declare_statement", "declare_sub_statement", "declare_function_statement":
		sym := e.simpleSymbol(node, "declare", "")
		sym.Signature = declarationHeader(e.symbolNodeText(node))
		switch node.Kind() {
		case "declare_sub_statement":
			sym.Kind = "declare_sub"
		case "declare_function_statement":
			sym.Kind = "declare_function"
		default:
			if hasWord(sym.Signature, "Declare") && hasWord(sym.Signature, "Sub") {
				sym.Kind = "declare_sub"
			} else if hasWord(sym.Signature, "Declare") && hasWord(sym.Signature, "Function") {
				sym.Kind = "declare_function"
			}
		}
		if procedureir.ProcedureReturnTypeFromNode(node, e.source) != "" {
			sym.ReturnType = typeText(node, e.source)
		}
		sym.Parameters = parameters(node, e.source)
		e.attachDocumentation(&sym, "symbol")
		if e.includeSymbol(sym) {
			e.symbols = append(e.symbols, sym)
		}
	case "event_statement", "event_declaration":
		sym := e.simpleSymbol(node, "event", "")
		sym.Parameters = parameters(node, e.source)
		e.attachDocumentation(&sym, "symbol")
		if e.includeSymbol(sym) {
			e.symbols = append(e.symbols, sym)
		}
	case "type_declaration":
		sym := e.simpleSymbol(node, "type", "")
		e.attachDocumentation(&sym, "symbol")
		if e.includeSymbol(sym) {
			e.symbols = append(e.symbols, sym)
		}
	case "enum_declaration":
		sym := e.simpleSymbol(node, "enum", "")
		e.attachDocumentation(&sym, "symbol")
		if e.includeSymbol(sym) {
			e.symbols = append(e.symbols, sym)
		}
		enumName := sym.Name
		for i := uint(0); i < node.NamedChildCount(); i++ {
			child := node.NamedChild(i)
			if child == nil || child.Kind() != "enum_member" {
				continue
			}
			member := e.symbolFromNode(child, "enum_member", "")
			member.Parent = enumName
			member.Visibility = sym.Visibility
			if member.Visibility == "" {
				member.Visibility = "public"
			}
			member.Signature = firstLine(child.Utf8Text(e.source))
			if e.includeSymbol(member) {
				e.symbols = append(e.symbols, member)
			}
		}
	case "const_declaration":
		e.constSymbols(node, parentProc)
	case "variable_declaration":
		e.variableSymbols(node, parentProc)
	case "implements_statement":
		sym := e.implementsSymbol(node)
		if e.includeSymbol(sym) {
			e.symbols = append(e.symbols, sym)
		}
	case "label_statement":
		if e.opts.IncludeLabels {
			sym := e.simpleSymbol(node, "label", parentProc)
			e.symbols = append(e.symbols, sym)
		}
	case "line_number_statement":
		if e.opts.IncludeLabels {
			sym := e.lineNumberSymbol(node, parentProc)
			e.symbols = append(e.symbols, sym)
		}
	}
	for i := uint(0); i < node.NamedChildCount(); i++ {
		if e.err != nil {
			return
		}
		child := node.NamedChild(i)
		if child == nil {
			continue
		}
		if shouldVisitSymbolChild(node.Kind(), child.Kind()) {
			e.visit(child, parentProc)
		}
	}
}

func shouldVisitSymbolChild(parentKind, childKind string) bool {
	return childKind == "block" ||
		parentKind == "source_file" ||
		parentKind == "block" ||
		isPreprocessorNode(parentKind) ||
		isPreprocessorNode(childKind)
}

func isPreprocessorNode(kind string) bool {
	return strings.HasPrefix(kind, "preprocessor_")
}

// conditionalSourceLines identifies declaration lines whose active branch is
// controlled by conditional compilation. The syntax extractor can encounter
// the concrete declaration below a preprocessor wrapper, so the wrapper's
// branch metadata is not available at that point. This conservative marker is
// used only to keep project resolution fail-open; semantic procedure IR still
// carries the exact branch structure.
func conditionalDirective(line string) string {
	fields := strings.Fields(strings.ToLower(strings.TrimSpace(line)))
	if len(fields) == 0 {
		return ""
	}
	switch fields[0] {
	case "#if", "#elseif", "#endif":
		return fields[0]
	case "#else":
		if len(fields) == 1 {
			return fields[0]
		}
	case "#end":
		if len(fields) == 2 && fields[1] == "if" {
			return "#endif"
		}
	}
	return ""
}

func conditionalSourceLines(source []byte) map[int]bool {
	var active map[int]bool
	depth := 0
	for lineNumber, line := range doccomments.NormalizedLines(string(source)) {
		if depth > 0 {
			if active == nil {
				active = make(map[int]bool)
			}
			active[lineNumber+1] = true
		}
		directive := conditionalDirective(stripSourceLineComment(line))
		switch directive {
		case "#if":
			depth++
		case "#elseif", "#else":
			// The enclosing conditional remains active for every branch.
		case "#endif":
			if depth > 0 {
				depth--
			}
		}
	}
	return active
}

func stripSourceLineComment(line string) string {
	inString := false
	for i := 0; i < len(line); i++ {
		switch line[i] {
		case '"':
			if inString && i+1 < len(line) && line[i+1] == '"' {
				i++
				continue
			}
			inString = !inString
		case '\'':
			if !inString {
				return line[:i]
			}
		}
	}
	return line
}

func (e *extractor) conditionalBranchesAt(line int) []procedureir.ConditionalBranch {
	if e == nil || !e.conditionalLines[line] {
		return nil
	}
	return []procedureir.ConditionalBranch{{Group: fmt.Sprintf("source-line:%d", line), Branch: 0}}
}

func (e *extractor) procedureSymbol(node *tree_sitter.Node) Symbol {
	kind := strings.TrimSuffix(node.Kind(), "_declaration")
	switch node.Kind() {
	case "property_get_declaration":
		kind = "property_get"
	case "property_let_declaration":
		kind = "property_let"
	case "property_set_declaration":
		kind = "property_set"
	case "property_declaration":
		sig := strings.ToLower(firstLine(e.symbolNodeText(node)))
		switch {
		case strings.Contains(sig, "property get"):
			kind = "property_get"
		case strings.Contains(sig, "property let"):
			kind = "property_let"
		case strings.Contains(sig, "property set"):
			kind = "property_set"
		default:
			kind = "property"
		}
	}
	sym := e.simpleSymbol(node, kind, "")
	sym.Signature = declarationHeader(e.symbolNodeText(node))
	sym.Static = hasField(node, "static_modifier") || hasWord(sym.Signature, "Static")
	if procedureir.ProcedureReturnTypeFromNode(node, e.source) != "" {
		sym.ReturnType = procedureir.BaseTypeFromNode(node, e.source)
	}
	sym.IsArray = procedureReturnsArray(node, e.source)
	sym.Parameters = parameters(node, e.source)
	return sym
}

func procedureReturnsArray(node *tree_sitter.Node, source []byte) bool {
	asType := firstNamedChildKind(node, "as_type_clause")
	if asType == nil {
		return false
	}
	text := strings.TrimSpace(asType.Utf8Text(source))
	if !strings.HasSuffix(text, ")") {
		return false
	}
	open := strings.LastIndex(text, "(")
	return open >= 0 && strings.TrimSpace(text[open+1:len(text)-1]) == ""
}

func (e *extractor) constSymbols(node *tree_sitter.Node, parentProc string) {
	for i := uint(0); i < node.NamedChildCount(); i++ {
		child := node.NamedChild(i)
		if child == nil || child.Kind() != "const_declarator" {
			continue
		}
		sym := e.symbolFromNode(child, "const", parentProc)
		sym.Visibility = visibilityText(node, e.source)
		if sym.Visibility == "" {
			sym.Visibility = "Private"
		}
		sym.Signature = firstLine(node.Utf8Text(e.source))
		sym.ReturnType = typeText(child, e.source)
		e.attachDocumentation(&sym, "variable")
		if e.includeSymbol(sym) {
			e.symbols = append(e.symbols, sym)
		}
	}
}

func (e *extractor) variableSymbols(node *tree_sitter.Node, parentProc string) {
	for i := uint(0); i < node.NamedChildCount(); i++ {
		child := node.NamedChild(i)
		if child == nil || child.Kind() != "variable_declarator" {
			continue
		}
		kind := "module_variable"
		if parentProc != "" {
			kind = "local_variable"
		} else if e.moduleKind == "class" || e.moduleKind == "form" {
			kind = "field"
		}
		sym := e.symbolFromNode(child, kind, parentProc)
		sym.Visibility = visibilityText(node, e.source)
		sym.Signature = firstLine(node.Utf8Text(e.source))
		sym.ReturnType = typeText(child, e.source)
		sym.IsArray = isArrayDeclarator(child, e.source)
		if sym.IsArray && sym.ReturnType == "" {
			sym.ReturnType = "Variant"
		}
		sym.Static = hasField(node, "static_modifier") || hasWord(sym.Signature, "Static")
		if hasField(node, "with_events_modifier") || hasWord(sym.Signature, "WithEvents") {
			sym.Kind = "withevents_field"
		}
		e.attachDocumentation(&sym, "variable")
		if e.includeSymbol(sym) {
			e.symbols = append(e.symbols, sym)
		}
	}
}

func (e *extractor) attachDocumentation(sym *Symbol, rubberduckKinds ...string) {
	if sym == nil || sym.StartLine <= 0 {
		return
	}
	doc, startLine, ok := doccomments.DocumentationForTargetLines(e.sourceLines, sym.StartLine, rubberduckKinds...)
	if !ok || !doccomments.HasDocumentation(doc) {
		return
	}
	sym.Documentation = &doc
	sym.DocStartLine = startLine
}

func (e *extractor) parameterSymbols(node *tree_sitter.Node, parentProc string) []Symbol {
	list := node.ChildByFieldName("parameters")
	if list == nil {
		list = firstNamedChildKind(node, "parameter_list")
	}
	if list == nil {
		return nil
	}
	out := make([]Symbol, 0, list.NamedChildCount())
	for i := uint(0); i < list.NamedChildCount(); i++ {
		child := list.NamedChild(i)
		if child == nil || child.Kind() != "parameter" {
			continue
		}
		sym := e.parameterSymbol(child, parentProc)
		if strings.TrimSpace(sym.Name) != "" {
			out = append(out, sym)
		}
	}
	return out
}

func (e *extractor) parameterSymbol(node *tree_sitter.Node, parentProc string) Symbol {
	r := vbaast.NodeRange(node)
	nameNode := node.ChildByFieldName("name")
	if nameNode == nil {
		nameNode = firstNamedChildKind(node, "identifier")
	}
	if nameNode != nil {
		r = vbaast.NodeRange(nameNode)
	}
	name := nodeName(node, e.source)
	sym := Symbol{
		Name:        name,
		Kind:        "parameter",
		Visibility:  "",
		Module:      e.moduleName,
		File:        e.file,
		Parent:      parentProc,
		StartLine:   r.StartLine,
		StartColumn: r.StartColumn,
		EndLine:     r.EndLine,
		EndColumn:   r.EndColumn,
		StartByte:   r.StartByte,
		EndByte:     r.EndByte,
		Signature:   firstLine(node.Utf8Text(e.source)),
		ReturnType:  typeText(node, e.source),
		IsArray:     isArrayDeclarator(node, e.source),
	}
	if sym.IsArray && sym.ReturnType == "" {
		sym.ReturnType = "Variant"
	}
	return sym
}

func (e *extractor) implementsSymbol(node *tree_sitter.Node) Symbol {
	name := ""
	if nameNode := node.ChildByFieldName("name"); nameNode != nil {
		name = nameNode.Utf8Text(e.source)
	}
	if name == "" {
		name = strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(node.Utf8Text(e.source)), "Implements"))
	}
	sym := e.simpleSymbol(node, "implements", "")
	sym.Name = name
	if sym.Name == "" {
		sym.Name = node.Utf8Text(e.source)
	}
	return sym
}

func (e *extractor) lineNumberSymbol(node *tree_sitter.Node, parentProc string) Symbol {
	sym := e.simpleSymbol(node, "line_number_label", parentProc)
	if number := node.ChildByFieldName("number"); number != nil {
		sym.Name = number.Utf8Text(e.source)
	} else if number := firstNamedChildKind(node, "line_number_literal"); number != nil {
		sym.Name = number.Utf8Text(e.source)
	}
	return sym
}

func (e *extractor) simpleSymbol(node *tree_sitter.Node, kind, parent string) Symbol {
	return e.symbolFromNode(node, kind, parent)
}

func (e *extractor) symbolFromNode(node *tree_sitter.Node, kind, parent string) Symbol {
	r := vbaast.NodeRange(node)
	name := nodeName(node, e.source)
	sig := firstLine(e.symbolNodeText(node))
	return Symbol{
		Name:                name,
		Kind:                kind,
		Visibility:          visibilityTextMode(node, e.source, e.opts.DeclarationOnly),
		Module:              e.moduleName,
		File:                e.file,
		Parent:              parent,
		StartLine:           r.StartLine,
		StartColumn:         r.StartColumn,
		EndLine:             r.EndLine,
		EndColumn:           r.EndColumn,
		StartByte:           r.StartByte,
		EndByte:             r.EndByte,
		Signature:           sig,
		ConditionalBranches: e.conditionalBranchesAt(r.StartLine),
	}
}

// symbolNodeText returns only the declaration header when building the
// interactive index. Calling Node.Utf8Text on a procedure would otherwise
// copy its complete body merely to populate a signature string.
func (e *extractor) symbolNodeText(node *tree_sitter.Node) string {
	if node == nil {
		return ""
	}
	if !e.opts.DeclarationOnly {
		return node.Utf8Text(e.source)
	}
	start, end := int(node.StartByte()), int(node.EndByte())
	if start < 0 || start >= len(e.source) || end <= start || end > len(e.source) {
		return ""
	}
	var out strings.Builder
	for offset := start; offset < end; {
		lineEnd := offset
		for lineEnd < end && e.source[lineEnd] != '\n' && e.source[lineEnd] != '\r' {
			lineEnd++
		}
		line := string(e.source[offset:lineEnd])
		out.WriteString(line)
		trimmed := strings.TrimSpace(line)
		if trimmed == "" || !strings.HasSuffix(trimmed, "_") {
			break
		}
		if lineEnd < end && e.source[lineEnd] == '\r' {
			lineEnd++
		}
		if lineEnd < end && e.source[lineEnd] == '\n' {
			lineEnd++
		}
		offset = lineEnd
		if offset < end {
			out.WriteByte('\n')
		}
	}
	return out.String()
}

func (e *extractor) includeSymbol(sym Symbol) bool {
	if sym.Kind == "module" || sym.Kind == "attribute" || sym.Kind == "implements" {
		return true
	}
	if sym.Kind == "local_variable" || sym.Kind == "parameter" || (sym.Kind == "const" && sym.Parent != "") {
		return e.opts.IncludePrivate
	}
	if e.opts.IncludePrivate {
		return true
	}
	if sym.Visibility == "" {
		switch sym.Kind {
		case "sub", "function", "property_get", "property_let", "property_set", "property", "declare", "declare_sub", "declare_function", "type", "enum", "const", "event":
			return true
		default:
			return false
		}
	}
	return !strings.EqualFold(sym.Visibility, "Private") && sym.Visibility != ""
}

func moduleMetadata(path string, source []byte) (string, []Attribute) {
	attrs := make([]Attribute, 0)
	moduleName := ""
	for _, line := range strings.Split(string(source), "\n") {
		match := attrRe.FindStringSubmatch(line)
		if match == nil {
			continue
		}
		value := strings.Trim(strings.TrimSpace(match[2]), `"`)
		attr := Attribute{Name: match[1], Value: value}
		attrs = append(attrs, attr)
		if strings.EqualFold(attr.Name, "VB_Name") && attr.Value != "" {
			moduleName = attr.Value
		}
	}
	if moduleName == "" {
		moduleName = strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
	}
	return moduleName, attrs
}

func nodeName(node *tree_sitter.Node, source []byte) string {
	if name := node.ChildByFieldName("name"); name != nil {
		return normalizeIdentifierNameNode(name, source)
	}
	if name := firstNamedChildKind(node, "identifier"); name != nil {
		return normalizeIdentifierNameNode(name, source)
	}
	if name := firstNamedChildKind(node, "line_number_literal"); name != nil {
		return name.Utf8Text(source)
	}
	return ""
}

func normalizeIdentifierNameNode(node *tree_sitter.Node, source []byte) string {
	if node == nil {
		return ""
	}
	text := node.Utf8Text(source)
	if node.Kind() == "bang_identifier" {
		return strings.TrimRight(text, "!")
	}
	return text
}

func firstNamedChildKind(node *tree_sitter.Node, kind string) *tree_sitter.Node {
	for i := uint(0); i < node.NamedChildCount(); i++ {
		child := node.NamedChild(i)
		if child != nil && (child.Kind() == kind || kind == "identifier" && child.Kind() == "bang_identifier") {
			return child
		}
	}
	return nil
}

func visibilityText(node *tree_sitter.Node, source []byte) string {
	return visibilityTextMode(node, source, false)
}

func visibilityTextMode(node *tree_sitter.Node, source []byte, declarationOnly bool) string {
	if visibility := node.ChildByFieldName("visibility"); visibility != nil {
		return normalizeKeyword(visibility.Utf8Text(source))
	}
	for i := uint(0); i < node.NamedChildCount(); i++ {
		child := node.NamedChild(i)
		if child == nil {
			continue
		}
		if child.Kind() == "visibility" {
			return normalizeKeyword(child.Utf8Text(source))
		}
		if child.Kind() == "procedure_modifier" {
			for j := uint(0); j < child.NamedChildCount(); j++ {
				mod := child.NamedChild(j)
				if mod != nil && mod.Kind() == "visibility" {
					return normalizeKeyword(mod.Utf8Text(source))
				}
			}
		}
	}
	text := ""
	if start, end := int(node.StartByte()), int(node.EndByte()); start >= 0 && start < len(source) {
		if declarationOnly {
			end = minSymbolTextEnd(start, end, len(source))
		}
		if end > len(source) {
			end = len(source)
		}
		text = firstLine(string(source[start:end]))
	}
	for _, word := range []string{"Public", "Private", "Friend"} {
		if hasWord(text, word) {
			return word
		}
	}
	return ""
}

func minSymbolTextEnd(start, end, length int) int {
	if end <= start || end > length {
		end = length
	}
	// Visibility is always encoded on the declaration line. A bounded slice
	// keeps recovery paths from copying a large procedure body.
	limit := start + 4096
	if limit < end {
		end = limit
	}
	return end
}

func typeText(node *tree_sitter.Node, source []byte) string {
	return procedureir.BaseTypeFromNode(node, source)
}

func parameters(node *tree_sitter.Node, source []byte) []Parameter {
	canonical := procedureir.ParametersFromNode(node, source)
	if len(canonical) == 0 {
		return nil
	}
	params := make([]Parameter, 0, len(canonical))
	for _, canonicalParam := range canonical {
		param := Parameter{
			Name:       canonicalParam.Name,
			Type:       canonicalParam.Type,
			IsArray:    canonicalParam.IsArray,
			Optional:   canonicalParam.Optional,
			ParamArray: canonicalParam.ParamArray,
		}
		if param.IsArray && param.Type == "" {
			param.Type = "Variant"
		}
		if canonicalParam.PassingExplicit {
			param.Passing = canonicalParam.Passing
		}
		if canonicalParam.HasDefault {
			value := canonicalParam.Default
			param.Default = &value
		}
		params = append(params, param)
	}
	return params
}

func isArrayDeclarator(node *tree_sitter.Node, source []byte) bool {
	if node == nil {
		return false
	}
	name := node.ChildByFieldName("name")
	if name == nil {
		name = firstNamedChildKind(node, "identifier")
	}
	if name == nil {
		return false
	}
	end := int(name.EndByte())
	nodeEnd := int(node.EndByte())
	if end < 0 || nodeEnd < end || nodeEnd > len(source) {
		return false
	}
	return strings.HasPrefix(strings.TrimSpace(string(source[end:nodeEnd])), "(")
}

func hasField(node *tree_sitter.Node, field string) bool {
	return node != nil && node.ChildByFieldName(field) != nil
}

func firstLine(text string) string {
	text = strings.ReplaceAll(text, "\r\n", "\n")
	text = strings.ReplaceAll(text, "\r", "\n")
	for _, line := range strings.Split(text, "\n") {
		if strings.TrimSpace(line) != "" {
			return strings.TrimSpace(line)
		}
	}
	return ""
}

func declarationHeader(text string) string {
	text = strings.ReplaceAll(text, "\r\n", "\n")
	text = strings.ReplaceAll(text, "\r", "\n")
	parts := make([]string, 0, 4)
	started := false
	for _, line := range strings.Split(text, "\n") {
		trimmed := strings.TrimSpace(line)
		if trimmed == "" {
			if started {
				break
			}
			continue
		}
		started = true
		continued := strings.HasSuffix(trimmed, "_")
		if continued {
			trimmed = strings.TrimSpace(strings.TrimSuffix(trimmed, "_"))
		}
		parts = append(parts, trimmed)
		if !continued {
			break
		}
	}
	header := strings.Join(parts, " ")
	header = strings.ReplaceAll(header, "( ", "(")
	header = strings.ReplaceAll(header, " )", ")")
	return strings.TrimSpace(header)
}

func hasWord(text, word string) bool {
	fields := strings.FieldsFunc(text, func(r rune) bool {
		return !isVBAIdentifierRune(r)
	})
	for _, field := range fields {
		if strings.EqualFold(field, word) {
			return true
		}
	}
	return false
}

func isVBAIdentifierRune(r rune) bool {
	switch r {
	case '_', '$', '%', '&', '!', '#', '@', '^':
		return true
	}
	return r >= '0' && r <= '9' || r >= 'A' && r <= 'Z' || r >= 'a' && r <= 'z'
}

func normalizeKeyword(text string) string {
	if text == "" {
		return ""
	}
	lower := strings.ToLower(strings.TrimSpace(text))
	return strings.ToUpper(lower[:1]) + lower[1:]
}

func displayPath(rootDir, path string) string {
	rel, err := filepath.Rel(rootDir, path)
	if err != nil {
		return filepath.ToSlash(path)
	}
	return filepath.ToSlash(rel)
}

func resolvePath(root, path string) string {
	if filepath.IsAbs(path) {
		return path
	}
	return filepath.Join(root, path)
}

func isPathInsideRoot(path, root string) bool {
	path = filepath.Clean(path)
	root = filepath.Clean(root)
	if strings.EqualFold(path, root) {
		return true
	}
	rel, err := filepath.Rel(root, path)
	if err != nil {
		return false
	}
	return rel != "." && !strings.HasPrefix(rel, "..") && !filepath.IsAbs(rel)
}
