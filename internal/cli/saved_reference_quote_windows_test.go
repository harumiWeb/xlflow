package cli

import (
	"encoding/json"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"testing"
)

func TestSavedReferencesPowerShellLiteralAST(t *testing.T) {
	dir := t.TempDir()
	var rows []map[string]string
	// PowerShell CharTraits.IsSingleQuote recognizes precisely ASCII apostrophe
	// and U+2018/U+2019/U+201A/U+201B. Exercise each and their mixed literal data.
	for _, path := range []string{"My Book.xlsm", "a'b.xlsm", "a\u2018b.xlsm", "a\u2019b.xlsm", "a\u201Ab.xlsm", "a\u201Bb.xlsm", "a'\u2018\u2019\u201A\u201Bb.xlsm"} {
		rows = append(rows, map[string]string{"path": path, "command": strings.TrimPrefix(savedReferencesInspectHint(path), "Review saved references before configuring semantic scope: ")})
	}
	body, err := json.Marshal(rows)
	if err != nil {
		t.Fatal(err)
	}
	input := filepath.Join(dir, "paths.json")
	if err := os.WriteFile(input, body, 0600); err != nil {
		t.Fatal(err)
	}
	// Parse supplied text only. Never invoke a generated hint or evaluate path data.
	const script = `param([string]$InputPath)
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$rows = Get-Content -Raw -Encoding UTF8 -LiteralPath $InputPath | ConvertFrom-Json
$results = foreach ($row in $rows) {
  $parseTokens = $null
  $parseErrors = $null
  $ast = [System.Management.Automation.Language.Parser]::ParseInput($row.command, [ref]$parseTokens, [ref]$parseErrors)
  $commands = @($ast.FindAll({param($node) $node -is [System.Management.Automation.Language.CommandAst]}, $true))
  $actual = $null
  $literal = $false
  $elements = 0
  if ($commands.Count -eq 1) {
    $elements = $commands[0].CommandElements.Count
    if ($elements -eq 7) {
      $argument = $commands[0].CommandElements[4]
      $literal = $argument -is [System.Management.Automation.Language.StringConstantExpressionAst]
      if ($literal) { $actual = $argument.Value }
    }
  }
  [pscustomobject]@{path=$row.path; actual=$actual; literal=$literal; errors=@($parseErrors).Count; commands=$commands.Count; elements=$elements}
}
ConvertTo-Json -InputObject @($results) -Compress
`
	scriptPath := filepath.Join(dir, "parse-only.ps1")
	if err := os.WriteFile(scriptPath, []byte(script), 0600); err != nil {
		t.Fatal(err)
	}
	out, err := exec.Command("powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", scriptPath, "-InputPath", input).CombinedOutput()
	if err != nil {
		t.Fatalf("AST parser failed: %v %s", err, out)
	}
	var results []struct {
		Path     string `json:"path"`
		Actual   string `json:"actual"`
		Literal  bool   `json:"literal"`
		Errors   int    `json:"errors"`
		Commands int    `json:"commands"`
		Elements int    `json:"elements"`
	}
	if err := json.Unmarshal(out, &results); err != nil {
		t.Fatalf("%v %s", err, out)
	}
	if len(results) != len(rows) {
		t.Fatal("missing parser results")
	}
	for _, result := range results {
		if result.Errors != 0 || !result.Literal || result.Commands != 1 || result.Elements != 7 || result.Actual != result.Path {
			t.Errorf("hint is not one literal path argument: %+v", result)
		}
	}
}
