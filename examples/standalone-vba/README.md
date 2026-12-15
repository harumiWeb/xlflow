# Standalone VBA with xlflow

Create a fresh directory and run:

```sh
xlflow new Standalone --plain --json
xlflow lint --json
xlflow analyze --json
xlflow fmt --write --json
xlflow pack --blank --out Deliverable.xlsm --json
```

The scaffold contains this `src/modules/Main.bas` entrypoint plus ordinary document
modules, directories and configuration. No bundled `Xlflow*` VBA modules or
helper-dependent samples/tests are generated or embedded in the workbook.

```vb
Attribute VB_Name = "Main"
Option Explicit

Public Sub Run()
    Debug.Print "Hello, world!"
End Sub
```

Keep reusable libraries in standard/class modules with explicit arguments and
return values. xlflow provides source management, formatting, analysis and workbook
generation without becoming a VBA runtime dependency. There is no persistent plain
mode. Sync/build/pack do not reinstall absent helpers; explicit `module install`
remains available if you later choose to add those dependencies. Helper examples
and `generate test` require their documented helpers before use.

Native Linux/macOS create `.xlsm` with code page 1252 by default; use
`--code-page 932` for Japanese source. Windows creation uses Excel; WSL may opt in
with `new Standalone --plain --wsl`. On Windows or Linux/macOS, saved-file
`push --backend file` and `pull --backend file` synchronize a closed workbook.
File-level validation does not demonstrate VBA compilation: open and run
`Main.Run` in Windows Excel separately. AI guidance is available with
`--with-skill --agent codex` and respects actual installed dependencies.

## 日本語

空のディレクトリで `xlflow new Standalone --plain --json` を実行すると、
通常の設定／構成と標準 VBA の入口を生成し、補助モジュールと依存サンプル／テストを省きます。
xlflow を実行時依存にせず、ソース管理・解析・整形・ブック生成の開発ツールとして使えます。
日本語ソースのファイル生成には `--code-page 932` を指定します。
永続モードではなく、後から `module install` で明示導入できます。
ファイル検証は VBE コンパイルの証明ではないため、実行は Windows Excel で別途確認してください。
