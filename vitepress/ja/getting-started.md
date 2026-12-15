# はじめに

macOS 15 以降の arm64/Intel も同じ file 操作を使います。[Mac ガイド](./macos)で配布資産・署名・排他の制限を確認してください。Mac Excel による自動化は提供しません。

v0.38.0 以降のネイティブ Linux では、保存済みの `.xlsm` を `xlflow init Existing.xlsm` で初期化します。`build/` に作業コピーを作成し、`src/` に VBA を展開します。インストールから編集までの手順は [Linux クイックスタート](../guides/linux-saved-workbook)を参照してください。

Windows Excel を使う場合は、新規プロジェクトを `xlflow new Book.xlsm`、既存ブックのプロジェクトを `xlflow init Existing.xlsm` で開始します。

```powershell
xlflow doctor --json
xlflow pull --json
xlflow lint --json
xlflow macros --json
xlflow run Main.Run --diagnostic --json
```

`src/` が編集対象、`build/` が保存済みブックです。Excel 側を編集したら `pull`、ソースを編集したら `push`、セッションで未保存の変更を残したら `save --session` を使います。

詳しくは [既存ブックのチュートリアル](./existing-workbook) と [状態モデル](../concepts/workbook-session-source) を参照してください。
