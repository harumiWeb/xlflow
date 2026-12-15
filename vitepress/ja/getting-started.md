# はじめに

補助モジュールに依存しない VBA を作るには `xlflow new Standalone --plain` を使います。
通常の構成／設定と標準 VBA の `Main.Run` を保ち、`Xlflow*` と依存するサンプル／テストを省きます。
lint、format、解析、LSP、同期、build、pack は各 OS／バックエンドの対応範囲で使えます。
`--plain` は生成時だけの指定で、永続設定や後からの導入禁止ではありません。
pull／push／build／pack は不在の補助モジュールを自動導入せず、必要なら `xlflow module install` で明示的に追加できます。
`--with-skill --agent codex` も併用できます。AI は実際のソースで補助モジュールの有無を確認してから利用します。
Windows は Excel、Linux／macOS はファイル生成です。WSL から Windows Excel を使う場合は `--wsl` を追加します。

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
