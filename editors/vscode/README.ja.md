# xlflow for Visual Studio Code

## ネイティブ macOS

macOS 15 以降の arm64/Intel CLI を `xlflow.path` または PATH で指定します。
拡張は CLI を同梱・ダウンロードせず、更新確認は release の案内を開きます。
LSP、ソース操作、UserForm Designer のソース編集はローカルで利用できます。
Run/Test/Session/Save と UserForm Build は Windows Excel が必要で、CLI の
実行 capability に基づいて制限します。古い CLI の metadata は保守的に扱うため、
file 操作が利用できない場合は CLI を更新してください。
[Mac 導入と署名の制限](https://harumiweb.github.io/xlflow/ja/macos)を参照してください。
CLI のパス・環境を変更したら拡張ホストを再読み込みします。Mac では
`XLFLOW_WSL=1` は無効です。変数を解除するか CLI で `--wsl=false` を指定します。

[English](README.md) | [日本語](README.ja.md)

**xlflow for Visual Studio Code**は、Excel VBAマクロ開発支援ツール [xlflow](https://github.com/harumiWeb/xlflow) を VSCode から扱いやすくするための拡張機能です。

- xlflowプロジェクトのステータス確認が可能
- `xlflow.toml`で設定したフォームルートの`specs`直下にあるYAML、YML、JSON形式の
  UserForm FormSpecを、任意のデザイナーでプレビューし、対応するプロパティを編集できます。
  開いているドキュメントに追従し、ソースにエラーがある間も最後に正常表示
  できた状態を保持します。
  Toolboxから14種類の組み込みコントロールを追加できます。新しいMultiPageにはPageが2つ、
  TabStripにはタブが2つ作成され、どちらも先頭が選択されます。子孫があるコントロールは
  削除前に子孫数を確認し、一つのundo/redo可能な編集として削除します。MultiPageと
  2つのPageの追加は、undo/redoでまとめて戻せる一つの操作です。
- VBAモジュールのインポートとエクスポート機能を実装
- 高速に各種操作を行うセッション管理機能を搭載
- LSP機能により、VSCode上でVBA向けの補完、診断、シンボル解析などを利用できます。
- 意味に基づくソースコードのシンタックスハイライトを提供
- ASTベースのLinter, Formatterを搭載
- テストフレームワークを搭載、自動テスト可能

これにより、Excel VBAマクロ開発がよりセキュアになり、Gitバージョン管理システムとの連携が容易になるとともに、AIエージェントとの連携も簡素化されます。

![Demo](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/demo.gif)

![UserForm Designer](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/userform_designer.gif)

## xlflowとは

[xlflow](https://github.com/harumiWeb/xlflow) は、AIエージェントがExcel VBAマクロを自律的に開発可能にすることをファーストに作られた開発支援CLIツールです。

Excelブック内のVBAコードを .bas / .cls / .frm などのファイルとして取り出し、Gitで管理し、編集後に再びブックへ反映できます。

また、VBAマクロの実行、テスト、lint、format、静的解析などをCLIから実行できるため、人間による開発だけでなく、AIエージェントを使ったExcel VBA開発にも適しています。

xlflow for VSCode では**上記の機能群をGUI化し、LSPサーバーも提供することで人間にとっても非常に優れた開発体験を提供**します。

## 動作要件

- 対象OSは **Windows** のみです。
- `xlflow`をインストールする必要があります。
- `xlflow`をシステムパスに追加するか、VSCode設定 `xlflow.path` に実行ファイルの絶対パスを指定してください。
- Excelの設定から「**VBA プロジェクト オブジェクト モデルへのアクセスを信頼する**」を有効にしてください。

![Trust Setting](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/trust_setting.png)

### xlflow本体のインストールコマンド

- Quick Install

  ```bash
  irm https://harumiweb.github.io/xlflow/install.ps1 | iex
  ```

- WinGet

  ```bash
  winget install HarumiWeb.Xlflow
  ```

- Scoop

  ```bash
  scoop bucket add harumiweb https://github.com/harumiWeb/scoop-bucket
  scoop install xlflow
  ```

- WSLにインストールする場合（Windows委譲を使う場合のみWindows側のインストールも必要です）

  ```bash
  curl -fsSL https://harumiweb.github.io/xlflow/install.sh | sh
  ```

- [GitHub Releases](https://github.com/harumiWeb/xlflow/releases) から手動DL

  DLしたら、任意のディレクトリに展開して配置後に環境変数`Path`に設定もしくは、VS Codeの`settings.json`に`"xlflow.path": "C:\\path\\to\\xlflow.exe"`のように指定してください。

## この拡張機能でできること

xlflow for Visual Studio Code では、xlflow CLI の主要な操作を VSCode 上から実行できます。

主な機能は以下のとおりです。

- xlflowプロジェクトの状態表示
- `xlflow.toml` をもとにしたプロジェクト認識
- ExcelブックからVBAモジュールを取り込む
- 編集したVBAモジュールをExcelブックへ反映する
- xlflowセッションの開始・停止
- 自動テストの実行
- LSPによる入力補完とリアルタイムの診断
- シンボル解析とジャンプ機能
- 意味に基づくシンタックスハイライト
- 安全な名前変更と削除
- ASTベースの静的解析とフォーマッター
- 標準モジュール・クラスモジュールなどの一覧表示
- Modules に公開 Const・Enum（メンバーを含む）・UDT を表示し、実行操作を付けずに宣言へ移動
- コマンドパレットからのxlflowコマンド実行
- VBA開発向けの補助機能

![診断機能のスクリーンショット](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/diagnostic.png)

<p align="center">
<small>モダン言語のようなリアルタイムの型チェックや補完、シンボル解析が可能です。</small>
</p>

![LSP デモ](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/lsp-demo.gif)

<p align="center">
<small>遅延バインディング `CreateObject` 由来オブジェクトの静的型推論</small>
</p>

![ドキュメンテーション文字列のサポート](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/docstrings.png)

<p align="center">
<small>ドキュメンテーション文字列の生成とホバー表示</small>
</p>

## 想定している利用シーン

この拡張機能は、次のようなExcel VBA開発に向いています。

- Excel VBAマクロをGitで管理したい
- VBEではなくVSCodeでVBAコードを編集したい
- 既存のExcelマクロ資産を安全に保守したい
- VBAにもlintやformatを導入したい
- AIエージェントにExcel VBA開発を任せたい
- Excelブックとソースコードの同期操作をGUIから行いたい
- WSLやCLIベースの開発フローとExcel VBAをつなげたい

## クイックスタート

### プロジェクトのセットアップ

- 新規xlflow プロジェクトを開始するには拡張機能サイドバーから `New Project`をクリックし、ブック名を入力してEnterを押します。

  ![New Project](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/new_proj.png)

- 既存の `.xlsm` / `.xlam` / `.xlsb` マクロブックをxlflowプロジェクト化するには、拡張機能サイドバーから `既存ブックを xlflow プロジェクト化` をクリックし、マクロブックを選択します。

  ![Init Project](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/init_proj.png)

### ワークフロー

- ブックからソースコードを取り込む場合は `Pull Workbook`ボタンを実行します。

  ![Pull](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/pull.png)

- ソースコードをブックに反映させる場合は `Push Sources`ボタンを実行します。

  ![Push](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/push.png)

## 設定について

`xlflow`がシステムパスに登録されていない場合の実行ファイルパスを設定するには：

```json
{
  "xlflow.path": "C:\\path\\to\\xlflow.exe"
}
```

一般的な設定項目は以下の通りです：

- `xlflow.lsp.enabled`: VBAファイルに対して`xlflow lsp --stdio`を起動します。
- `xlflow.lsp.logFile`: xlflowプロジェクトで言語サーバに渡すログファイル。xlflow以外のワークスペースでは、この設定が明示されていない限り出力チャンネルを使います。デフォルト値は`.xlflow/lsp.log`です。
- `xlflow.lsp.trace.server`: 言語サーバのトレース出力チャネルにおける詳細度設定。
- `xlflow.codeLens.enabled`: xlflowプロジェクトで実行可能なVBAプロシージャの上にxlflow CodeLensアクションを表示します。xlflow以外のワークスペースではRun系CodeLensを非表示にします。
- `xlflow.codeLens.runProcedure`: 実行可能なVBAプロシージャの上に`Run`（実行する）アクションを表示します。
- `xlflow.codeLens.runTests`: VBAテストプロシージャの上に`Run Test`（テストを実行する）アクションを表示します。
- `xlflow.codeLens.userFormEvents`: UserFormのイベントハンドラの上に`Run`（実行）アクションを表示します。
- `xlflow.run.saveBeforeRun`: CodeLensからプロシージャを実行する前に、変更済みのVBAドキュメントを保存します。
- `xlflow.completion.triggerSuggestInStatements`: VBAステートメントが記述される可能性が高い文脈で、VS Codeのサジェスト機能を起動させます。
- `xlflow.completion.progIdsInStrings`: `CreateObject("...")`および`GetObject("...")`文字列内において、VS Codeのサジェスト機能をトリガーします。
- `xlflow.testing.autoDiscover`: xlflowワークスペースが開かれた際に、VBAテストを自動的に検出します。

## コマンドについて

コマンドパレットには以下の機能が含まれています：

| コマンド                              | 説明                                                                    |
| ------------------------------------- | ----------------------------------------------------------------------- |
| `xlflow: Restart Language Server`     | 補完、診断、ジャンプがずれたときに VBA Language Server を再起動します。 |
| `xlflow: Check Environment`           | xlflow、Excel 連携、現在のワークスペースが利用可能か確認します。        |
| `xlflow: Open Install Guide`          | xlflow のインストールガイドを開きます。                                 |
| `xlflow: Configure Path`              | xlflow 実行ファイルパスの VS Code 設定を開きます。                      |
| `xlflow: Retry CLI Detection`         | xlflow CLI の利用可否を再確認し、拡張機能の表示を更新します。           |
| `xlflow: New Project`                 | 新しい xlflow プロジェクトのひな形を作成します。                        |
| `xlflow: Initialize Project`          | 既存ブックを xlflow プロジェクト化し、設定ファイルを作成します。        |
| `xlflow: Install Agent Skill`         | xlflow 用の AI エージェント Skill をインストールします。                |
| `xlflow: Install Helper Modules`      | xlflow の機能やサンプルで使う補助 VBA モジュールを追加します。          |
| `xlflow: New Module`                  | 種類を選んで新しい VBA モジュールを作成します。                         |
| `xlflow: New Standard Module`         | 新しい標準モジュールを作成します。                                      |
| `xlflow: New Class Module`            | 新しいクラスモジュールを作成します。                                    |
| `xlflow: New UserForm`                | 新しい UserForm 一式を作成します。                                      |
| `xlflow: Pull Workbook`               | 現在のブックにある VBA 資産をワークスペースへ取り込みます。             |
| `xlflow: Push Sources`                | ワークスペース上のソース変更をブックへ反映します。                      |
| `xlflow: Run Macro`                   | 設定済みのエントリーマクロを実行します。                                |
| `xlflow: Run Procedure`               | 選択した VBA プロシージャを実行します。                                 |
| `xlflow: Run Test Procedure`          | 選択した VBA テストプロシージャを直接実行します。                       |
| `xlflow: Run Tests`                   | プロジェクトの VBA テスト一式を実行します。                             |
| `xlflow: Lint Workspace`              | ワークスペースのソースに対して lint を実行します。                      |
| `xlflow: Format Document`             | アクティブな VBA ドキュメントを整形します。                             |
| `xlflow: Format Project`              | プロジェクト内の対応ソースをまとめて整形します。                        |
| `xlflow: Save Workbook`               | 接続中の Excel ブックを保存します。                                     |
| `xlflow: Start Session`               | 繰り返し実行を高速化する再利用可能な Excel セッションを開始します。     |
| `xlflow: Session Status`              | 現在の xlflow セッション状態を表示します。                              |
| `xlflow: Restart Session`             | 管理中の Excel セッションを開き直します。                               |
| `xlflow: Stop Session`                | アクティブな xlflow セッションを停止します。                            |
| `xlflow: Open Output`                 | VS Code の xlflow 出力チャネルを開きます。                              |
| `xlflow: Refresh Project`             | プロジェクトツリーと関連状態を再読み込みします。                        |
| `xlflow: Refresh Modules`             | サイドバーのモジュール一覧を更新します。                                |
| `xlflow: Refresh UserForms`           | サイドバーの UserForm 一覧を更新します。                                |
| `xlflow: Refresh Tests`               | テストエクスプローラーの検出済みテストを更新します。                    |
| `xlflow: Run All Tests`               | サイドバーやテストビューから検出済みの全 VBA テストを実行します。       |
| `xlflow: Run Doctor`                  | 詳細な環境診断のために `xlflow doctor` を実行します。                   |
| `xlflow: Toggle Session`              | 現在のワークスペースでセッションモードをオン・オフします。              |
| `xlflow: Open Documentation`          | xlflow のドキュメントを開きます。                                       |
| `xlflow: Rename Module`               | VBA モジュール名と対応するソースファイル名を変更します。                |
| `xlflow: Delete Module`               | ワークスペースからモジュールを削除します。                              |
| `xlflow: Reveal Source File`          | 選択したモジュールソースの場所を開きます。                              |
| `xlflow: Copy Module Name`            | 選択したモジュール名をクリップボードへコピーします。                    |
| `xlflow: Copy Relative Path`          | 選択したソースファイルのプロジェクト相対パスをコピーします。            |
| `xlflow: Copy Procedure Name`         | 選択したプロシージャ名をコピーします。                                  |
| `xlflow: Copy Qualified Name`         | モジュール名を含む完全修飾プロシージャ名をコピーします。                |
| `xlflow: Rename UserForm`             | UserForm 名と関連成果物の名前を変更します。                             |
| `xlflow: Delete UserForm`             | ワークスペースから UserForm を削除します。                              |
| `xlflow: Reveal UserForm Source`      | 選択した UserForm ソースの場所を開きます。                              |
| `xlflow: Copy UserForm Name`          | 選択した UserForm 名をコピーします。                                    |
| `xlflow: Copy UserForm Relative Path` | 選択した UserForm ソースのプロジェクト相対パスをコピーします。          |

## AIエージェントとの連携

xlflowは、AIエージェントにExcel VBAマクロを開発させるために作られたツールであり、すべての操作はCLIで操作可能でAIフレンドリーな構造化出力を備えています。

ターミナルから

```bash
xlflow skill install
```

またはVSCodeのコマンドパレットから

```bash
xlflow: Install Agent Skill
```

を使ってAIエージェント向けの **Agent Skill** をインストールすることで、Codex / Claude Code / GitHub Copilot / Cursor などのコーディングエージェントが `xlflow` の操作方法を理解しやすくなり、Excel VBAマクロの実装、テスト、修正を自律的に進めやすくなります。

これにより、Excel VBA開発にもテスト駆動開発や自動修正のワークフローを取り入れやすくなります。

![Ai-Driven Development](https://raw.githubusercontent.com/harumiWeb/xlflow/main/editors/vscode/images/ai-drive-develop.gif)

## WSL連携について

xlflowは、Windows上のExcelとWSL上の開発環境をつなぐワークフローに対応しています。

WSL上のエディタやAIエージェントからVBAコードを編集し、Windows側のExcelに対して取り込み・反映・実行を行うことができます。

WSL連携を利用する場合は、以下に注意してください。

- Windows側とWSL側の両方にxlflowをインストールする必要があります
- 対象プロジェクトは `/mnt/c/...` 配下など、WindowsとWSLの両方から参照できる場所に置く必要があります
- Excelブック操作にはWindows側のExcelが必要です

詳しくは [xlflow公式ドキュメント](https://harumiweb.github.io/xlflow/installation#wsl-development-frontend) を参照してください。

## トラブルシューティング

### xlflowコマンドが見つからない

`xlflow` CLI がインストールされているか確認してください。

ターミナルで以下を実行します。

```bash
xlflow version
```

`xlflow` をシステムPATHに追加するか、VSCode設定 `xlflow.path` に実行ファイルの絶対パスを指定してください。

### プロジェクトとして認識されない

ワークスペース直下、または対象フォルダ内に `xlflow.toml` が存在するか確認してください。

```txt
my-project/
  xlflow.toml
```

xlflow.toml が存在しない場合は、コマンドパレットまたは専用のサイドバーからプロジェクト初期化を実行してください。

```bash
xlflow: 既存ブックをプロジェクト化
```

### Excelブック操作に失敗する

Excelブック操作には、Windows上のMicrosoft Excelが必要です。

以下を確認してください。

- Microsoft Excelがインストールされているか
- 対象ブックが開ける状態か
- VBAプロジェクトへのアクセスが許可されているか
- ブックが保護されていないか
- 別のExcelプロセスがブックをロックしていないか

### WSLから操作できない

WSL連携を利用する場合は、プロジェクトがWindows側からもWSL側からも参照できる場所にある必要があります。

推奨される配置例:

```txt
/mnt/c/dev/my-xlflow-project
```

また、Windows側とWSL側の両方で xlflow が実行できることを確認してください。

## 既知の制限事項

- この拡張機能では`xlflow`のインストールまたはバンドルは行いません。
- UserForm Designerは近似表示で、選択中プロジェクトの対応するxlflow LSPが必要です。
  YAML/YML/JSONの移動・リサイズと、LSPメタデータに基づくフォーム／コントロールの
  scalarプロパティ編集に対応します。背景・コントロール・Pageタブを選択すると
  対応するプロパティが表示されます。各確定はVS Codeのundo/redoで戻せます。
  プロパティ編集には`userFormPropertyEdit`が必要です。古いgeometry対応サーバーは
  移動・リサイズを維持し、previewのみのサーバーは読み取り専用です。
  未設定・null・空文字・false・0を区別し、optionalフィールドの明示的nullに対応しますが、
  キーの削除は行いません。フォーム名の変更はファイルやsidecarを改名しません。
  Toolboxの追加・削除には`userFormStructuralEdit`が必要です。MultiPageの追加には
  `userFormPageEdit`、TabStripの追加には`userFormTabEdit`も必要で、他のToolbox
  コントロールのcapability要件は変わりません。Frame内への配置・親変更には
  `userFormParentEdit`が必要です。PageとTabStripのコレクション操作は、
  拡張機能がエディタ機能を実装し、選択中LSPが対応するcapability
  (`userFormPageEdit`または`userFormTabEdit`)を通知した場合に利用できます。
  Page一覧の切替はIDに基づく一時状態で、切替だけでは`selectedIndex`を編集しません。
  Pageのgeometryは導出値です。
  TabStrip編集一覧には非表示のタブも含まれ、タブ項目はLSPメタデータに従います。
  Page内へのコントロール追加には`userFormPageEdit`に加え、structuralとparentの両capabilityも必要です。
  canvasでのフォーム／Pageリサイズと画像アセット読み込みには対応しません。
  ソース編集にExcelは不要で、自動保存やcode-behindの変更は行いません。
  詳細は[UserFormガイド](https://harumiweb.github.io/xlflow/guides/userforms)を参照してください。
- マクロ選択はまだインタラクティブな操作に対応していません。`xlflow: Run Macro`を実行すると、設定済みのデフォルトマクロが実行されます。引数なしで使える`Sub`プロシージャは、CodeLensから起動可能です。
- `xlflow: New Project`および`xlflow: 既存ブックをプロジェクト化`では、基本CLIワークフローのみが表示され、`--with-skill`、`--with-module`、`--agent`、`--json`オプションを選択するためのピッカーは提供されません。
- この拡張機能自体は、VBAコードの解析、診断、フォーマット、補完候補表示、シンボル分析を独自実装していません。これらの機能は `xlflow` CLI および `xlflow-lsp` に委譲されます。

## ドキュメント

詳しい使い方は、以下のドキュメントを参照してください。

[xlflow Documentation](https://harumiweb.github.io/xlflow/)
[GitHub Repository](https://github.com/harumiWeb/xlflow)

## フィードバック・不具合報告

不具合報告、機能要望、質問は GitHub Issues へお願いします。

[Issues](https://github.com/harumiWeb/xlflow/issues)

報告時には、可能であれば以下の情報を含めてください。

- 使用しているOS
- VSCodeのバージョン
- xlflowのバージョン
- この拡張機能のバージョン
- 実行したコマンド
- エラーメッセージ
- 再現手順

## 開発について

Node.js 22以降を使用してください。拡張機能のテストランナーには`@vscode/test-electron` 3.xを使用しています。
このディレクトリから：

```bash
pnpm install
pnpm compile
```

VS Codeの開発環境モードで拡張機能を起動するには、リポジトリのルートを開き、［実行とデバッグ］ビューから `Run xlflow VS Code Extension` を実行してください。起動前に拡張機能をコンパイルし、同じチェックアウトのGo製LSPを `.vscode/xlflow-debug/xlflow.exe` にビルドします。この実行ファイルはデバッグ専用の `XLFLOW_VSCODE_DEBUG_PATH` 環境変数で拡張機能へ渡されるため、インストール済みの `xlflow` やユーザーの `xlflow.path` 設定は使用・変更されません。生成された実行ファイルはGitの管理対象外です。

## ライセンス

MIT License

### WSLの明示委譲への移行

CLIはLinux・WSLでローカルfileワークフローを既定とします。拡張は設定されたCLIを起動し、
拡張ホストの環境変数を引き継ぎます。`--wsl`は自動追加しません。
Remote WSLからWindows Excelを使う場合は、既定シェルが対話的ログイン時に読み込む
起動設定（Bashでは該当する`~/.bash_profile`・`~/.bash_login`・`~/.profile`）に
`export XLFLOW_WSL=1`を設定してください。変更後はリモートのVS Codeサーバーを再起動します。
一時的なターミナルのexportや拡張ホストの再読み込みだけでは不十分です。
[公式の拡張ホスト環境設定](https://code.visualstudio.com/docs/remote/troubleshooting#_configure-the-environment-for-the-remote-extension-host)も参照してください。
コマンド単位ではターミナルで`xlflow push --wsl`・`xlflow run Main.Run --wsl`を使い、
今回だけローカル実行する場合は`--wsl=false`を指定します。両方のCLIと`/mnt/<drive>`の共有パスは
Windows委譲時だけ必要です。言語サーバーとソース専用処理はローカルのままです。
