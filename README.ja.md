<p align="center">
    <img width="600" alt="xlflow logo" src="docs/images/logo.png" />
</p>

<p align="center">
  <em>Excel VBA development, rebuilt for CLI-first humans and AI agents.</em>
</p>

<p align="center">
  <a href="https://harumiweb.github.io/xlflow/">公式ドキュメントサイト</a>
</p>

<p align="center">
  <a href="README.md">English</a>
  |
  <a href="README.ja.md">日本語</a>
  |
  <a href="README.zh-CN.md">简体中文</a>
</p>

<div align="center">
  <a href="https://buymeacoffee.com/harumi" target="_blank">
    <img
      src="https://cdn.buymeacoffee.com/buttons/v2/default-yellow.png"
      alt="Buy Me A Coffee"
      height="50"
    >
  </a>
</div>

<br>

<div align="center">

![GitHub Release](https://img.shields.io/github/v/release/harumiWeb/xlflow?include_prereleases) ![WinGet Package Version](https://img.shields.io/winget/v/HarumiWeb.Xlflow) ![Scoop](https://img.shields.io/scoop/v/xlflow?bucket=https%3A%2F%2Fgithub.com%2FharumiWeb%2Fscoop-bucket) ![GitHub License](https://img.shields.io/github/license/harumiWeb/xlflow) ![GitHub Downloads (all assets, all releases)](https://img.shields.io/github/downloads/harumiweb/xlflow/total) ![VS Marketplace](https://vsmarketplacebadges.dev/version-short/harumiweb.xlflow-vscode.svg)
![GitHub go.mod Go version](https://img.shields.io/github/go-mod/go-version/harumiWeb/xlflow) [![GitHub Sponsors](https://img.shields.io/badge/GitHub%20Sponsors-Sponsor-EA4AAA?logo=githubsponsors&logoColor=white)](https://github.com/sponsors/harumiWeb)

</div>

# :surfing_man: xlflow

**xlflow** は、AIエージェント時代のための Excel VBA 開発フレームワークです。Windows、ネイティブ Linux、ネイティブ macOS に対応し、VBA をソースファイルとしてバージョン管理できます。

ネイティブ Linux と macOS では、対応する保存済みの `.xlsm` を Excel のインストールなしで扱えます。閉じたブックから VBA を抽出し、ソースを編集して静的に検証したあと、作業コピーに書き戻すか、別のマクロ有効ブック（`.xlsm`）として出力できます。[ネイティブ Linux (x86-64) のインストール手順](#ネイティブ-linux-x86-64)を参照してください。

Windows デスクトップ版 Excel があれば、Excel 上の `.xlsm`、`.xlam`、`.xlsb` の操作や、VBE での VBA のコンパイル、マクロの実行とテストもコマンドラインから行えます。

![Ai-Driven Development](docs/images/ai-drive-develop.gif)

> [!TIP]
> xlflow は Excel を置き換えるツールではありません。Excel VBA の周囲に CLI ベースの開発ハーネスを用意し、人間・スクリプト・AIエージェントが扱いやすい形にするためのツールです。

## デモ

これらの [サンプル](example) は xlflow を使用して僅かな自然言語指示のみでAIエージェントによって作成されました。

<table>
  <tr>
    <td align="center" width="50%">
      <img src="docs/images/gen-qrcode.png" alt="generate qrcode" width="100%">
      <sub>セル色表現で QRコードを生成して Excel に表示するマクロ</sub>
    </td>
    <td align="center" width="50%">
      <img src="docs/images/tetris.gif" alt="tetris" width="100%">
      <sub>Excel 上でテトリスをプレイできるマクロ</sub>
    </td>
  </tr>
  <tr>
    <td align="center" width="50%">
      <img src="docs/images/space-invader.gif" alt="space invader" width="100%">
      <sub>ユーザーフォーム上でスペースインベーダーをプレイできるマクロ</sub>
    </td>
    <td align="center" width="50%">
      <img src="docs/images/calendar-picker.png" alt="calendar picker" width="100%">
      <sub>リッチなカレンダーピッカー</sub>
    </td>
  </tr>
  <tr>
    <td align="center" width="50%">
      <img src="docs/images/legal_viewer.jpg" alt="legal viewer" width="100%">
      <sub>法令データ検索ツール</sub>
    </td>
    <td align="center" width="50%">
      <img src="docs/images/maze-big.gif" alt="maze chase" width="100%">
      <sub>パックマン風ゲーム</sub>
    </td>
  </tr>
</table>

---

## なぜ xlflow が必要か

従来の VBA 開発は、Excel 画面と Visual Basic Editor に強く依存しています。
小さな手作業の修正であれば問題ありませんが、ソース管理、テスト、差分確認、AIエージェントによる修正、再現可能な実行を考えると扱いづらくなります。

| 通常の VBA 開発でつらいこと                                       | xlflow でできること                                           |
| ----------------------------------------------------------------- | ------------------------------------------------------------- |
| VBA コードが `.xlsm` / `.xlam` / `.xlsb` の中に閉じ込められている | `.bas` / `.cls` / `.frm` としてエクスポート・インポートできる |
| UserFormを宣言的に扱えない                                        | `xlflow form build` で yaml 定義から UserForm を生成できる    |
| 実行エラーの場所や原因が分かりにくい                              | 構造化エラー、診断情報、debug log を返せる                    |
| workbook の変更をレビューしにくい                                 | セル値、数式、シート、VBA ソースの差分を確認できる            |
| AIエージェントが Excel UI を安全に操作しにくい                    | CLI コマンドと安定した JSON 出力を提供できる                  |

```text
pull → fmt → edit → push → lint → test/run → inspect
```

---

## できること

| 領域                                            | 機能                                                                                                                            |
| ----------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------- |
| ソース管理                                      | 標準モジュール、クラスモジュール、UserForm、Workbook / Worksheet モジュールをエクスポート・インポート                           |
| 実行                                            | CLI から型付き引数つきでマクロを実行                                                                                            |
| テスト                                          | VBA のテスト手続きを検出して実行                                                                                                |
| フォーマット                                    | `.bas` / `.cls` ソースファイルに対する保守的で非破壊な VBA フォーマット                                                         |
| lint                                            | `Option Explicit` 不足、`Select` / `Activate`、広すぎるエラー処理、暗黙の Variant、Public module field、対話的処理を検出        |
| デバッグ                                        | terminal log と runtime diagnostic を収集                                                                                       |
| 差分確認                                        | workbook のセル値、数式、シート構成、VBA ソース差分を比較                                                                       |
| AIエージェント連携                              | 安定した JSON を返し、Codex / Claude / Cursor / Gemini / GitHub Copilot 風ワークフローなどに使わせるための Skill をインストール |
| LSPサーバー                                     | 入力補完、定義ジャンプ、リアルタイム診断などを提供                                                                              |
| [VS Code 拡張機能](editors/vscode/README.ja.md) | xlflowのあらゆる操作をGUI化し、LSPサーバーを利用した優れた開発体験                                                              |

> [!IMPORTANT]
> VBE での VBA コンパイルとマクロ実行には Windows デスクトップ版 Excel が必要です。Windows 上の xlflow は `.NET` bridge を介して **Microsoft Excel + COM** を使用します。WSLでは`--wsl`または`XLFLOW_WSL=1`を指定した場合だけWindows側へ委譲します。

---

## VS Code 拡張機能

xlflowは人間にとっても最も優れたExcelVBAマクロ開発ツールを目指し、VS Code拡張機能も提供しています。
拡張機能では、xlflow CLIが提供する主要操作の大部分をGUIから呼べるようにします。

また、LSPサーバーとの連携によって**エディタ編集中の型推論に基づく入力補完、定義ジャンプ、リアルタイム診断**など人が手でコードを書く際に有用な機能を提供します。

[Visual Studio Marketplace](https://marketplace.visualstudio.com/items?itemName=harumiWeb.xlflow-vscode) からインストールすることができます。

![Demo](/editors/vscode/images/demo.gif)

> [!IMPORTANT]
> xlflow 拡張機能はあくまで xlflow CLI をGUIから呼び出すラッパーです。
> 使用する場合は xlflow CLI も同時にインストールする必要があります。

### UserForm Designer

VSCode 拡張機能では、UserForm Designer も提供しています。
ユーザーはVBEを開くことなく、VSCode上でUserFormを視覚的に作成・編集することができます。
また、内部では、UserFormの状態をyaml形式で保存しているので、**AIエージェントとの共同編集も可能**です。

![UserForm Designer](/editors/vscode/images/userform_designer.gif)

---

## 動作要件

| 動作環境                                 | ワークフロー                                                                                                                       |
| ---------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------- |
| Windows / Linux / macOS                  | Excel なしで、対応する保存済みの `.xlsm` 内の VBA を抽出、編集、静的検証、書き戻し。Windows では `file` バックエンドを使用します。 |
| Windows + デスクトップ版 Microsoft Excel | Excel 上のブックの操作、Excel 経由のプロジェクト作成、VBE での VBA のコンパイル、マクロの実行とテスト。                            |

Windows Excel を使うワークフローでは、.NET bridge（`auto` または `dotnet`）を介して Excel COM を利用します。レガシー PowerShell bridge は v0.16.0 で削除されました。

> [!WARNING]
> Excel 経由で VBA を扱うコマンドを使用する場合は、Excel の **トラスト センター → マクロの設定** で **VBA プロジェクト オブジェクト モデルへのアクセスを信頼する** を有効にしてください。
>
> ![Excelのトラストセンター設定でVBAプロジェクトオブジェクトモデルへのアクセスを信頼する設定を有効にする画面](docs/images/trust_setting.ja.png)

`lint`、`fmt`、`formulas pull`、`diff` の一部、Go のユニットテストは Excel なしで実行できます。

---

## インストール

[ネイティブ macOS](#ネイティブ-macos-arm64x86_64)、[ネイティブ Linux (x86-64)](#ネイティブ-linux-x86-64)、[Windows](#windows-クイックインストール)、[Windows Excel と組み合わせる WSL](#wsl-で開発する) から選んでください。

### ネイティブ Linux (x86-64)

インストーラーは GitHub の最新リリースの公開 URL から標準アセットを取得し、アーカイブのチェックサムを検証して、既定で `~/.local/bin` にインストールします。

```sh
curl -fsSLo install-xlflow.sh https://harumiweb.github.io/xlflow/install.sh && sh install-xlflow.sh
export PATH="$HOME/.local/bin:$PATH"
xlflow version
```

特定のリリースをインストールするには、`sh install-xlflow.sh --version v0.38.0` を実行します。ダウンロードに失敗した場合は、インストーラーが表示するタグとアセットの直接 URL を使い、`--version` を指定して再試行するか、同じリリースのチェックサムファイルでアーカイブを手動検証してください。

GitHub API は、標準アーカイブが見つからないときに旧形式のファイル名を調べるためだけに使います。API の利用制限にかかった場合は、`GH_TOKEN`（または `GITHUB_TOKEN`）を設定し、タグを指定した再試行に `--github-auth` を追加してください。

#### VBA プロジェクトを新規作成する

空のディレクトリで実行します。

```sh
xlflow new Example --json
xlflow module new Greeting --type standard --json
# src/modules/Greeting.bas を編集します。
xlflow lint --json
xlflow push --backend file --json
xlflow pack --blank --out Deliverable.xlsm --json
```

`new` は `xlflow.toml`、UTF-8 の VBA ソース、ひな形の VBA を組み込んだ `build/Example.xlsm` を作成します。名前を省略すると `build/Book.xlsm` になります。VBA プロジェクトの既定コードページは 1252 です。日本語の VBA テキストには `xlflow new Example --code-page 932 --json` を使います。

`push` は作業コピーを更新します。`pack --blank` はシートが 1 枚の別ブックを出力します。手作業で blank pack 用のソースを用意する場合は、`src/workbook/ThisWorkbook.bas` と `src/workbook/Sheet1.bas` を使います。ドキュメントモジュールはファイル名で識別されます。出力を確認するには、別の空のディレクトリで `xlflow init /path/to/Deliverable.xlsm --json` を実行して VBA を取り出します。

#### 保存済みブックの VBA を編集する

対応する `.xlsm` を閉じてから、新しいディレクトリに置いてください。`Existing.xlsm` を実際のファイル名に置き換えて実行します。

```sh
xlflow init Existing.xlsm --json
```

`init` は元のブックをそのまま残し、`build/Existing.xlsm` に作業コピーを作成して、VBA を `src/` に抽出します。`src/` 内のファイルを編集し、ソースを検証します。

```sh
xlflow lint --json
```

- `xlflow push --json` で、既定の `file` バックエンドを使って作業コピーを更新します。
- `xlflow pack --out Deliverable.xlsm --json` で、作業コピーを変更せずに別のブックを出力します。

VBE でのコンパイルとマクロ実行は、出力したブックを Windows デスクトップ版 Excel で開いて確認します。対応する入力や確認手順は、[Linux の保存済みブック向けクイックスタート](vitepress/guides/linux-saved-workbook.md) または `xlflow docs show linux-saved-workbook` を参照してください。

### ネイティブ macOS (arm64/x86_64)

macOS 15 以降で Linux と共通のローカル file バックエンドを使います。
Mac 対応は未リリースです。`xlflow_darwin_arm64.tar.gz` または
`xlflow_darwin_x86_64.tar.gz` を含む公開タグを選んでください。
POSIX インストーラは OS/CPU を判定し、`checksums-darwin.txt` を検証します。
更新も同じスクリプトで行います。配布バイナリに Excel/.NET/Go/Homebrew は不要です。

[Mac の導入・署名・ファイル操作](vitepress/ja/macos.md)を参照してください。

PR では Intel macOS で実行検証し、arm64 は実行せずクロスビルドします。
公開前には両アーキテクチャのネイティブ候補受入が必須です。
[macOS CI 契約](docs/specs/macos-ci-acceptance.md)を参照してください。
署名は ad-hoc のみで Developer ID 公証はありません。Gatekeeper の案内に従い、
由来と digest を確認してください。書き込み前に Excel を閉じてください。
Mac Excel の open-state 検出と別ホストの共有 volume 排他は保証しません。
VBA 実行とライブ UserForm build には Windows Excel が必要で、Mac での
`--backend excel` と WSL opt-in は明示的に失敗します。

### Windows クイックインストール

```powershell
irm https://harumiweb.github.io/xlflow/install.ps1 | iex
```

### Uninstall

PATH entry と `%LOCALAPPDATA%\xlflow` 配下のインストールを削除する場合は、同じ script を file 実行で使います。

```powershell
irm https://harumiweb.github.io/xlflow/install.ps1 -OutFile .\install.ps1
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Action uninstall
```

### winget

```powershell
winget install HarumiWeb.Xlflow
```

既存のインストールを更新する場合:

```powershell
winget upgrade HarumiWeb.Xlflow
```

> [!NOTE]
> winget は manifest を upstream へ提出して承認されるまで、GitHub Release より反映が遅れる場合があります。
> 最新 release をすぐに使いたい場合は installer script、Scoop、または GitHub Releases の ZIP を使ってください。

### Scoop

```powershell
scoop bucket add harumiweb https://github.com/harumiWeb/scoop-bucket
scoop install xlflow
```

### GitHub Releases

Windows/Linux x64 と macOS arm64/x86_64 のバイナリは、各プラットフォームの資産を含む release から取得できます。

[https://github.com/harumiWeb/xlflow/releases](https://github.com/harumiWeb/xlflow/releases)

> [!IMPORTANT]
> Excel 経由のコマンドには、Windows 上の **Microsoft Excel**、Excel COM automation、**VBA プロジェクト オブジェクト モデルへのアクセスを信頼する** 設定が必要です。
> Windows 向け release ZIP には `xlflow.exe` と `xlflow-excel-bridge.exe` の両方が含まれます。Workbook command は `auto` mode で同梱の `.NET` bridge を使います。
> Linux x64 アーカイブの CLI は、ネイティブ Linux での保存済みファイル操作と WSL フロントエンドに対応します。Windows `.NET` bridge は Windows アーカイブに同梱されています。

> [!WARNING]
> `xlflow-excel-bridge.exe` は PowerShell execution policy の影響を受けませんが、AppLocker、WDAC、Defender / EDR policy、antivirus reputation、unsigned executable rule などでブロックされる可能性はあります。公開している checksum と GitHub attestation で確認できるのは artifact の integrity と provenance であり、Windows の Authenticode signing ではありません。

ダウンロードした ZIP は、公開されている `checksums.txt` と照合して SHA256 を確認できます。

```powershell
Get-FileHash .\xlflow_windows_x86_64.zip -Algorithm SHA256
certutil -hashfile .\xlflow_windows_x86_64.zip SHA256
```

表示された SHA256 が `checksums.txt` 内の `xlflow_windows_x86_64.zip` の値と一致することを確認してください。

> この確認で分かるのは、ダウンロードしたファイルが公開された checksum file と一致していることです。配布者の本人性を証明するものではなく、Windows の Authenticode signing の代替でもありません。

GitHub CLI では、GitHub Actions provenance attestation も検証できます。

```powershell
gh attestation verify .\xlflow_windows_x86_64.zip --repo harumiWeb/xlflow
```

> この検証で分かるのは、release artifact に対する GitHub artifact attestation が存在し、検証できることです。Windows の publisher certificate による Authenticode signing を意味するものではありません。

### Go install

```bash
go install github.com/harumiWeb/xlflow/cmd/xlflow@latest
```

`go install` は Go 環境に設定された module mirror や checksum database へアクセスすることがあります。source checkout からの開発や CI では、`go.mod` に書かれた Go version を正式サポート toolchain の source of truth としてください。リポジトリの CI / release workflow もその値から Go を解決します。

> [!WARNING]
> `go install` で入るのは `xlflow` 本体だけです。Windows の release ZIP に含まれる `.NET` bridge sidecar `xlflow-excel-bridge.exe` はインストールされません。
> Windows release archive には `.NET` bridge sidecar が含まれます。Source checkout では `xlflow.exe` と `xlflow-excel-bridge.exe` の両方を入れるために `task install` を使ってください。

インストール後、次のコマンドで確認できます。

```bash
xlflow version
xlflow --help
```

開発中のリポジトリから直接実行する場合:

```bash
go run ./cmd/xlflow --help
```

Taskfile を使用している場合:

```bash
task run -- --help
```

---

## WSL で開発する

共通のクロスホストleaseを使うため、両方のCLIとWindows bridgeを同時に更新してください。
共有ドライブ操作には`<drive>:\.xlflow-coordination-v1`へのアクセス権が必要です。
異常終了で残ったtokenは、両ホストの対象writerを停止してからoffline復旧します。
旧バイナリ、UNC・独自の共有マッピング、非ASCII文字の大小文字aliasは非対応です。
[共有ファイルの排他と復旧](vitepress/ja/shared-file-coordination.md)も参照してください。

LinuxはWSL・WSL由来のコンテナを含め、既定でローカルのfileワークフローを使います。
`new`、`init`、`pull`、`push`、`pack`は、対応する保存済み`.xlsm`をWindows版xlflow・Excel・interopなしで扱えます。
`/home`など通常のLinuxパスも利用できます。file操作の検証は構造検証であり、VBEコンパイル・マクロ実行にはWindows Excelが必要です。

WSLからWindows Excelを使う場合は、WindowsとLinuxの両方にxlflowをインストールし、WSL interopを有効にして、共有プロジェクトを`/mnt/<drive>/...`に置きます。

```bash
curl -fsSL https://harumiweb.github.io/xlflow/install.sh | sh
cd /mnt/c/dev/my-vba-project
xlflow doctor --wsl --json
xlflow push --wsl
xlflow run Main.Run --wsl
```

Excelセッション全体で委譲する場合は、環境変数で明示的に有効化します。

```bash
export XLFLOW_WSL=1
xlflow session start --json
xlflow push --fast --session --no-save --json
xlflow run Main.Run --session --json
xlflow save --session --json
xlflow session stop --json
xlflow push --wsl=false --json  # 今回だけローカルfileバックエンド
unset XLFLOW_WSL
```

グローバルフラグ`--wsl`はコマンドの前後に指定できます。CLIの明示値が環境変数に優先し、`--wsl=false`で今回だけ委譲を無効化できます。
`XLFLOW_WSL`は`1`・`0`・未設定を受け付け、その他はCLIで上書きしなければエラーです。
Windows本来の既定動作は変わりません。native Windows・通常のLinuxで`--wsl`を要求するとエラーになります。
ソース専用コマンドはローカルのままです。ローカルfile利用に自動委譲の警告やinterop確認は追加しません。

実行先とバックエンドは独立しています。`push --wsl`はWindowsの既定Excelバックエンド、
`push --wsl --backend file`はWindowsのfileバックエンドを使います。`--backend excel`だけでは委譲しません。
明示委譲が失敗してもローカルへフォールバックしません。Windowsの実行ファイルを検出できない場合は`XLFLOW_WINDOWS_EXE`に`.exe`のパスを指定します。
`/mnt/<drive>`制限は委譲時だけに適用され、`/home`はローカルで利用できます。

ローカルの`doctor --json`と`capabilities --json`は、ローカル実行とWindows interop未確認を報告します。
Windows Excelの診断には`doctor --wsl --json`を使い、Windowsでworkbookを開けることも確認する場合は`--workbook`を追加します。
Excelの状態が不確かな場合は復旧手順に従ってください。

---

## クイックスタート

以下の手順では Windows Excel を使います。ネイティブ Linux で保存済みの `.xlsm` を編集する場合は、[ネイティブ Linux (x86-64)](#ネイティブ-linux-x86-64) を参照してください。

### 1. プロジェクトを作成または初期化する

新しい xlflow プロジェクトと macro-enabled workbook を作成します。

```bash
xlflow new Book.xlsm
```

`new` は scaffold した VBA module を新しい workbook へ自動 `push` するため、その後の `pull` でも同じ初期状態から始められます。

既存の Excel ブックから始める場合は `init` を使用します。

```bash
xlflow init Book.xlsm
```

`init` はコピーした workbook から `src/` へ自動 `pull` するため、追加の bootstrap `pull` なしでそのまま source 編集を始められます。

AI エージェント向けの Skill も同時にインストールする場合:

```bash
xlflow new Book.xlsm --with-skill --agent codex
```

interactive な `xlflow new` / `xlflow init` では welcome banner を表示し、最新 GitHub Release を GitHub Releases API で確認することがあります。このリクエストを今回だけ止めたい場合は `--no-update-check`、環境全体で止めたい場合は `XLFLOW_NO_UPDATE_CHECK=1` を使ってください。

### 2. Excel automation 環境を確認する

```bash
xlflow doctor --json
```

> [!TIP]
> `doctor` はデフォルトでは軽量診断です。設定済み workbook を開けることまで確認したい場合は `xlflow doctor --workbook --json` を実行してください。
>
> `pull` / `push` / `run` / `test` が Excel、COM、bridge、VBIDE、または workbook open 設定の問題で失敗する場合は、まず `doctor` を実行してください。

### 3. VBA をソースファイルとして取り出す

```bash
xlflow pull --json
```

エクスポートされた `.bas` / `.cls` / `.frm` は `src/` 配下に出力されます。
folder mode が有効な場合、各 source root 配下のネストしたディレクトリは `push` 時に Rubberduck 互換の `@Folder(...)` annotation へマッピングされます。
通常のエディタや AI エージェントで編集できます。

### 4. 編集したソースを workbook に反映する

```bash
xlflow push --json
```

### 5. マクロを検出して実行する

```bash
xlflow macros --json
xlflow run Main.Run --json
```

無人実行では headless mode を推奨します。

```bash
xlflow run Main.Run --headless --json
```

マクロが `XlflowUI.MsgBox` や `XlflowUI.InputBox` を使う場合は、scripted response を渡すことで headless のまま実行できます。JSON stdout を壊さずにダイアログ解決の様子をターミナルへリアルタイム表示したい場合は `--ui-stream` を付けてください。

```bash
xlflow run Main.Run --headless --msgbox confirm-save=yes --inputbox customer-name=fallback-user --ui-stream --json
```

`--ui-stream` は `xlflow: ui kind=msgbox id=confirm-save source=default result=yes` のような行を stderr に出力します。InputBox の値は既定で redact され、`--ui-stream` を有効にした実行では最終 JSON 結果にも同じダイアログイベントが top-level の `ui.events` として含まれます。

ファイル選択、MsgBox、UserForm などを人間が操作する場合は interactive mode を使用します。

```bash
xlflow run Main.Run --interactive --timeout 5m --json
```

### 6. lint と test を実行する

```bash
xlflow lint --json
xlflow test --json
```

テストが `XlflowUI` を使う場合も、同じ response flag と realtime stream を使えます。

```bash
xlflow test --msgbox test-confirm=ok --inputbox test-user=alice --ui-stream --json
```

---

## よく使うワークフロー

### AIエージェントに VBA を編集させる

#### Skill をインストールする

AIエージェントに xlflow を使って VBA を編集させる場合、xlflow が提供している **Skill** をエージェントの環境にインストールすることを推奨します。

```bash
xlflow skill install
```

プロジェクトの立ち上げと同時にインストールすることもできます。

```bash
xlflow new Book.xlsm --with-skill
```

スキルを`vercel-labs/skills`などのマネージャーで管理したい場合などは以下のようにスキルをインストールしてください。

```bash
npx skills add harumiWeb/xlflow/internal/agentskill/templates --skill xlflow
```

#### プロジェクトを作成する

プロジェクトを作成させるところからAIエージェントに任せることもできますが、最初のプロジェクトセットアップは人間が行うことを推奨します。

```bash
xlflow new Book.xlsm --with-skill
```

#### AIエージェントに編集させる

インストールしたスキルを使って、あなたが実現したいことを自然言語で指示してください。

```bash
/xlflow VBAでセルA1に"Hello, world!"と入力するマクロを作成して
```

同梱されている xlflow skill は、headless な `XlflowUI` フローで `--ui-stream` をいつ付けるべきか、stdout の JSON をどう安全に保つか、実行後の human-readable `UI` section や JSON の `ui.events` をどう読むかもガイドします。

### 人間が Excel を操作しながら進める

人間が Excel を開いた状態で作業する場合は、`attach` で active workbook を確認できます。

```bash
xlflow attach --active --json
```

> [!NOTE]
> `attach` は安全確認用です。active workbook が `xlflow.toml` の `excel.path` と一致するかを検証します。`pull` / `push` / `run` の対象を切り替えるコマンドではありません。

Windows では `attach`、`session`、`runner`、`list forms`、`ui button`、`edit`、`new` も `auto` mode で `.NET` bridge を使います。

### GUI を含むマクロを扱う

headless 実行できるか判断する前に、GUI boundary を確認します。

```bash
xlflow inspect-gui --json
```

| 結果                                                          | 推奨される対応方法                                          |
| ------------------------------------------------------------- | ----------------------------------------------------------- |
| GUI boundary なし                                             | `xlflow run ... --headless --json`                          |
| ファイル選択、`InputBox`、modal `MsgBox`、UserForm などを検出 | `XlflowUI.MsgBox` や `XlflowUI.InputBox` を使用してください |
| GUI 処理が実処理を包んでいる                                  | core logic を引数付きの headless 手続きへ分離する           |

> [!WARNING]
> headless automation と modal な Excel UI は相性が悪いです。無人実行前に `inspect-gui` を使い、既存の `MsgBox` や `InputBox` は `XlflowUI` を使うように置き換えることを推奨します。

### 実行モードを VBA から参照する

新しく `xlflow new` で作るプロジェクトには `src/modules/Xlflow/XlflowRuntime.bas` が含まれます。`xlflow run` や `xlflow test` の実行前に、xlflow は workbook-scoped の実行モード marker を一時注入するため、VBA 側は process inspection に頼らずに分岐できます。

```vb
If XlflowRuntime.IsHeadless() Then
  Debug.Print "running unattended in " & XlflowRuntime.ModeName()
Else
  MsgBox "Running interactively"
End If
```

`run --headless` は `headless`、`run --interactive` は `interactive`、`test` は `test` に解決されます。plain `run` は、xlflow 実行プロセスの環境変数 `XLFLOW_MODE=interactive|headless|ci|agent|test` が無い限り `interactive` にフォールバックします。

---

## コマンドマップ

| コマンド            | 目的                                                                 | 代表的な使い方                                                               |
| ------------------- | -------------------------------------------------------------------- | ---------------------------------------------------------------------------- |
| `new`               | 新しい xlflow プロジェクトと `.xlsm` workbook を作成                 | `xlflow new Book.xlsm`                                                       |
| `init`              | 既存 workbook から xlflow プロジェクトを初期化                       | `xlflow init Book.xlsm`                                                      |
| `doctor`            | Excel、COM、`.NET` bridge、VBIDE access、任意の workbook open を診断 | `xlflow doctor --workbook --json`                                            |
| `attach`            | Excel で現在 active な workbook を検証                               | `xlflow attach --active --json`                                              |
| `backup list`       | rollback 用 workbook backup を一覧表示                               | `xlflow backup list --json`                                                  |
| `pull`              | VBA component を `src/` へエクスポート                               | `xlflow pull --json`                                                         |
| `push`              | VBA source を workbook へインポート                                  | `xlflow push --json`                                                         |
| `rollback`          | 保存済み backup から workbook を復元                                 | `xlflow rollback --latest --json`                                            |
| `session`           | 高速ループ用に workbook を開いたままにする                           | `xlflow session start`                                                       |
| `status`            | プロジェクト、source、workbook、session の状態を表示                 | `xlflow status --json`                                                       |
| `save`              | session 中の workbook を保存                                         | `xlflow save --session --json`                                               |
| `recovery`          | workbook の recovery-required state を検証して解除                   | `xlflow recovery clear --json`                                               |
| `runner`            | 永続 xlflow runner marker module を管理                              | `xlflow runner install --json`                                               |
| `process`           | ローカル Excel プロセスの管理 (一覧表示、終了)                       | `xlflow process list --json`                                                 |
| `macros`            | 実行可能な macro entrypoint を検出                                   | `xlflow macros --json`                                                       |
| `list forms`        | workbook の UserForm と想定 source path を列挙                       | `xlflow list forms --json`                                                   |
| `form snapshot`     | Designer UserForm state を JSON/YAML spec に保存                     | `xlflow form snapshot UserForm1 --out src/forms/specs/UserForm1.yaml --json` |
| `form build`        | 保存済み spec から Designer-backed UserForm を作成                   | `xlflow form build src/forms/specs/UserForm1.yaml --json`                    |
| `form export-image` | runtime UserForm を PNG 画像として出力                               | `xlflow form export-image UserForm1 --out artifacts/UserForm1.png --json`    |
| `run`               | CLI から macro を実行                                                | `xlflow run Main.Run --json`                                                 |
| `export-image`      | worksheet range を PNG 画像として出力                                | `xlflow export-image --sheet QR --range A1:AE31 --json`                      |
| `edit`              | live session workbook を準備・調整用に変更する                       | `xlflow edit cell --sheet Input --cell B2 --value ABC123 --session --json`   |
| `test`              | VBA test を実行                                                      | `xlflow test --json`                                                         |
| `diff`              | workbook 内容と任意の VBA source を比較                              | `xlflow diff before.xlsm after.xlsm --json`                                  |
| `inspect`           | 保存済み workbook snapshot または明示的な live session 状態を確認    | `xlflow inspect range --sheet Result --address A1:F20 --session --json`      |
| `lint`              | VBA source を lint                                                   | `xlflow lint --json`                                                         |
| `fmt`               | VBA source を保守的にフォーマット                                    | `xlflow fmt --write --json`                                                  |
| `encoding`          | 管理対象 VBA source の encoding を検証・変換                         | `xlflow encoding check --json`                                               |
| `analyze`           | Excel を開かず runtime-risk pattern を解析                           | `xlflow analyze --json`                                                      |
| `check`             | `lint` / `analyze` / `doctor` をまとめて実行                         | `xlflow check --keepalive --json`                                            |
| `inspect-gui`       | GUI interaction boundary を検出                                      | `xlflow inspect-gui --json`                                                  |
| `skill install`     | AI エージェント向け Skill をインストール                             | `xlflow skill install --agent codex`                                         |
| `version`           | インストール済み xlflow の build metadata を表示                     | `xlflow version`                                                             |

---

## コマンド詳細

各コマンドの詳しい挙動、オプション、JSON 出力、トラブルシューティングはドキュメントサイトへ移しました。

- [Command reference](https://harumiweb.github.io/xlflow/commands/)
- [JSON output](https://harumiweb.github.io/xlflow/reference/json-output)
- [Configuration](https://harumiweb.github.io/xlflow/reference/config-file)
- [Troubleshooting](https://harumiweb.github.io/xlflow/reference/troubleshooting)

README は概要と最短導線に絞り、詳細はドキュメントサイトを参照してください。

---

## 設定ファイル

xlflow はプロジェクトルートの `xlflow.toml` を読み込みます。

```toml
# プロジェクトの識別情報およびエントリポイント
[project]
# 出力メッセージで使用するプロジェクト名。省略時はワークブックのベース名が使用されます。
name = "Book"
# xlflow run実行時にマクロが指定されなかった場合に呼び出されるデフォルトのマクロ。
entry = "Main.Run"

# Excelの自動化設定
[excel]
# ワークブックへのパス。プロジェクトルートからの相対パス、または絶対パスで指定します。
path = "build/Book.xlsm"
# 自動化中にExcelアプリケーションのウィンドウを表示するかどうか。
visible = false
# Excelの警告ダイアログ（上書き確認など）を抑制します。
display_alerts = false
# Excel bridge mode。指定可能な値は "auto" と "dotnet" です。
bridge = "auto"

# ソースツリーのディレクトリ
[src]
# 標準モジュール（.bas）用のディレクトリ。
modules = "src/modules"
# クラスモジュール（.cls）用のディレクトリ。
classes = "src/classes"
# ユーザーフォーム（.frm）ファイル用のディレクトリ。
forms = "src/forms"
# ワークブックのドキュメントモジュール用テキストのディレクトリ。
workbook = "src/workbook"

# VBEコンポーネントのフォルダサポート（Rubberduckスタイル）
[vba]
# @Folder("A.B") アノテーションとネストされたソースパスを有効にします。
folders = true
# push実行時にxlflowが @Folder アノテーションをどのように扱うか。
# 指定可能な値: "update", "preserve", "ignore"
#   "update"    – ソースディレクトリのレイアウトに基づいて書き換えます。
#   "preserve"  – 既存のアノテーションをそのまま保持します。
#   "ignore"    – フォルダアノテーションの読み書きを無効にします。
folder_annotation = "update"
# ソースパスに基づいてデフォルトのフォルダアノテーションを自動的に割り当てます。
default_component_folders = true

# オプションのErl計測。有効にすると、push時の一時インポートコピーにのみ
# 行番号を付与し、追跡対象のソースは番号なしのまま維持します。
# [vba.line_numbers]
# enabled = true

# ユーザーフォームのソースモード
[userform]
# ユーザーフォームのコードビハインドがソースツリーのどこに配置されるか。
# 指定可能な値: "frm", "sidecar"
#   "frm"     – コードはエクスポートされた .frm ファイル内に保持されます。
#   "sidecar" – コードは src/forms/code/<フォーム名>.bas に分離されます。
code_source = "sidecar"

# テンプレート pack は省略した UserForm を既定で保持します。
# "source" は省略フォームを削除し、canonical spec を必須にします。
[pack]
userform_topology = "template"

# リリース用ビルドのソースフィルタリング。これは `build` のみに適用され、
# `push` と `pack` では常にソースツリー全体が使用されます。
[build]
# `xlflow build` から除外するプロジェクトルート相対のdoublestar glob。
exclude = [
  "src/modules/Tests/**",
  "src/modules/Xlflow/XlflowAssert.bas",
]

# procedureの複雑度メトリクス。
[metrics]
# メトリクス収集から除外するプロジェクトルート相対のdoublestar glob。
exclude = []

# 0はその閾値を無効化し、正の値は厳密な上限値として扱われます。
[metrics.thresholds]
cyclomatic_complexity = 0
max_nesting_depth = 0
statement_count = 0
source_line_count = 0
branch_count = 0
loop_count = 0
goto_count = 0
exit_point_count = 0
parameter_count = 0
byref_parameter_count = 0
local_variable_count = 0
call_fan_out = 0

# オプションのhotspotランキング。top-Nまたはスコア閾値が0の場合は無効です。
[metrics.hotspots]
procedure_top_n = 0
module_top_n = 0
procedure_score_threshold = 0
module_score_threshold = 0

# 自動バックアップ保持はデフォルトで無効です。セクションのコメントを外し、enabled = true にすると、
# 設定されたワークブックに対するバックアップ生成を伴うpushとrollbackの成功後に、古いメタデータ付き
# バックアップを削除します。
# [backup.retention]
# enabled = false
# max_count = 20
# max_age_days = 30
# min_keep = 5
# max_total_size_mb = 2048

# VBA formatterの設定
[fmt]
# xlflow fmtで安全な二項演算子の前後の空白を正規化します。
operator_spacing = true
# xlflow fmtで安全なVBA宣言の空白を正規化します。
declaration_spacing = true
# VBAキーワードの大文字・小文字を正規化します。
keyword_casing = true
# 既知のVBA/Excel/Office組み込み識別子の大文字・小文字を正規化します。
builtin_casing = true

# source-preflight診断のwaiver
[preflight]
# ここで許可した診断も表示されますが、source-preflightをブロックする効果だけを
# 解除します。Excel/VBEのコンパイルが失敗する可能性は残ります。
allowed_diagnostics = []

# 静的解析ルール
[lint]
# 診断 ID で特定の lint ルールを無効化します。
#
# 例:
# disabled_rules = [
#   "VB006", # このレガシープロジェクトでpublicなモジュールフィールドを許可します。
# ]
disabled_rules = []

# VB020（未使用ローカル変数）の警告はデフォルトで有効です。
# スクラッチ用ローカル変数を意図的に残すプロジェクトでは disabled_rules に "VB020" を追加します。
#
# プロジェクト全体に適用するオプションのlintルールです。callback中心または
# workbook駆動のVBAではノイズになりやすいため、デフォルトでは無効です。
# 個別の設定のコメントを外して有効化してください。
# detect_scope_shadowing = true # VB018
# detect_unused_private_procedures = true # VB021
# detect_nested_with_ambiguity = true # VB027
# detect_empty_if = true # VB067
# ... (VB068-VB092 および競合注意; 生成される xlflow.toml を参照)

# Note: VB084 (detect_redundant_step_one) と VB085 (require_explicit_step) は
# For Step 句について相反するポリシーを表すため、同時には有効化しません。

# オプションのprocedure名定数チェック（VB044）。
# [lint.procedure_name_constant]
# enabled = true
# constant_name = "PROCEDURE_NAME"

# runtime-risk analyzerルール
[analyze]
# 診断 ID で特定の analyzer ルールを無効化します。
#
# 例:
# disabled_rules = [
#   "VBA205", # このレガシープロジェクトでactive worksheet依存を許可します。
# ]
disabled_rules = []

# この正規化された http://host[:port] のorigin完全一致allowlistは、VBA246の
# plain_http_credentials 検出だけを抑制します。HTTPリクエストを許可するものではなく、
# credentials_in_url、authorization_logging、TLS/証明書、sensitive_module_constant、
# download_and_execute の検出は抑制しません。
development_http_origins = []

# オプションのdataflow対応 analyzerルールはデフォルトで無効です。
# FunctionおよびProperty Getのreturn pathを検査するには、次の設定のコメントを外してください。
# detect_function_return_path = true # VBA210

# その他のオプション analyzer ルール（コメント形式の候補。診断カタログも参照）:
# detect_dictionary_collection_guard = true # VBA207
# ... (VBA213, VBA240, VBA242-VBA243, VBA248, VBA253-VBA275, VBA277-VBA282 の opt-in ルールと
# 競合注意; 生成される xlflow.toml を参照)

# Note: detect_implicit_byref_parameters (VBA273) と
# detect_redundant_byref_modifiers (VBA277) は相反する ByRef スタイルポリシーを
# 表すため、両方を有効化すると設定検証に失敗します。
```

`project.entry` は `xlflow run` の macro 名を省略した場合に使われます。

対話前提の project で `UserForm` やダイアログを意図的に使う場合は、`[lint].disabled_rules = ["VB007"]` にすると `VB007` 警告を抑止できます。これは lint だけに効き、`xlflow run --headless` の GUI 境界チェックは引き続きブロックします。`forbid_interactive_input = false` のような従来の per-rule boolean も互換性のため受け付けますが、非推奨です。

typographic quote、C-style quote escape、閉じられていないまたは対応がずれた procedure、行継続 `_` の空白不足を検出する構文安全 lint は常に有効です。`push` や `run` が Excel を開く前に VBE compile dialog を防ぐためのルールです。

analyzer ルールは `[analyze].disabled_rules = ["VBA205"]` のように無効化できます。`VBA101` から `VBA106` までの analyzer 診断は常に有効です。

---

## xlflow 専用組み込みモジュール

xlflow 固有の VBA 実行時依存を含めない場合は `xlflow new Standalone --plain` を使います。
通常のディレクトリと設定、標準 VBA の `Main.Run` を保ち、補助モジュールとそれに依存するサンプル／テストを省きます。
lint、format、解析、LSP、同期、build、pack の対応範囲は従来どおりです。
永続的なモードは保存せず、pull／push／build／pack が不在の補助モジュールを自動導入することもありません。
後から `xlflow module install` で明示的に追加できます。[単独 VBA の例](examples/standalone-vba/README.md)も参照してください。

`--plain` を付けずに作成した新しい project では、workbook 側 helper module として

- `src/modules/Xlflow/XlflowRuntime.bas`
- `src/modules/Xlflow/XlflowUI.bas`
- `src/modules/Xlflow/XlflowDebug.bas`
- `src/modules/Xlflow/XlflowAssert.bas` が scaffold されます。

各モジュールの目的は次の通りです。

- `XlflowRuntime` は `interactive` / `headless` / `ci` / `agent` / `test` の実行モード分岐に使います。
- `XlflowUI` は `MsgBox`、`InputBox`、`Application.GetOpenFilename`、open `Application.FileDialog`、`Application.GetSaveAsFilename`、folder picker を包み、同じ VBA を対話実行と無人実行の両方で使えるようにします。
- `XlflowDebug` は `XlflowDebug.Log` を `xlflow run` / `xlflow test` 中のターミナルへミラーしつつ、通常の VBA Immediate Window 出力も維持します。
- `XlflowAssert` は workbook 側 test で使う assertion helper で、scalar equality、strict equality、`Null` / `Empty`、数値許容誤差、文字列、配列、`Range.Value2`、object identity を検証できます。

例:

```vb
Dim answer As VbMsgBoxResult
Dim files As Variant

answer = XlflowUI.MsgBox("confirm-save", "Save workbook?", vbYesNo + vbQuestion, "Orders")
files = XlflowUI.GetOpenFilename("source-files", MultiSelect:=True)
XlflowDebug.Log "running in", XlflowRuntime.ModeName()
```

無人実行では CLI から dialog response を与えます。

```bash
xlflow run Main.Run --headless --msgbox confirm-save=yes --filedialog get-open:source-files=C:\temp\a.txt --filedialog get-open:source-files=C:\temp\b.txt --ui-stream --json
```

headless file dialog を Cancel 扱いにしたい場合は `@cancel` を使います。

```bash
xlflow run Main.Run --headless --filedialog folder:export-dir=@cancel --json
```

既存 project に bundled helper module を導入したい場合は、bootstrap 時か後付けで次の command を使えます。

```bash
xlflow init LegacyBook.xlsm --with-module
xlflow module install --push
```

---

## AI エージェント・レビュー向けのプロジェクト構造

```bash
xlflow architecture
xlflow architecture --json
xlflow architecture --module Billing --json
```

モジュール、入口、依存関係、循環、到達可能性、hotspot、可変状態、
副作用、不確実性を一度のソース解析で取得できます。Excel や workbook は不要です。
module／path フィルターでもプロジェクト全体の解決結果と hotspot 順位を維持します。
情報提供用のレポートであり、lint・analyze・metrics の閾値を適用しません。
詳細は [architecture コマンドガイド](https://harumiweb.github.io/xlflow/commands/architecture)を参照してください。

## JSON 出力

すべてのコマンドは `--json` を付けることで、AIエージェントやスクリプトから扱いやすい JSON を返します。

基本的な envelope は次の形式です。

```json
{
  "status": "ok",
  "command": "lint",
  "error": null,
  "logs": []
}
```

失敗時は `status` が `failed` になり、`error.code` と `error.message` が返ります。

```json
{
  "status": "failed",
  "command": "run",
  "error": {
    "code": "macro_failed",
    "message": "Main Err 5: inputPath is required",
    "source": "Main",
    "number": 5,
    "phase": "invoke_macro"
  },
  "logs": []
}
```

> [!TIP]
> AIエージェントや自動化スクリプトでは、`status`、`command`、`error.code`、各コマンド固有の top-level field を主な contract として扱うことを推奨します。

`workbook_recovery_required` は通常の lock contention ではなく、操作上の安全性エラーです。`xlflow status --json` の `coordination.recovery` と recovery action を確認してください。force clear は xlflow の marker だけを削除し、VBA の停止や Excel state の修復は行いません。

---

## Exit code

| Code | 意味                                                                                                       |
| ---: | ---------------------------------------------------------------------------------------------------------- |
|  `0` | 成功                                                                                                       |
|  `1` | error/unknown/空の severity の lint/analyze 診断（`check` のソース診断を含む）、macro、test などの検証失敗 |
|  `2` | CLI 引数または設定エラー                                                                                   |
|  `3` | busy/recovery state、Excel、COM、bridge などの操作・環境エラー                                             |

> [!NOTE]
> `diff` は差分が見つかった場合でも exit code `0` を返します。差分の有無は `diff.summary.total_diffs` を確認してください。
>
> lint/analyze の結果、または `check` のソース診断が warning または information の診断だけの場合、診断は出力に残したまま exit code `0` を返します。unknown または空の severity は blocking として exit code `1` を返します。

---

## License

MIT License. See [LICENSE](LICENSE).

---

## 開発環境のセットアップ

このセクションは、ソースコードから xlflow を開発する場合や、ソースのみのコマンド、Go CLI、.NET Excel ブリッジ、Excel COM ワークフローを含むローカルのツールチェーン一式が必要な場合に使用してください。

### 必要なツール

| 要件                                                       | 用途                                                                                  |
| ---------------------------------------------------------- | ------------------------------------------------------------------------------------- |
| Windows x64                                                | ワークブックベースの開発および Excel COM の完全な検証                                 |
| `go.mod` に記載された Go のバージョン                      | Go CLI のビルドおよびテスト                                                           |
| MSYS2 UCRT64 `mingw-w64-ucrt-x86_64-gcc`                   | `inspect symbols` で使用する CGO ベースの tree-sitter VBA 統合のビルド                |
| .NET SDK 8.0 以降                                          | `xlflow-excel-bridge.exe` のビルド                                                    |
| Task                                                       | `task install` などのリポジトリタスクの実行                                           |
| Microsoft Excel                                            | エンドツーエンドのワークブックコマンドおよびリリースレベルの COM 検証                 |
| VBA プロジェクト オブジェクト モデルへのアクセスを信頼する | VBA のインポート/エクスポート、コンパイル、ユーザーフォーム、実行、テストワークフロー |

`xlflow inspect symbols` は、Go CGO バインディングを通じて `tree-sitter-vba` を使用します。そのため、ソースから xlflow をビルドする際は、正常に動作する Windows C コンパイラが必須となります。古い TDM-GCC インストール環境ではなく、MSYS2 UCRT64 GCC を使用してください。

MSYS2 コンパイラをインストールします：

```powershell
winget install MSYS2.MSYS2
C:\msys64\usr\bin\bash.exe -lc "pacman -Syu --noconfirm"
C:\msys64\usr\bin\bash.exe -lc "pacman -S --noconfirm mingw-w64-ucrt-x86_64-gcc"
```

次に、UCRT64 コンパイラを選択した状態でリポジトリからビルドおよびインストールを行います：

```powershell
$env:CC = "C:\msys64\ucrt64\bin\gcc.exe"
task install
xlflow --help
xlflow version
```

もし `task install` で生成された `xlflow.exe` を実行した際に「指定された実行ファイルは、この OS プラットフォーム用の有効なアプリケーションではありません (The specified executable is not a valid application for this OS platform)」というエラーが出る場合は、現在有効な C コンパイラを確認してください：

```powershell
go env GOOS GOARCH CGO_ENABLED CC
where.exe gcc
```

このエラーは、互換性のない GCC ディストリビューション（例：`C:\TDM-GCC-64\bin\gcc.exe`）を経由して CGO がリンクされた場合に発生することがあります。壊れたバイナリを削除し、`CC` 環境変数を MSYS2 UCRT64 GCC に指定し直してから再インストールしてください：

```powershell
Remove-Item "$env:USERPROFILE\go\bin\xlflow.exe" -Force
$env:CC = "C:\msys64\ucrt64\bin\gcc.exe"
task install
```

開発中の素早い確認には、引き続き `go run` が便利です：

```powershell
go run .\cmd\xlflow --help
go run .\cmd\xlflow inspect symbols --json
go test ./...
```

### Excel COM の検証

ソースのみのテストは Excel なしでも実行可能ですが、ワークブックの自動化、VBA のインポート/エクスポート、マクロの実行、セッション、ユーザーフォーム、ブリッジに関わる変更については、実際の Windows 版 Excel による検証が必要です。リリースレベルの検証を行う前に、Excel で「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にし、`task install` を実行して `xlflow.exe` と `xlflow-excel-bridge.exe` の両方が Go の bin ディレクトリに配置されていることを確認してください。

ワークブックを用いた繰り返しのチェックには、セッションベースのワークフローを推奨します：

```powershell
xlflow session start --json
xlflow push --fast --session --no-save --json
xlflow run Main.Run --session --json
xlflow test --session --json
xlflow save --session --json
xlflow session stop --json
```
