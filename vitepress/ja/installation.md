# インストール

macOS 15 以降の arm64/Intel の導入・更新と署名の制限は [Mac ガイド](./macos)を参照してください。お使いの CPU 向け Darwin 資産を含む正式公開済みの GitHub Release を選び、該当する release がない場合は正式公開を待ってください。

> [!WARNING]
> v0.40.0 の GitHub Release と staged assets は未正式公開ですが、公開 Git tag は Go の version 解決対象であり、Windows の delete-pending reader 修正を含みません。v0.40.1 の tag 作成前は `go install ...@latest` が v0.40.0 を選ぶ可能性があります。実際の解決結果は設定された module proxy と取得可能な version に依存し、GitHub Release の draft 状態だけでは Go install の対象外になりません。

v0.38.0 以降の Linux x64 で保存済みの `.xlsm` を編集する場合は、[Linux クイックスタート](../guides/linux-saved-workbook)を参照してください。

## Homebrew（macOS と Linux）

[公式 tap](https://github.com/harumiWeb/homebrew-xlflow) は README・LICENSE・CI のみで
初期化しており、**現在 formula はなく Homebrew ではまだ導入できません。** 最初の
受け入れ済み stable v0.40.1 以降の GitHub Release 公開と、生成した tap formula PR の
CI 成功・マージ後に次を使います。

`brew trust --formula` の前に tap の `Formula/xlflow.rb` を確認してください。実行可能な Ruby formula 一つの読み込みを許可し、tap 全体や他のコマンドを承認する操作ではありません。[Homebrew の信頼設定](https://docs.brew.sh/Tap-Trust)を参照してください。

```sh
brew tap harumiweb/xlflow
brew trust --formula harumiweb/xlflow/xlflow
brew install harumiweb/xlflow/xlflow
xlflow version
```

対応は macOS 15 以降の arm64/Intel と、Homebrew 対応環境で **system glibc 2.39 以降**を
備えた Linux x86_64 です。Linux の CGO アーカイブは Ubuntu 24.04 で検証し、static/musl
バイナリではありません。Linux arm64、Alpine、旧 glibc、Windows Homebrew は対象外です。
Apple Silicon のネイティブ Homebrew は arm64、Rosetta 環境は Intel 版を選びます。

formula は公式 Release のアーカイブ URL と SHA256 を固定し、CLI・README・MIT license
だけを導入します。Go のビルドや Windows bridge の導入は行いません。Mac の署名は
ad-hoc のみで Developer ID・公証はありません。[Mac の署名・Gatekeeper](./macos)を参照してください。

更新は `brew update && brew upgrade harumiweb/xlflow/xlflow`、削除は `brew uninstall xlflow`、
tap も不要なら `brew untap harumiweb/xlflow` です。`xlflow update check --json` は確認だけで、
Homebrew 管理の CLI は Homebrew で更新します。tap は PR 審査中、GitHub Release より遅れます。
初回 formula の公開までは Linux は下記の単体インストーラーを使い、Mac は Darwin 資産の
実在する公開タグを選びます。v0.39 は Mac 向けの代替になりません。

## Linux の単体インストーラー

```sh
curl -fsSLo install-xlflow.sh https://harumiweb.github.io/xlflow/install.sh
# スクリプトを確認してから実行します。
sh install-xlflow.sh
export PATH="$HOME/.local/bin:$PATH"
xlflow version
```

同じ公開リリースの checksum を検証し、既定で `~/.local/bin` に導入します。
導入先は `XLFLOW_INSTALL_DIR` または `--install-dir`、PATH の自動変更を止める場合は
`--no-modify-path` を指定します。更新は再実行、削除は `sh install-xlflow.sh --uninstall`、
公開版を固定する場合は `sh install-xlflow.sh --version v0.39.1` を使います。

失敗時は表示されたタグと直接 URL を確認して `--version` で再試行するか、同じ
[GitHub Release](https://github.com/harumiWeb/xlflow/releases) の `xlflow_linux_x86_64.tar.gz` と
`checksums-linux.txt` を取得します。`sha256sum --ignore-missing -c checksums-linux.txt` で
対象のファイル名・digest を確認してから展開し PATH に置いてください。標準の公開 URL
には API は不要です。標準アセットがない場合の旧ファイル名検索だけ API を使います。
その検索が rate limit にかかる場合は `GH_TOKEN` または `GITHUB_TOKEN` を設定し、
タグ指定の再試行に `--github-auth` を追加します。別タグの checksum を混ぜないでください。
利用できる場合、`gh attestation verify xlflow_linux_x86_64.tar.gz --repo harumiWeb/xlflow` で
checksum と別にビルド由来を検証できます。

Linux/macOS は既定で閉じた保存済みファイルを扱います。[ブックの作成・編集](../guides/linux-saved-workbook)を
参照してください。VBE コンパイル・マクロ実行には native Windows デスクトップ Excel が必要です。

## Windows と WSL

Windows 版の `xlflow` CLI と `.NET` Excel bridge をインストールし、Excel の Trust Center で **VBA プロジェクト オブジェクト モデルへのアクセスを信頼する** を有効にします。

```powershell
xlflow version
xlflow doctor --json
```

WSLでローカルfileワークフローを使う場合はLinux CLIだけで利用でき、`/home`も使えます。Windows Excelへ委譲する場合のみ両方のCLIを入れ、`--wsl`または`XLFLOW_WSL=1`を指定し、プロジェクトを`/mnt/c`などの共有パスに置きます。VS Code拡張の`xlflow.path`には、拡張ホストから実行できるCLIのパスを指定してください。

失敗時は [トラブルシューティング](./troubleshooting) と [英語の詳細手順](../installation) を参照してください。

## WSLの明示的なWindows委譲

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

## Windows/WSLの共有writer設定

両方のCLIとWindows bridgeを同時に更新してください。共有書込みにはvolume rootの
`.xlflow-coordination-v1` namespaceへのmarkerアクセス権が必要です。
旧バイナリによる同時書込みと非対応の共有mappingは安全性を保証できません。
異常終了・cleanup不明時のtokenは、PIDや期限で自動回収せず、offlineで確認して復旧します。
[共有ファイルの排他と復旧](./shared-file-coordination)を参照してください。
