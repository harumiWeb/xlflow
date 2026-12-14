# インストール

macOS 15 以降の arm64/Intel の導入・更新と署名の制限は [Mac ガイド](./macos)を参照してください。Mac 対応は未リリースのため Darwin 資産を含む公開タグを選んでください。

v0.38.0 以降の Linux x64 で保存済みの `.xlsm` を編集する場合は、[Linux クイックスタート](../guides/linux-saved-workbook)を参照してください。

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
