# macOS ネイティブのファイルワークフロー

macOS 15 以降の Apple Silicon（arm64）と Intel（x86_64）で Linux と共通の
file バックエンドを使います。お使いの CPU 向け Darwin 資産を含む正式公開済みの
GitHub Release を選び、該当する release がない場合は正式公開を待ってください。公開 Git tag は
Go install から別途参照できるため、[導入時の注意](./installation)も確認してください。
古いリリースにインストーラだけを更新しても Mac
バイナリは追加されません。

## インストールと更新

[公式 tap](https://github.com/harumiWeb/homebrew-xlflow) は準備済みですが、現在 formula は
ありません。最初の受け入れ済み stable v0.40.1 以降の公開と tap formula PR の CI 成功・
マージ後に次を使います。

```sh
brew tap harumiweb/xlflow
brew trust --formula harumiweb/xlflow/xlflow
brew install harumiweb/xlflow/xlflow
brew update && brew upgrade harumiweb/xlflow/xlflow
```

それまでは Homebrew では導入できません。v0.40 の資産が存在すると仮定せず、v0.39 を
Mac 向けの代替として使わないでください。CPU の選択、Linux の対応制限、削除は
[Homebrew の導入手順](./installation#homebrew-macos-と-linux)を参照してください。

### 単体インストーラー

```sh
curl -fsSLo install-xlflow.sh https://harumiweb.github.io/xlflow/install.sh
# スクリプトを確認し、TAG を Mac 資産のある公開タグに置き換えます。
sh install-xlflow.sh --version TAG
xlflow version --verbose --json
xlflow doctor --json
```

インストーラは `uname` から `xlflow_darwin_arm64.tar.gz` または
`xlflow_darwin_x86_64.tar.gz` を選び、同じタグの `checksums-darwin.txt` にある
正確なファイル名の SHA-256 を確認して `~/.local/bin` に配置します。zsh/bash
の PATH 設定と `--no-modify-path` に対応します。更新も同じコマンドです。
`xlflow update check --json` は更新の確認だけを行います。Rosetta の x86_64
シェルでは Intel 版が選択されるため、Apple Silicon 版にはネイティブ端末を
使ってください。VS Code 拡張は CLI をダウンロード・更新しません。拡張ホスト
の PATH が異なる場合は `xlflow.path` にインストールした CLI を指定します。

手動インストールは同一の公式 GitHub release からアーカイブと checksum を
取得し、`shasum -a 256` の値を正確なファイル名の行と比較してから展開します。
任意の GitHub artifact attestation 検証は、checksum とは別にビルド由来を確認します。

バイナリは **ad-hoc 整合性署名**のみで、Apple Developer ID 署名・公証は
ありません。SHA-256 や GitHub provenance は Apple の承認を意味しません。
Gatekeeper で拒否された場合は、由来と digest を確認してから
[Apple の案内](https://support.apple.com/ja-jp/102445)に従うか、確認済みソースを
ビルドしてください。Gatekeeper の無効化や quarantine 属性の再帰削除は
行わず、管理端末のポリシーに従ってください。ソースビルドには `go.mod` の
Go と Xcode Command Line Tools の clang/SDK が必要です。tree-sitter は CGO を
使います。配布バイナリの実行に Go や .NET は不要です。

## 閉じたブックを編集する

```sh
mkdir example && cd example
xlflow new --code-page 932 --no-update-check --json
xlflow form new EntryForm --json
xlflow lint --json
xlflow analyze --json
xlflow push --json
xlflow pack --template build/Book.xlsm --out Deliverable.xlsm --json
```

既存の保存済み `.xlsm` は空のディレクトリで `xlflow init /path/to/Book.xlsm`
を実行します。`new/init/pull/push` は file バックエンドを使い、対応形式と
UserForm の制限は [Linux ワークフロー](../guides/linux-saved-workbook)と共通です。
lint/fmt/analyze、LSP、モジュールのソース編集、UserForm Designer/ソース作成、
保存済みブック検査、pack はローカル実行できます。UserForm のライブ build、
session、run/test、COM 検査、VBE コンパイルには Windows Excel が必要です。
Mac Excel のインストールでは有効になりません。`--backend excel`、`--wsl`、
`XLFLOW_WSL=1` は構造化エラーで失敗し、`--wsl=false` で環境変数を上書きできます。

## 安全性の境界

書き込み前に Excel と他の writer を閉じてください。Office の `~$` owner file
と xlflow session 記録は確認しますが、Mac Excel の open-state 検出はありません。
owner file がないことはブックが閉じている証明にはなりません。

Unix lease と atomic publication を維持します。Mac の排他キーだけ大文字小文字と
Unicode 等価表記をまとめ、IO パスの表記は変更しません。case-sensitive volume
では別名が保守的に競合する場合があります。通常のローカルパスや `/Volumes`
で volume root への書き込み権限は要求しません。

Windows/WSL の共通 namespace を Mac 向けに推測しません。Mac/Windows、SMB/NFS、
別ユーザー・別ホストの排他は保証しません。正規のパスを一つ使い、他ホストの
writer を停止してください。hard link・mount alias・cloud sync 経由の並行書き込みは
避けてください。file 構造検証と VBE コンパイル・マクロ実行は別の検証です。
