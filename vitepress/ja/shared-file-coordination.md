# WindowsとWSLで共有するファイルの排他

更新済みCLIと.NET bridgeは、ホスト内OS lease・Office lock・session確認・
atomic publicationを維持し、その前段に共通leaseを追加します。

## セットアップ

両方のCLIとWindows bridgeを同時に更新してください。旧バイナリは共通markerに
参加しないため、新旧を混在させた同時書込みは保証できません。markerの保存先は
Windowsの`<drive>:\.xlflow-coordination-v1`、WSLの
`/mnt/<drive>/.xlflow-coordination-v1`です。初回利用時に作成し、参加するアカウントには
自分のmarkerを作成・読取り・削除する権限が必要です。権限・I/Oエラーでは処理を停止し、
ホスト内だけのlockへフォールバックしません。

Windowsでは固定ローカルドライブのパスを使います。WSLでは標準のDrvFSドライブルート
mountをLinuxのmount metadataだけで確認し、Windowsプロセスは起動しません。
UNC・`\\wsl$`・network/mapped drive・独自のDrvFS alias・確認できない共有mappingは
安全側に失敗します。通常のローカルLinux filesystemでは既存のホスト内排他を使います。
既存のsymlink/junction祖先はkey作成前に解決します。hard-linkとvolume-mountのaliasが
同一になるとは保証しません。Go/.NETのUnicode表の相違による別keyを避けるため、
大小文字のある非ASCII文字は安全側に失敗します。日本語など大小文字のない名前は利用できます。

WindowsのSUBST・junctionは最終DOS volumeへ解決してからnamespaceを選びます。
未作成の出力も既存の祖先から解決します。DrvFSのsubtree bindはドライブルートの
mappingではないため拒否します。

## 並行実行と復旧

原子的なcreate-new reader/writer markerで共有／排他leaseを取得します。
source rootは祖先にshared intentを持ち、独立した資源や互換性のあるreaderは並行実行できます。
busyエラーは確認対象のmarkerまたはreader directoryを示します。

`session status`は並行観測を維持します。ローカルLinux/WSLの`status`では、
未確認のWindows sessionと保存状態をunknownにします。`XLFLOW_WSL=1`設定中も、
ローカル確認には`doctor --wsl=false`を使ってください。
owner tokenの解除に失敗すると`coordination_cleanup_failed`で残存markerを通知します。
完了したpublicationは成功のまま保持します。markerが次のwriterを拒否する場合があるため、
再試行の前にwarningを確認してください。

正常終了・cancelでは所有者自身のtokenだけを解放します。異常終了やExcel cleanup不明時には
markerが残り、新しい書込みを拒否します。tokenに有効期限はなく、host PIDによる自動回収も
行いません。WindowsとWSLではPID空間が異なります。

offline復旧は次の順序で行います。

1. 両ホストの対象資源を扱うCLI・bridge・Excel writerを、自動再試行とshared reader leaseを持つ
   commandも含めてすべて停止し、
   以下の最終確認まで停止状態を保ちます。source-tree leaseは祖先も対象にするため、
   一つのworkbook commandだけでなく、対象lease keyを共有するすべてのwriterを停止します。
2. busyエラーまたはcleanup warningから正確なmarkerを特定します。statusの`common_marker`は
   Excel復旧記録がある場合だけ表示され、表示がなくても共通markerがないとは限りません。
   busy pathが`readers` directoryを示す場合は、directoryを削除せず個々のowner fileを確認します。
   statusはpathだけを返し、owner tokenを含みません。完全なJSONでは`key`と`token`を読み、
   正規化された対象資源とownerを確認してから削除を判断します。
3. create-new後、JSON公開前のcrashでは、有効な`key`や`token`のない空・不完全なowner fileが
   残る場合があります。正確なpath・内容・失敗出力を証拠として保存します。対応するdrive mappingと
   失敗した操作の診断から、正規化された対象資源・scope・一致するkey directoryを独立に確認し、
   filenameだけで推測してはいけません。そのkeyを共有する全writerが両ホストで停止したと確認できた
   場合にだけ、その正確な不完全fileを孤立と判断してofflineで削除できます。資源やownerの停止を
   確認できなければ残して判断を仰ぎます。tokenを捏造せず、PID・経過時間・空fileから所有権を推定しません。
4. 個別に孤立と確認できたowner fileだけを削除します。namespace・資源key・reader directory、
   無関係なfileと実行中のownerは残し、再帰削除や置換を行ってはいけません。
5. writerを停止したまま、別途Excel復旧を完了します。対象Excelプロセス終了後、Windowsでは
   `xlflow recovery clear`、WSLでは`xlflow recovery clear --wsl`で通常の確認付き復旧を行います。
   Windowsの`xlflow status --json`またはWSLの`xlflow status --wsl --json`で復旧解除を確認します。
   このstatus確認は共通markerの列挙ではありません。対象markerの正確な場所もofflineで再確認し、
   共通孤立markerのcleanupとExcel復旧確認の両方が完了してからwriterを再開します。
   確認に失敗した場合は停止を継続します。`--force`は共通leaseの所有権を証明せず、
   offline復旧の代わりにもなりません。

この仕組みは、対応する共有パス上の更新済みxlflow writer間の排他です。
任意のnetwork filesystemでの分散lockや、外部editorの編集を防ぐ仕組みではありません。

`process cleanup <pid>`はPIDに一致する復旧記録がある場合にだけworkbook/common admissionを取得します。
一致する記録がない場合、共通owner markerはprocess actionを拒否しません。
未保存の作業を保護する保証として使わないでください。
共通quarantineを残したまま、記録された対象Excelプロセスをまず手動で停止してください。
両ホストの対象writerがすべて停止した後だけ、確認した孤立tokenをofflineで除去できます。
別ホストのPIDからtokenの所有権を推定してはいけません。
