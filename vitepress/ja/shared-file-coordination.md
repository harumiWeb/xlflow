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

offline復旧では、両ホストの対象資源を扱うCLI・bridge・Excel writerをすべて停止し、
cleanup中も停止状態を保ちます。
statusが返す`common_marker`はpathであり、owner tokenを含みません。
孤立と判断する前に、そのmarkerのJSON fileから`key`と`token`を読んで確認してください。
孤立したと確認できた`.json` markerだけを削除してください。namespaceとreader directoryは
残します。実行中のowner tokenやnamespaceそのものを削除・置換してはいけません。
cleanup後にwriterを再開します。共通markerのcleanupとExcel quarantineの解除は別です。
対象Excelプロセス終了後、Windowsでは`xlflow recovery clear`、WSLでは
`xlflow recovery clear --wsl`で通常の確認付き復旧を行います。`--force`は共通leaseの所有権を
証明せず、offline復旧の代わりにもなりません。

この仕組みは、対応する共有パス上の更新済みxlflow writer間の排他です。
任意のnetwork filesystemでの分散lockや、外部editorの編集を防ぐ仕組みではありません。

`process cleanup <pid>`はPIDに一致する復旧記録がある場合にだけworkbook/common admissionを取得します。
一致する記録がない場合、共通owner markerはprocess actionを拒否しません。
未保存の作業を保護する保証として使わないでください。
共通quarantineを残したまま、記録された対象Excelプロセスをまず手動で停止してください。
両ホストの対象writerがすべて停止した後だけ、確認した孤立tokenをofflineで除去できます。
別ホストのPIDからtokenの所有権を推定してはいけません。
