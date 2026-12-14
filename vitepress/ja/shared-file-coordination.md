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

offline復旧では、次の手順を完了してから対象処理を再開します。
workbookのstatus確認が成功しただけでは完了になりません。

1. 失敗した呼出し、project・設定・path override、診断・cleanup warningを保存します。
   Excel操作を行ったhostとWindows accountも記録します。適用されるExcel復旧記録があるか
   確認してください。ローカルLinuxのstatusはWindows復旧を未確認とするため、その不在を証明しません。
   Excel復旧では最初に、失敗した呼出しの実際のworkbook identity（`--input`・output/save-asの
   overrideも含む）を、元projectで設定された`excel.path`と比較します。現CLIの`status`と
   `recovery clear`は`excel.path`だけが対象で、`--input`やworkbook引数は受け付けません。
   `--wsl`は実行hostの指定であり、対象の指定ではありません。例えばBook.xlsm設定時の
   `run --input Other.xlsm`失敗を、Bookのclear表示で確認することはできません。
   対象Excel復旧のいずれかが設定の正規化workbookと一致しない場合は、**cleanupやclearの前に**
   対象処理を停止し、markerを保持して判断を仰ぎます。無断の設定変更・別project/accountへの移動・
   別対象へのforce-clearを行いません。現CLIには復旧対象を直接overrideする方法がありません。
   操作履歴や復旧状態が不明な場合もfile-onlyと仮定せず、quarantineを維持します。
2. 両ホストの対象workbook/source資源に参加するCLI・bridge・Excel操作を、自動再試行と
   shared readerも含めてすべて停止します。対象の祖先lease keyを共有する操作も含めます。
   一覧作成・cleanup・該当する最終確認が完了するまで停止を継続します。
   外部Excel sessionは、不確かな状態を保存せず閉じるようownerに依頼します。
3. 最初のbusy pathだけでなく、失敗した操作の実効設定から完全なoffline一覧を作成します。
   全workbook path（input/base/output/save-as）、全source root（modules・classes・forms・
   workbook modules）、各正規化source rootからdrive rootまでの全祖先を含めます。
   Excel pullはworkbookに加えてsource markerも保持する場合があり、file pullのcrashでも
   複数root・祖先が残ります。同じscope内の正規化pathを重複排除します。rootごとにvolumeが
   異なる場合も含めます。

   元projectを基準に、上記の対応mappingで既存symlink/junction・SUBST aliasも解決します。
   各資源のscope（`workbook`または`source_tree`）、正規化path、volume namespace、共通keyを
   記録します。keyはUTF-8の`xlflow/common/v1` + NUL + scope + NUL + volume相対の
   正規化pathに対するSHA-256の小文字16進表記です。区切りは`/`、ASCII A-Zだけをa-zへ変換し、
   driveと先頭slashを除きます。drive rootの相対pathは空文字です。ホスト内LockIDとは異なります。
   対応する共有mapping外のpathには共通namespaceはなく、既存のnative safety確認を維持します。

   **一覧の全key**について、`<namespace>/<key>/writer.json`と
   `<namespace>/<key>/readers`内の**全owner file**を確認します。空・不完全fileも含め、正確な
   pathと内容を保存します。busy/cleanup出力は照合に役立ちますが、全key・全ownerは列挙しません。
   busy pathがreaders directoryを示してもdirectoryを削除してはいけません。statusの
   `common_marker`はExcel復旧記録がある場合だけ表示され、owner tokenを含まず、source-tree・
   祖先markerも列挙しません。cleanup中にpullを再試行して次のkeyを探してはいけません。

4. fileごとに正確なpathと内容を保存して確認します。完全なJSONでは、`key`を独立に計算した
   directory keyと照合し、独立した操作記録が**ある場合には**`token`も照合します。通常のfile pushは
   random tokenの別copyを永続化しないため、その記録がないだけでは所有権もownerの生存も証明しません。
   独立token記録がない場合や、JSON公開前crashによる空・不完全fileでは、独立したoffline証拠を
   用います。保存した呼出し・設定から対象資源・scope・keyを再構成し、両ホストでそのkeyを保持し得る
   全処理を把握し、再試行・再起動を無効にした状態で各処理の終了を確認します。参加処理が既知の一つだけで
   終了も確認した管理下fixtureは一例です。記録上のhost PID・経過時間・key一致だけでは不十分です。
   証拠によりその正確なfileが対象復旧範囲の孤立fileと確認できた場合だけ削除できます。
   offline状態を維持し、保存した内容/tokenを削除前に再確認します。変化があればcleanupを止めて再評価します。
   PID・経過時間・filenameだけ・空の内容から所有権を
   推定せず、tokenを捏造しません。他者のfileや確認不能fileは残して判断を仰ぎます。
   対象一覧全体や孤立状態を確認できない場合は対象処理の停止を継続します。
5. 個別に孤立と確認できたowner fileだけを削除します。namespace・資源key・readers directory、
   無関係なfile・実行中ownerは維持し、再帰削除・置換を行いません。全source root・祖先を含む
   **一覧の全key**のwriter/reader保存先を再確認し、残存fileをすべて確認してから進みます。
   最初に報告されたworkbook markerだけの除去では完了になりません。
6. 対象処理を停止したまま、該当する復旧分岐を完了します。
   - **file-only操作と確認済みで、適用されるExcel復旧記録がない場合：** Excel復旧は対象外です。
     一覧全体の共通孤立markerのcleanupと再確認が完了すれば、対象file workflowを再開できます。
     Windows interop、`recovery clear --wsl`、`status --wsl`は不要で、Linux/containerの
     ローカル処理はローカルのままです。`common_marker`非表示やWindows status未確認だけを
     根拠にこの分岐を選んではいけません。
   - **Excel復旧記録があり、全対象が手順1の設定workbook identity確認を通過した場合：**
     対象Excelプロセス終了後、Windowsでは
     `xlflow recovery clear --json`と`xlflow status --json`、WSLからは
     `xlflow recovery clear --wsl --json`と`xlflow status --wsl --json`を実行します。
     両commandとも、対象操作と**同じWindows account・元project・設定・workbook**を使い、
     state-directory overrideがあればそれも維持します。別account/projectでは、本来の記録を
     残したまま復旧なしと表示される場合があります。Excel復旧解除と、保持されたsource-tree・
     祖先を含む全一覧の共通markerのoffline確認が完了するまで停止を継続します。
     確認失敗や元のWindows環境を利用できない場合はquarantineを維持して判断を仰ぎます。
     `--force`は共通所有権もExcel安全性も証明せず、offline復旧の代わりにはなりません。

手順全体を適用する例：

| 失敗と証拠                                                     | 安全な完了条件                                                                                                                                                                          |
| :------------------------------------------------------------- | :-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| file-only push後に完全なwriter.jsonが残り、独立token記録はない | 対象の正規化資源と全保持候補の停止を独立に確認し、正確なfileを保存・再確認して全一覧の確認済み孤立fileだけを除去後、Windows interopなしでローカル再開。証拠不明なら保持して判断を仰ぐ。 |
| crash前の独立token記録がある                                   | token照合に加えて資源identity・全保持候補の停止・全一覧keyを確認。token一致だけでは不十分。                                                                                             |
| pullにmodules/classes rootと共有祖先があり、一部は不完全JSON   | 最初のbusyだけでなく全root/祖先keyと各reader ownerを確認。不完全fileにも同じ独立offline証拠を用い、他者・確認不能fileは保持。                                                           |
| 設定済みBook.xlsmのExcel操作が失敗                             | 全一覧のcleanupとprocess終了後、元Windows account/projectでBookのclear/statusを確認し、全source/祖先keyも再確認して再開。                                                               |
| Book.xlsm設定時のrun --input Other.xlsmが失敗                  | 手順1で停止・判断引継ぎ。現CLIの通常／委譲clear/statusはOtherを選択できない。quarantineを保持し、設定を変更せずBookのclear結果をOtherの証明にしない。                                   |

この仕組みは、対応する共有パス上の更新済みxlflow writer間の排他です。
任意のnetwork filesystemでの分散lockや、外部editorの編集を防ぐ仕組みではありません。

`process cleanup <pid>`はPIDに一致する復旧記録がある場合にだけworkbook/common admissionを取得します。
一致する記録がない場合、共通owner markerはprocess actionを拒否しません。
未保存の作業を保護する保証として使わないでください。
共通quarantineを残したまま、記録された対象Excelプロセスをまず手動で停止してください。
両ホストの対象writerがすべて停止した後だけ、確認した孤立tokenをofflineで除去できます。
別ホストのPIDからtokenの所有権を推定してはいけません。
