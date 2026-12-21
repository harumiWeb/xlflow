# Issue1044: main integration and bounded PR1060 comparison plan

PR1054 の既 head `9c1314d18faf81ba77673bd151ec672836f1c2a2` に、fresh main `0f84bd83e5b809784b634e5756b1dd6c9f05a224` を通常 merge した。競合なし、merge commit は `fae1b5a96519775415986a60afb732df2c660998`。collector / guard / gold / lexical workload の tree と通常hookは統合前と同一。既正式review所見の修正も保持する。

比較候補は PR1060 fixed `a56266a047a2819b33f1f7e17ebc4b5982c5d7bf`。parser module は双方 `tree-sitter-vba v0.15.0` で、go.mod / go.sum / corpus source/snapshots の Git blobs は同一。未mergeの1046 inventory / 1048 FormSpec は統合していない。

## 入力同値性

Git blob 単位で internal / cmd / module / corpus inputs を照合し、catalogファイルには追加でSHA256を保存した。

| 比較                  | catalog runtime payload | provenance | 非catalog production input | tests |
| --------------------- | ----------------------: | ---------: | -------------------------: | ----: |
| 旧c766 → main0f84     |                       2 |          2 |                          2 |     4 |
| 旧85e5 → main0f84     |                       1 |          2 |                          2 |     3 |
| main0f84 → targeta562 |                       1 |          2 |                          0 |     1 |

旧85e5に対する追加runtime payloadはTier2。非catalog production差分は `internal/cli/root.go` と `internal/lspserver/server.go` の起動経路である。main→a562ではTier1 payloadとTier1/Tier2 provenanceのみが製品入力差分で、Tier2 runtime payloadは同一。generator/manifestの変更はruntime payload効果から分離して記録する。

旧c766 / 85e5 の1,341,480行、gold144結果、30差分IDと派生訂正は、その実行時のproducer/runtime/parserへ帰属したまま保全する。mainのbaselineへ再ラベルせず、旧summaryを現collectorの新実測ともしない。新mainはmetadataと起動コードが異なり、現在のcollector treeも旧producer bdae5411とは異なるため、厳密な新before/afterの片側に旧rawを直接流用できない。固定site ID/rangeと既ledgerは需要cohortの入力として再利用可能だが、binding/FP結果の流用とは区別する。

## 最小追加範囲

本taskでは入力auditと軽量controlsのみを実行し、新しいbounded照会も実行していない。負荷を避け、次の順で進める計画をcoordinatorへ送った。

その後PR1060担当のreportと保存rawをreadbackした。`bounded-comparison.json` / query manifest / 抽出32siteのID・range / lexical37件 / probe source hash / before16catalog files / aftercatalog hashesを照合し、保存rowsからtype presence **16→27 / 32**、別lexical presence **9→24 / 37**を再集計した。これは既存証拠の検証であり新規照会ではない。同じpresence照会は繰り返さない。

probeは `vbadb.LoadFiles` / `LoadBuiltin` の `ResolveType` / `ResolveMember` を呼ぶ。portable-onlyは元32site抽出cohortの属性であり、このprobeがreference inventoryを選択した証拠ではない。parser / canonical resolver / generated cacheを通す観測でもなく、独立toolchain照合も今回のreadback範囲外。6profilesのreference-aware照会や固定200件全体とは分けて扱う。coordinator指示により192type / 200lexicalの追加実行も本taskでは行わない。

1. PR1060が既に報告する32 type-query sites / 別37-query lexical cohortの小さいrawとmanifestをreadbackし、exact main/target SHA、query ID/range、profile、空cache、toolchain/parserと照会経路を照合する。PR本文の件数だけを独立測定結果として採用しない。
2. 重複を避けた追加照会が必要な場合でも、**固定32siteを処理前に選別してdocument処理量を制限するbounded runnerは未実装**であり、実装・検証後にのみ実行可能とする。現collectorは全enabled projectの全documentを処理するため、全corpus収集後に192行をfilterする方法はbounded実行ではない。将来のrunnerは32site×6既存profilesの192 type queriesを各before/afterに限定し、stale executable guardと新sealの入力digest契約を保持しなければならない。実行時にはmain0f84とa562へ同じrunnerをoverlayした独立native clone、同じLinux toolchain / parser0.15 / ledger / refconfig、各側empty generated cacheを使い、固定200 lexical workloadも各側で別集計する。本taskではrunner実装も192/200照会も行わない。
3. これはexternal type/catalog presenceの限定観測であり、canonical member/default/host binding、新しいFP/FN、全corpus coverageやnamespace完全性を立証しない。query不能/unknown/unsupportedを分母から落とさない。new mainでの完全gold/LSP比較が必要なら、負荷と実行範囲を先に別途調整する。

巨大collector再収集、Full LSP、fresh-server測定、性能比較、COM、Windows production LSP、native TypeLibは行っていない。authoritative reference profilesは0、oracle等のgateは未達のまま。旧85e5実測や538runtime同値確認をa562実行済みへ付け替えない。

## 検証とartifact

```powershell
rtk git fetch origin
rtk git merge --no-edit origin/main
rtk powershell -NoProfile -ExecutionPolicy Bypass -File ./scripts/dev/go.ps1 test ./scripts/dev/catalogmetrics -count=1
rtk python -m unittest discover -s scripts/dev/catalogmetrics -p test_*.py
```

統合後の専用Go tests PASS、Python8 tests PASS。これらWindowsの軽量controlsは、旧Linux測定toolchainの実行を代替しない。private artifact相対rootは `tmp_workspaces/catalog-metrics-main1060-plan-20261220/`。`input-audit.json` に全変更path / 両側Git blobs / catalog SHA256 / parser・ledger・workload pinsを保存する。旧raw/archiveは既存のprivate rootsへ不変保全し、公開範囲は概要とprovenanceのみとする。
