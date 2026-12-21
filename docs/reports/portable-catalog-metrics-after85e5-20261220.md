# Portable catalog before/after: c766 → 85e5 (#1044)

固定 baseline `c766ef18733b7aff56e667231d695d886489aa18` と、PR #1053 の確定測定 target `85e5b05104d9e0aa0eec24f05bbf1849affd845d` を比較した。**1,341,480 行を同一分母で比較し、30行の変化をすべて追加 catalog 宣言へ対応づけた。gold 144結果は同一で、新規 FP は0。** これは固定 profile 上の観測であり、corpus の authoritative references、全 semantic binding、VBE compile equivalence の達成を意味しない。

後続の補正 head `538eeaf302f67c08d63ccd7ef6c54efd22160bec` は別途 Git blob で確認し、測定対象の runtime/catalog 入力が同一であることを実証した。538 自体を実行したとは記録しない。generator の修正内容・検証結果は catalog lane の別成果である。

P2 correction: external call placeholder の分類に対する [派生訂正](portable-catalog-metrics-external-call-correction-20261220.md) を追加した。旧 raw の30行差分、gold144、538の入力同値性は維持する。

## 固定条件と provenance

collector / ledger / lexical workload は `bdae5411c608e628ca3d04f1f88b44b4f0eaa54f` のまま。collector tree digest は before/after とも `93a4e6d646007f12a6bb8e5ccf1c9a436b572579daf680b019a1f151475eeaee`。baseline の既固定 raw を再利用し、baseline 全再実行は行わず、target の完全収集を1回実行した。target 内の LSP probe は既定どおり ranged incremental overlay と fresh server を比較する。

Linux worktree `/tmp/xlflow-metrics1044-target85e5` に target を展開し、固定 collector だけを overlay した clean private commit は `e86fed5ad742032bddccd7b19b844354f485d46b`。`--source-sha 85e5...` が対象にする runtime/corpus bytes は target commit と一致する。旧 baseline executable をこの checkout に向けた負の確認は `executable runtime/catalog differs from --source-sha` で拒否された。target を再ビルドして実行し、stale executable を再ラベルしていない。

Go 1.27.5、GCC 13.3.0、Python 3.12.3、Linux/amd64。tree-sitter-vba **v0.15.0 / `118b3be1f18d8475fecf79ee13000890c48a280d` / `h1:5nMe3SAHCYoq3urta6N1k5RPbAu0xa8j9Yh2yFY6q2w=`**、Go binding v0.25.0 を固定。parser v0.18.0 は混ぜていない。6つの reference profile、gold/config、manifest、全16 licensed projects / 378 VBA files の corpus tree digest が baseline と一致し、各実行は独立 workspace と空 generated cache を使った。

| Pin                   | Baseline                                                         | Measured target                                                  |
| --------------------- | ---------------------------------------------------------------- | ---------------------------------------------------------------- |
| Runtime SHA           | c766ef18733b7aff56e667231d695d886489aa18                         | 85e5b05104d9e0aa0eec24f05bbf1849affd845d                         |
| Raw SHA-256           | 6a93d007f13f707d286b586fbe05ee88fb9566e813abc21ff96b430af68f2750 | 7faed47dbdea56f70107dd4cb4070354fa6730789d9cbaa4790d54e5187aa6f4 |
| Metadata tree SHA-256 | 95feb3cb4525fdf084323370bfab6d10bdf3de0ee7ad4fcf67570c28c941473e | ad1606f13c8d7d1c16082aa4ad260466db48600aecfcdb14e2b5552737739548 |
| Gold results SHA-256  | 3537e3320c6c18976c06f45854fcf785b897844a244362368d0b5846fc880e40 | 3537e3320c6c18976c06f45854fcf785b897844a244362368d0b5846fc880e40 |

manifest SHA-256 は `d1ac34598928f0a0ea71160132e03a53be1bf1abc08ed4fa7e49c95202f92968`、corpus tree は `25733986edb23654e1dd214190c477fb142338c57a01bcce739c82830719d029` のまま。元 corpus / snapshots、catalog data、generator、runtime binder はこの lane で編集していない。

## Lexical 200 queries: semantic 解決率とは別枠

146 symbol queries は **61 Resolved / 85 Incomplete / 0 Absent → 99 Resolved / 47 Incomplete / 0 Absent**。38個の変化は VBA constants 21個と Excel constants 17個。残り54 queries は compatibility-member presence 専用で三状態 symbol query ではない。

| Source-known constants | Unique presence before → after | Occurrence presence before → after |
| ---------------------- | -----------------------------: | ---------------------------------: |
| VBA                    |                  39/60 → 60/60 |              2485/2660 → 2660/2660 |
| Excel                  |                  11/29 → 28/29 |                      39/81 → 78/81 |
| Office                 |                    2/25 → 2/25 |                      40/96 → 40/96 |
| ADODB                  |                      0/4 → 0/4 |                        0/11 → 0/11 |

残る Excel sample の `Excel.xlTable` は Incomplete を維持する。研究側の NetOffice source-known label と、採用された公開入力の収録範囲は同一ではない。target の `Excel.XlImportDataAs.txt` は xlPivotTableReport / xlQueryTable のみであり、この miss を invalid / absent と判定しない。

member presence では **MSForms.TextBox.WordWrap** の1 query・7 lexical occurrences が追加 positive。MSForms member presence は unique 1/18→2/18、occurrences 22/111→29/111。これは receiver の実 binding や gold の改善を示す数値ではない。types と他 library の bounded presence は変わらない。ADODB local Const shadowing も project binding のまま維持される。

## Canonical IR: 30行の個別原因

| Profile          | Changed value bindings | Changed external type queries | Total |
| ---------------- | ---------------------: | ----------------------------: | ----: |
| no-reference     |                      0 |                             0 |     0 |
| portable-only    |                      5 |                             4 |     9 |
| reordered        |                      5 |                             4 |     9 |
| broken           |                      0 |                             4 |     4 |
| unknown-identity |                      0 |                             4 |     4 |
| wrong-version    |                      0 |                             4 |     4 |

value binding 10行は、4種の追加 VBA constants を5 source sitesで読み、portable-only / reordered の各 profile で canonical resolver が `incomplete → external` を返したもの。VBA reference が broken / unknown / wrong-version の profile ではこれらを成功にしない。

残り20行は4 source type-query sites×5 profiles。追加 constants の `enum_group` に対し、**既存** `internal/vbadb/db.go` の `MergeData` が curated enum `TypeInfo` を作成するため、XlPictureAppearance / XlCopyPictureFormat の external catalog query が positive になったもの。これらは `canonical_binding=not_attempted`、`project_binding_complete=false` のままであり、project 型 binding の完了とは数えない。broken 等の profile は VBA reference を変更するもので、Excel reference は引き続き適用可能である。

次の9 logical sitesが全30行を尽くす。range は raw の1-based UTF-8 byte column、終端 exclusive。各 type-query site は5 profiles、各 value-binding site は2 profilesに対応する。

| Project/source                           | Range            | Catalog declaration | Profile rows | Pinned input                         |
| ---------------------------------------- | ---------------- | ------------------- | -----------: | ------------------------------------ |
| access-examples/modCalendar.bas          | 1173:80–1173:93  | vbKeyPageDown       |            2 | inputs/keycode-constants.txt         |
| access-examples/modCalendar.bas          | 1173:95–1173:106 | vbKeyPageUp         |            2 | inputs/keycode-constants.txt         |
| std-vba/src/stdClipboard.cls             | 480:61–480:80    | XlPictureAppearance |            5 | inputs/Excel.XlPictureAppearance.txt |
| std-vba/src/stdClipboard.cls             | 480:119–480:138  | XlCopyPictureFormat |            5 | inputs/Excel.XlCopyPictureFormat.txt |
| std-vba/src/stdClipboard.cls             | 492:62–492:81    | XlPictureAppearance |            5 | inputs/Excel.XlPictureAppearance.txt |
| std-vba/src/stdClipboard.cls             | 492:114–492:133  | XlCopyPictureFormat |            5 | inputs/Excel.XlCopyPictureFormat.txt |
| vba-cryptography/BCrypt.bas              | 1484:38–1484:51  | vbFromUnicode       |            2 | inputs/strconv-constants.txt         |
| vba-cryptography/BCrypt.bas              | 1875:39–1875:52  | vbFromUnicode       |            2 | inputs/strconv-constants.txt         |
| webxcel/src/Modules/StringExtensions.bas | 119:40–119:49    | vbUnicode           |            2 | inputs/strconv-constants.txt         |

no-reference、canonical call rows、unsupported member rows、source range / multiplicity / scope cohort に変化はない。namespace completeness は false を維持し、Absent への変化もない。unknown demand cohorts を移動させず、**authoritative corpus reference profiles は0のまま**である。

全行の before/after と対応する追加 constant / enum-group / input はローカルの `comparison.json` と `changed-sites-explained.json` に保持する。未説明行は0。汎用 comparator は非 catalog internal tree に追加された `_test.go` も含めるため `requires-controlled-rerun` と保守的に表示するが、今回の個別 audit では追加 test は executable にリンクされず、非 catalog production/input blobs はすべて同一で、runtime の唯一の非空 catalog 追加が `zz-portable-tier1.json` と確認した。raw / collector / schema を書き換えて分類を通していない。

## Gold と corpus

| Profile       | Surface |  TP |  FP |  FN | Inconclusive |
| ------------- | ------- | --: | --: | --: | -----------: |
| no-reference  | analyze |   0 |   0 |   0 |           20 |
| no-reference  | lint    |   1 |   0 |   0 |           19 |
| no-reference  | lsp     |   1 |   0 |   0 |           19 |
| portable-only | analyze |   0 |   0 |   0 |           20 |
| portable-only | lint    |   1 |   0 |   0 |           19 |
| portable-only | lsp     |   1 |   0 |   0 |           19 |

24 sites×2 profiles×3 surfacesの144結果が byte digest を含め一致し、gold changed rows 0、新規 FP 0。gold は VB029-only の狭い既定範囲で、analyze の supported-invalid gold は未立証。19〜20 inconclusive sites を分母から落とさず、全 corpus の precision/recall 改善や oracle proof と読み替えない。shadowing、With、default、UserForm candidates は従来の判定／未検証を保持する。

target の read-only corpus snapshot verification は **PASS (125.548s)**。snapshot / source 更新なし。target overlay の専用 Go tests も PASS。測定時間は性能比較ではなく、no-performance-regression は主張しない。COM / VBE / paid API / merge は実行していない。

## 補正 head 538eeaf の再利用境界

GitHub PR head read-back と独立 Git blob audit で、85e5 と538の **非 catalog production/input blob 456個、runtime catalog payload 12個が完全一致**した。両者の差分 path は portable-tier1-provenance.json、generate.py、test_generate.py の3つだけ。catalog payload SHA-256 はともに `7e7b283d05df01d30a1499a3572ca67f0885df9d873c9a4ec53c1c581f09cf58`。

| Provenance                 | 85e5                                                             | Corrected 538                                                    |
| -------------------------- | ---------------------------------------------------------------- | ---------------------------------------------------------------- |
| Generator SHA-256          | af0fdaf07d6e832d1d743a8de004e381956727efacfaa530b85897d3661ebbdf | e10f2b860983f93d5391277f37ea3bb2cd99e7de9aeeac0d960bbb243a1658b4 |
| Full metadata tree SHA-256 | ad1606f13c8d7d1c16082aa4ad260466db48600aecfcdb14e2b5552737739548 | a743f24680e78479640057911b6f4cbb2dff8526bf38cc19e81e6c128a9db5fe |

provenance sidecar は既存 loader の `fileData` が消費する types/constants/progids/global_values/value_name_guards と schema envelope を持たず、空の symbol input となることも確認した。このため、**85e5で実行した runtime 効果の比較結果を、同一 runtime/catalog 入力である538にも適用可能**と記録する。manifest / generator digest の変化は別保持し、実測 SHA を538へ変更しない。generator 修正の再生成テストや独立 review を当測定で代行したとはしない。

## 再実行と保持先

```sh
rtk git worktree add --detach /tmp/xlflow-metrics1044-target85e5 85e5b05104d9e0aa0eec24f05bbf1849affd845d
rtk git -C /tmp/xlflow-metrics1044-target85e5 restore --source bdae5411c608e628ca3d04f1f88b44b4f0eaa54f --staged --worktree scripts/dev/catalogmetrics
rtk git -C /tmp/xlflow-metrics1044-target85e5 -c user.name=xlflow-metrics -c user.email=metrics@example.invalid commit -m metrics-overlay-bdae5411-on-catalog-85e5
# Following commands run from that private target worktree.
rtk go build -o /tmp/catalogmetrics1044-target85e5 ./scripts/dev/catalogmetrics
rtk /tmp/catalogmetrics1044-target85e5 --source-sha 85e5b05104d9e0aa0eec24f05bbf1849affd845d --gold scripts/dev/catalogmetrics/gold.jsonl --out /tmp/metrics1044-target85e5-after
rtk python3 scripts/dev/catalogmetrics/aggregate.py /tmp/metrics1044-target85e5-after --out /tmp/metrics1044-target85e5-summary.json
rtk python3 scripts/dev/catalogmetrics/aggregate.py /tmp/metrics1044-bdae5411-before-a --after /tmp/metrics1044-target85e5-after --out /tmp/metrics1044-target85e5-comparison.json
rtk env XLFLOW_RUN_REALWORLD_CORPUS=1 XLFLOW_UPDATE_CORPUS_SNAPSHOTS=0 go test ./internal/staticanalysis/corpus -run '^TestRealWorldCorpusSnapshots$' -count=1 -timeout=20m -v
```

保持先は `tmp_workspaces/catalog-metrics-after85e5-20261220`。`after85e5.tar.gz` (SHA-256 `9e9d07a98b816beb273bb5e2f131d77265c68972ec8b9da979d2d2782430fd7c`) に raw / seal / inventory / lexical / gold を保持し、after-summary.json、comparison.json、changed-sites-explained.json、runtime-provenance-audit.json、corrected-head-reuse.json、target-corpus.log、stale-negative.log を併置した。巨大 raw は公開しない。公開範囲はこの概要、再現手順、provenance のみ。

[baseline report](portable-catalog-metrics-baseline-20261220.md) と [固定 collector 契約](../../scripts/dev/catalogmetrics/README.md) を参照。Issue #1044 の全 gate は未完了であり、authoritative inventory、外部/host/default binding の oracle-backed gold、追加 diagnostic profiles、private-local/macOS/performance は引き続き未検証。parser 0.18 は別比較に維持する。
