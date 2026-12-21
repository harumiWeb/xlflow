# Portable catalog 測定 baseline (#1044、2026-12-20)

これは `c766ef18733b7aff56e667231d695d886489aa18` の **baseline 完成記録**である。baseline 記録時点では catalog lane #1043 の確定 target SHA は未受領だった。後続の85e5との比較・補正538のruntime同値性確認は [after report](portable-catalog-metrics-after85e5-20261220.md) に記録する。#1044 全受け入れ完了、#1023 の compile equivalence 達成は主張しない。

collector の固定 commit は `bdae5411c608e628ca3d04f1f88b44b4f0eaa54f`。変更は専用 developer collector、ledger、tests、測定 docs のみ。catalog outputs、generator、licenses、runtime binder、共有仕様、元 corpus、既存 snapshots は編集していない。通常 pre-commit hooks を保持して commit し、`lefthook.yml` の Git blob hash は実行前後とも `d1bc03f661a56888b7f05df34b8555ddd8fc8d95`。

P2 correction: 当初の external call placeholder 10,932行の分類は [訂正 report](portable-catalog-metrics-external-call-correction-20261220.md) を参照。旧 raw / seal は不変で、現行集計の派生訂正は新しい実測ではない。

## 測定境界

既存 corpus workspace/host-profile adapter と canonical `ProcedureIR` / `BuildProjectResolver` / `ResolveView` / `semanticrefs.Resolver` を使う。独立した一時 workspace と空の generated cache を各 run に生成し、ambient Windows metadata を読まない。古い executable を別の target checkout に向けても再ラベルできないよう、コンパイル済み Git revision と runtime/catalog bytes の一致も確認する。

raw は source token の重複除去済み一覧ではなく、6 profile 合計 **1,341,480 IR fact rows**。receiver access、call、member expression は異なる fact として保持する。unknown/unsupported を分母から落とさない。固定した `demand_library` cohort と、その時点の resolver が返す `library` / `bound_kind` を分離し、catalog に名前が追加されたために未知行を既知 cohort へ移して分母を改善することはしない。

`no-reference` の IR query は明示 inventory 不明として扱う。gold の CLI/LSP は本番の `semanticrefs.Load` 契約をそのまま通すため、未設定 inventory では既存 compatibility-positive 経路も残る。この production 経路と strict external query を同一の semantic 解決率として合算しない。

type-reference rows は **すべての構文上の型参照に対する external catalog query**であり、intrinsic / project types も含む。project type binding の完成を意味しない。`builtin_like` calls は library binding 成功にしない。member/With/default/host binding 未対応は explicit incomplete とする。`project_binding_complete` は canonical resolver へ渡す source snapshot の完全性であり、未対応 receiver の解決や VBE コンパイル成功を保証しない。namespace、reference-list、project snapshot、経験的 hit counts は独立して保持する。

## Lexical workload は別枠

研究時の200 queries は **146 symbol queries = 61 Resolved / 85 Incomplete / 0 Absent** と **54 compatibility-member presence checks**。今回も同じ状態を再現した。実 corpus の authoritative reference inventory や semantic accuracy と呼ばない。input は固定研究 workload を保持し、formatting 後の実際の digest は `lexical-results.json` に記録する。研究元 input digest は `52612a5985837087c633f6f9b0e8517a1123e257c3164d54f1be71493b5a5343`。

| Source-known constant library | Unique presence | Occurrence presence |
| ----------------------------- | --------------: | ------------------: |
| VBA                           |         39 / 60 |         2485 / 2660 |
| Excel                         |         11 / 29 |             39 / 81 |
| Office                        |          2 / 25 |             40 / 96 |
| ADODB                         |           0 / 4 |              0 / 11 |

これは lexical demand / catalog presence だけの表である。特に `better-access-charts/Modules/BAC_Helper.cls:133` の `adOpenDynamic` と `adLockOptimistic` は同じ手続きの127/128行の local `Const` に束縛される。ADODB の語形や研究 workload の library label を実際の external binding と読み替えてはならない。新 ledger ではこの2 site を project-local shadowing の正例へ分離した。

研究に使われた公開資料の pin は MicrosoftDocs/VBA-Docs `98410e36dbec545ad507cbca370a13c1b948b881` と NetOfficeFw/NetOffice `193ef43d3185c93a82a197e9f773b1f130e3d53c`。名前の source attribution とプロジェクト参照の証拠は別物である。

## 診断 gold / candidate ledger

[gold.jsonl](../../scripts/dev/catalogmetrics/gold.jsonl) は24 site の source digest、完全 range、kind、library label、参照 profile 根拠、expected binding、surface ごとの expected diagnostic / severity / multiplicity、evidence、oracle 未検証状態を固定する。4つの project-local 正例と既存 corpus review に基づく1つの invalid assignment が初期の診断 gold。その他19 site は reference/receiver/oracle 根拠不足の candidate として保持する。analyze 上の invalid assignment は対応範囲を立証していないため inconclusive であり、analyze の TP=0/FN=0 を recall の根拠にはしない。

本測定は **VB029-only の診断 profile**。host/source policy を保ったうえで他の configurable rules を無効にし、その config digest を各結果へ保存する。batch は全 project を束縛してから site を選択する。LSP は実 stdio transport を通し、accepted Full completion と後続 protocol response barrier を確認する。unsaved overlay への実際の ranged comment append と fresh server の出力を、全 file の exact range / severity / multiplicity を保持して比較した。expected count を見て publication を選択する方式ではない。CLI は1-based UTF-8 byte column、LSP は0-based UTF-16。

| Profile       | Surface | Sites |  TP |  FP |  FN | Inconclusive | Range/multiplicity mismatches |
| ------------- | ------- | ----: | --: | --: | --: | -----------: | ----------------------------: |
| no-reference  | analyze |    24 |   0 |   0 |   0 |           20 |                             0 |
| no-reference  | lint    |    24 |   1 |   0 |   0 |           19 |                             0 |
| no-reference  | lsp     |    24 |   1 |   0 |   0 |           19 |                             0 |
| portable-only | analyze |    24 |   0 |   0 |   0 |           20 |                             0 |
| portable-only | lint    |    24 |   1 |   0 |   0 |           19 |                             0 |
| portable-only | lsp     |    24 |   1 |   0 |   0 |           19 |                             0 |

FP は gold-valid site への VB029、FN は declared supported scope 内の gold-invalid site に必要な完全 identity/count が欠ける場合。この小さな reviewed scope を corpus 全体の精度・欠陥率へ一般化しない。exact saved reference profile を新たに実証できた corpus site は **0**。host profile から参照一覧を捏造せず、両者を別 field に保持している。

## 再現性と trace

Linux/amd64、Ubuntu 24.04、Go 1.27.5、GCC 13.3.0、Python 3.12.3。tree-sitter-vba は **v0.15.0 / `118b3be1f18d8475fecf79ee13000890c48a280d` / `h1:5nMe3SAHCYoq3urta6N1k5RPbAu0xa8j9Yh2yFY6q2w=`**。Go binding は v0.25.0 / `adc13ffd8b2c0b01b878fda9f7c422ce0df5fad3`。Owner の追加依頼による parser v0.18.0 lane は当測定に取り込んでいない。

manifest digest は `d1ac34598928f0a0ea71160132e03a53be1bf1abc08ed4fa7e49c95202f92968`、metadata tree digest は `95feb3cb4525fdf084323370bfab6d10bdf3de0ee7ad4fcf67570c28c941473e`、corpus tree digest は `25733986edb23654e1dd214190c477fb142338c57a01bcce739c82830719d029`。全16 licensed projects / 378 VBA files の inventory/provenance/count validation を実行した。

2回の独立 run は raw digest **`6a93d007f13f707d286b586fbe05ee88fb9566e813abc21ff96b430af68f2750`** が一致し、aggregation の paired rows は 1,341,480、changed IR rows 0、changed gold rows 0。これは同じ baseline SHA の repeatability check であり、catalog の before/after ではない。

保持先（repository 相対 path）:

`tmp_workspaces/catalog-metrics-20261220`

`before-a.tar.gz` / `before-b.tar.gz` は `run/` 以下の raw、seal、inventory、gold-results、lexical-results を保持する。SHA-256 はそれぞれ `676e4913ab40524822b66c8f2ac16d29632b2cd5972d6fa5626b42e1ed0f8779` / `676e4913ab40524822b66c8f2ac16d29632b2cd5972d6fa5626b42e1ed0f8779`。`summary.json`、`determinism.json`、`corpus-pass1.log`、`corpus-pass2.log` も同じディレクトリに置く。private Office bytes や private-derived catalog は含まない。

Linux 側の使用 workspace は `/tmp/xlflow-metrics1044-evidence`、独立 raw roots は `/tmp/metrics1044-bdae5411-before-a` と `/tmp/metrics1044-bdae5411-before-b`。corpus snapshot 検証の workspace は `/tmp/xlflow-metrics1044-linux`。Windows の作業 root は `<REPO_ROOT>`。

## 実行と検証

```sh
rtk go test ./scripts/dev/catalogmetrics
rtk python3 -m unittest discover -s scripts/dev/catalogmetrics -p 'test_*.py'
rtk go build -o /tmp/catalogmetrics1044-evidence ./scripts/dev/catalogmetrics
rtk /tmp/catalogmetrics1044-evidence --source-sha c766ef18 --gold scripts/dev/catalogmetrics/gold.jsonl --out /tmp/metrics1044-bdae5411-before-a
rtk /tmp/catalogmetrics1044-evidence --source-sha c766ef18 --gold scripts/dev/catalogmetrics/gold.jsonl --out /tmp/metrics1044-bdae5411-before-b
rtk python3 scripts/dev/catalogmetrics/aggregate.py /tmp/metrics1044-bdae5411-before-a --out /tmp/metrics1044-summary.json
rtk python3 scripts/dev/catalogmetrics/aggregate.py /tmp/metrics1044-bdae5411-before-a --after /tmp/metrics1044-bdae5411-before-b --out /tmp/metrics1044-determinism.json
rtk env XLFLOW_RUN_REALWORLD_CORPUS=1 XLFLOW_UPDATE_CORPUS_SNAPSHOTS=0 go test ./internal/staticanalysis/corpus -run '^TestRealWorldCorpusSnapshots$' -count=1 -timeout=20m -v
```

最後の read-only corpus command は2回実行して PASS（135.298s / 174.859s）。時間は検証ログであり性能比較ではない。Windows でも `rtk powershell -NoProfile -ExecutionPolicy Bypass -File ./scripts/dev/go.ps1 test ./scripts/dev/catalogmetrics -count=1` が PASS。専用 Go tests、Python3 tests、通常 format/lint/docs hooks を確認した。compiled metadata の stale executable、missing inventory / local shadowing、ambiguity を成功へ昇格しないこと、unknown denominator、parser/row pairing、gold/lexical streams が IR 集計を壊さないこと、LSP 初期化失敗時の owned process 回収を保護する。

## Baseline 記録時点の次 lane / 残 gate

1. #1043 の確定 target SHA 受領後、上記 collector commit と gold/workload、Go/parser、corpus、6 reference profiles、空 generated cache を固定したまま target runtime を再ビルドして after を収集する。stale executable を使い回さない。`aggregate.py BEFORE --after AFTER --out ...` は異なる parser/toolchain/profile、changed site denominator、new FP を flag する。
2. catalog-only の attribution は non-catalog internal bytes が一致する場合に限る。binding と catalog が同時に変われば controlled rerun を必要とする。parser v0.18.0 は catalog 差分と別比較にする。
3. corpus の authoritative reference inventory、identity/version/LCID/order を取得できた site を evidence 付きで追加する。現在の counterfactual PortableReferences をそのまま authoritative に昇格しない。
4. external types/globals/constants/members と With/default/UserForm initialization の candidate は ledger の source range を次 Windows oracle lane へ渡す。実行 case IDs は **なし**。既存 known accept/reject controls を先に逐次実行し、observe と明示 promotion を分離し、COM/modal/cleanup failure では停止する。既存 unbound evidence は unbound のまま維持する。
5. diagnostic gold の reordered/broken/unknown-reference profiles は未実行。今回の6 profiles は全 IR query/binding rows を比較するもので、診断 gold は no-reference と portable-only に限定する。unsupported/default/host binding を新しい binder で補わない。
6. optional private-local generated profile、live VBE、macOS、performance comparison は未検証。COM、paid API、merge、tag、release は実行していない。

[collector の再実行契約](../../scripts/dev/catalogmetrics/README.md) と raw/aggregation code を合わせて評価し、baseline 完成を #1044 の全 gate 完了へ読み替えない。
