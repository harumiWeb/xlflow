# Portable catalog metrics: review 6428611252 disposition

正式 review `6428611252` / run `b96add22-6262-4448-8998-9495835a3f71` の全文、inline、outside comments、全 threads を private artifact に保存し、3件とも妥当と確認した。

| 指摘                                        | 検証と最小修正                                                                                                                                                                                                      |
| ------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| README replay commands の VCS stamping 欠落 | 3つの `go run` に `-buildvcs=true` を追加。clean revision / stale compiled catalog guard は保持する。                                                                                                               |
| gold expectation を変えてもFP比較が進む     | supplied ledger の正確な解析bytesのSHA256をsealへ保存し、未指定は `no-ledger` と明記。比較前にledger identityと全siteの `expected` / `verdict` / `config_sha256` の一致を要求する。観測だけの変化は比較を維持する。 |
| lexical stream 欠損をzero demand扱いする    | current artifact では producer digest を必須とし、stream欠損・改変を拒否。旧artifactの欠損は unavailable / null counts、存在する未seal streamは historical-unsealed と明記する。                                    |

## 現形式と歴史的証拠の境界

新producerの `evidence_contract: 1` は `gold_ledger_sha256` / `gold_results_sha256` / `lexical_results_sha256` を要求する。未知contractも拒否する。ledgerは一度読んだ同じbytesをparseとhashに使う。未指定ledgerと指定された空ledgerは別identityとなる。

元の `bdae5411` producer のsealには入力ledger/lexical digestがない。そのraw/sealに新フィールドを追記せず、collector帰属も変更しない。旧run同士は保存されたgold結果内の期待値/configを照合できるが、出力に `historical-result-inputs-only; ledger identity unavailable` と制限を残す。旧runとledger-sealed runの混合比較は拒否する。gold結果が空の場合もFP gateを成功にせず unavailable とする。

旧形式は、先行P2訂正で既rawから派生summaryを生成するために引き続き必要である。lexical streamが存在してもproducer sealでの完全性確認を遡及的に主張しない。存在する空 `rows` は観測済みzero、欠損は未観測として区別する。

## 限定検証と維持される結果

変更前の比較へ新regressionを適用し、同一IDの valid→inconclusive、期待count変更、config変更、ledger変更が拒否されないこととlexical availability欠落を再現した。変更後は以下を確認した。

- 期待値/config/ledgerの変更は拒否。期待値を固定した観測増加はnew-FP gateがFAILとなる。
- explicit no-ledger同士は比較可能。ledger-sealedと歴史的ledger不明の混合は拒否する。
- current lexicalのdigest不一致・欠損・seal必須field欠落は拒否。真のzeroとhistorical unavailableを区別する。
- Go collector専用tests PASS、Python7 tests PASS、focused golangci-lint0 issues。

既保存の1,341,480行/run、差分30 ID、gold144件、先行P2の各run10,932行の派生訂正、および538eeaf runtime-input同値性に関する独立確認は保持する。今回それらを再収集・新producerへ帰属し直していない。authoritative corpus reference profiles0、Windows oracle等の未検証gateは残る。

検証コマンド:

```powershell
rtk powershell -NoProfile -ExecutionPolicy Bypass -File ./scripts/dev/go.ps1 test ./scripts/dev/catalogmetrics -count=1
rtk python -m unittest discover -s scripts/dev/catalogmetrics -p test_*.py
rtk proxy golangci-lint run ./scripts/dev/catalogmetrics/...
```

private artifact の相対保持先は `tmp_workspaces/catalog-metrics-review6428611252/`。元の巨大raw / Office payload は公開しない。source catalog / runtime / corpus snapshots、通常hooksは不変。COM / paid API / merge / tag / release は行わない。
