# Portable catalog metrics: external call 分類の訂正 (#1044)

独立 review の P2 を再現し、developer collector と aggregation を修正した。**canonical `external` call は、照合済み外部 member や project 確定一致を意味しない。** 当初の `bdae5411` raw にある各 profile 1,822行、計10,932行の `call / external / resolved / project` は未検証 external/host/Me placeholder であり、project 解決成功へ合算してはいけなかった。

修正 policy commit は `b3da7d8ff357215b967152c265755b67ac29cdde`。製品 resolver、catalog、corpus source/snapshots は変更していない。外部 library を名前や receiver から推測する処理も追加していない。

## 再現と修正

`Application.UnknownMethod` と `Debug.Print 1` を canonical ProcedureIR → BuildProjectResolver → semanticrefs.Resolver → collector へ通す最小 test は、修正前に `resolved/project` となり FAIL した。canonical resolver は external-like receiver、host receiver、既知 Me member にも `ResolutionExternal` を返し、ValueResolver の call 経路はこれを project resolver へそのまま委譲する。そこで外部 metadata の存在検証は行われない。

修正後は次の区別を保持する。

| 観測                                    | state / library                            | canonical status         |
| --------------------------------------- | ------------------------------------------ | ------------------------ |
| 確定した project call                   | resolved / project                         | matched を保持           |
| 未検証 external/host/Me call            | incomplete / unknown                       | external を保持          |
| shadowed project/local value            | 既存の project/local binding を維持        | 既存 status/scope を保持 |
| ambiguous                               | incomplete                                 | ambiguous を保持         |
| 明示 catalog query で確認した外部 value | 既存の resolved / declaring library を維持 | external を保持          |

Go regression は Application.UnknownMethod、Debug.Print、Me.Show、form default-instance の未知 member を未検証とし、同じ fixture の既知 Helper call を project 成功に保つ。既存の local Const shadowing、確認済み外部 value、ambiguity controls も PASS。Python regression は legacy raw の canonical status を使って集計し、project 成功と unknown を混ぜないこと、確認済み value を降格しないこと、入力 raw を書き換えないことを確認する。

## 当初実測と派生訂正を分離する

元の raw / seal / archives / summary はそのまま保全した。producer の collector commit `bdae5411c608e628ca3d04f1f88b44b4f0eaa54f`、baseline `c766ef18733b7aff56e667231d695d886489aa18`、実行 target `85e5b05104d9e0aa0eec24f05bbf1849affd845d` を新 collector の帰属へ変更していない。

| 保全対象              | SHA-256                                                          |
| --------------------- | ---------------------------------------------------------------- |
| Baseline raw          | 6a93d007f13f707d286b586fbe05ee88fb9566e813abc21ff96b430af68f2750 |
| Target raw            | 7faed47dbdea56f70107dd4cb4070354fa6730789d9cbaa4790d54e5187aa6f4 |
| Baseline archives a/b | 676e4913ab40524822b66c8f2ac16d29632b2cd5972d6fa5626b42e1ed0f8779 |
| Target archive        | 9e9d07a98b816beb273bb5e2f131d77265c68972ec8b9da979d2d2782430fd7c |

現行 aggregation は `canonical-external-call-is-unverified-v1` を適用した **派生訂正 summary** を出す。`aggregation_classification` に source raw digest、policy、derived correction 件数、`producer_rows_modified=false` を記録し、group ごとの `canonical_bindings` も保持する。raw `fact=call / canonical_binding=external` の state/library/reason だけを投影し、他の fact、ID、range、multiplicity、scope、completeness、canonical status は変更しない。

全1,341,480行を同じ分母で再読込した結果、before/after の双方で各 profile 1,822行、計10,932行が訂正対象だった。

| 各 profile の call 集計     | 当初 raw の分類 | 派生訂正 |
| --------------------------- | --------------: | -------: |
| resolved / project          |          15,382 |   13,560 |
| incomplete / unknown        |          30,686 |   32,508 |
| call occurrence denominator |          46,068 |   46,068 |

no-reference、portable-only、reordered、broken、unknown-identity、wrong-version の6 profilesすべて同じ訂正件数。これは外部 library が判明したという意味ではなく、未検証 placeholder を unknown として正しく保持する訂正である。

追加の全収集・corpus test・LSP server 再起動は不要だった。既 raw に canonical status と project snapshot completeness が保存されており、決定的な派生投影に必要な情報が揃っている。修正 producer の経路は focused Go tests で確認したが、**修正 collector による134万行の新しい実測は行っていない。**

## 維持される既存結果と未完了 gate

- raw と派生投影の before/after をそれぞれ比較し、catalog 差分の30 IDが完全に一致した。value binding 10行 / enum type query 20行、9 logical sites と個別 catalog attribution は変わらない。
- gold 144結果は byte 単位で一致。既定 VB029-only scope の新規 FP 0、inconclusive 19〜20 を保持する。未実証の外部/host/default binding を正例へ昇格しない。
- 538eeaf の runtime-input 同値性に関する独立確認は維持する。実測は85e5のみであり、538を実行済みとしない。generator / manifest digest の差もそのまま別保持する。
- authoritative corpus reference profiles は0。全 corpus accuracy、VBE compile equivalence、追加 oracle、private-local/macOS/performance の gate は引き続き未完了。

[baseline report](portable-catalog-metrics-baseline-20261220.md) / [catalog delta report](portable-catalog-metrics-after85e5-20261220.md) の当初分類は、本訂正と合わせて解釈する。public docs の個人環境絶対 path は repository 相対 path / placeholder に置き換え、具体的な保管場所は private correction report のみに保持した。

## 再集計と検証

```sh
rtk python3 scripts/dev/catalogmetrics/aggregate.py BASELINE_RUN --out baseline-derived-summary.json
rtk python3 scripts/dev/catalogmetrics/aggregate.py TARGET_RUN --out target-derived-summary.json
rtk python3 -m unittest discover -s scripts/dev/catalogmetrics -p 'test_*.py'
```

Windows の Go 検証は `rtk powershell -NoProfile -ExecutionPolicy Bypass -File ./scripts/dev/go.ps1 test ./scripts/dev/catalogmetrics -count=1` が PASS。Python 4 tests と focused golangci-lint も PASS。通常の非 mutating pre-commit format/lint/docs hooks を維持する。製品 runtime の変更、COM / VBE、paid API、merge、tag、release は行っていない。

派生 artifact の repository 相対保持先は `tmp_workspaces/catalog-metrics-external-call-correction/`。`derivation-audit.json`、`baseline-derived-summary.json`、`after85e5-derived-summary.json`、`derived-row-corrections.jsonl` を保持する。元の大きな raw と private artifact は公開しない。
