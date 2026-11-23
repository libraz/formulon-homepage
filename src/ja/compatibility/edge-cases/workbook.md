---
description: 'Formulon が数式の値以外で Excel に合わせるワークブックの挙動を説明します。保存される数式表記、読み込み時の計算、テーブル、旧来の配列数式、入力規則、構造の編集、ピボットテーブル、グラフのキャッシュを扱います。'
---

# 編集と保存

数式の値が一致しても、次の編集や保存で同じ挙動になるとは限りません。次の検証では、保存される状態を変えるものを確認しています。

| 分野 | 確認する挙動 | 検証元 |
| --- | --- | --- |
| 数式の表記 | 数式は入力時と `.xlsx` の読み込み時に Excel の表記になります。`=sum(a2,$c$2:d3)` は `=SUM(A2,$C$2:D3)` として読み戻されます。ブックにないシート名の修飾子は、外部リンクを追加します。 | [Golden: `entry_canonical`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/entry_canonical.golden.json)、[数式エンジン](/ja/workbook/formula-engine)。 |
| 数式入力 | `1.50` を `1.5`、数値に接する単項 `+5` を `5` として保存し、拒否する空白は変更前にエラーにします。セル、定義名、条件付き書式、入力規則で共通の入力規則を使います。 | [数式入力の回帰テスト](https://github.com/libraz/formulon/blob/main/tests/c_api/formulon_c_formula_entry_test.cpp)、[シート・セル・構造](/ja/workbook/operations)。 |
| 数式のネスト | 関数呼び出しが 65 段を超えてネストした数式は拒否されます（`setFormula` は `parseError.code` が `NestedFormulaTooDeep` の構文エラーを送出します）。丸括弧 256 段、単項符号 1024 個までは解析と評価ができます。 | [エラーモデル](/ja/compatibility/errors#formula-syntax-errors)。 |
| 読み込み時の計算 | 読み込んだブックは、Excel が保持するはずの場合にキャッシュ値を保ちます。手動計算のブック、または現在の Excel が保存した自動計算のブックは、ファイルが古いと記録した部分だけを再計算します。`recalcFull()` はすべてを再計算します。 | [再計算](/ja/workbook/recalculation)。 |
| シート名 | アポストロフィで始まる、または終わる名前は、追加と名前変更で拒否され、ファイルの読み込みも失敗します。大文字小文字を問わず `History` は、Excel と同じく `win-*` プロファイルでは拒否、`mac-*` プロファイルでは受け付けます。 | [ステータス](/ja/compatibility/errors#statuses-returned-by-argument-and-structure-checks)。 |
| 旧来の配列数式 | 起点以外のメンバーへの編集は、ブロックを変えずに拒否します。すべてのメンバーセルが、ブロックの数式に基づいて `FORMULATEXT` と `ISFORMULA` に答えます。 | [動的配列](/ja/workbook/dynamic-arrays)。 |
| 入力規則 | 自己参照する式は、範囲や間接参照も含めて入力候補を使い、保存済みセルは変更せずに判定します。 | [入力候補の回帰テスト](https://github.com/libraz/formulon/blob/main/tests/unit/validation_eval_test.cpp)、[フィルターと入力規則](/ja/workbook/filters-validation)。 |
| テーブル | 見出しセルへの入力は列名を変更し、見出し行と集計行の切り替えはそのセルを書き込み・削除します。 | [テーブルとオートフィルター](/ja/workbook/tables-autofilter)。 |
| 構造の編集 | 挿入行は上の行の書式と高さ、挿入列は左の列の書式と幅を引き継ぎます。スパークラインは複製し、非表示状態とアウトラインレベルは引き継ぎません。データテーブル、旧来の配列ブロック、ピボットテーブルを横切る挿入と削除は `StatusCode.PreconditionFailed` で拒否します。 | [シート・セル・構造](/ja/workbook/operations)。 |
| ピボットテーブル | Windows ja-JP の `blank_row_item_label` は出力グリッド、ラベル、総計を照合します。`(North,100)`、`(blank,50)`、`(South,200)`、`(blank,25)` から、空白ラベルのグループは `75`、総計は `375` になります。埋まっているセルへ広がるレポートは、`#SPILL!` でブロックされたままになります。 | [ワークブックの golden](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/win-365-ja_JP/golden_wb/pivot_basic.golden.json)、[ピボットテーブル](/ja/workbook/pivots)。 |
| グラフ | 系列キャッシュは空白・文字列・論理値・エラーを区別します。構造の編集に参照が追随し、保存時には保持しているセル値からキャッシュを更新します。データと構造の検証であり、グラフ描画の一致は対象外です。 | [グラフデータの golden](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden_chart/data.golden.json)、[保存の回帰テスト](https://github.com/libraz/formulon/blob/main/tests/unit/chart/chart_save_test.cpp)、[グラフ](/ja/workbook/charts)。 |

リンク先の golden は Excel の取得値です。回帰テストにはエンジンと API の契約を固定するものもあり、回帰テストだけを新たな Excel 実測とは扱いません。読み取り・編集・保存の対応範囲は、各機能ページで説明しています。

## 次に読む

- [残っている差分](/ja/compatibility/edge-cases/differences) — Formulon と Excel の結果がまだ異なる、追跡中のケース。
- [ワークブックエンジン](/ja/workbook/) — これらの検証が対象とする、読み取り・編集・保存のモデル。
