---
description: 'Formulon が、Excel の検索経路、空白の検索値、暗黙の共通部分、スピルを妨げるもの、IF と CHOOSE が選ぶ参照、配列に持ち上げられる関数で Excel にどう従うかを説明します。'
---

# 検索・共通部分・スピル

## 近似検索の経路

近似検索は整列済みの入力を前提とします。Formulon は Excel が実際に調べる行をたどるため、未整列の範囲でも Excel と同じ結果を返します。`A1:A3` が `30`、`10`、`20` のとき、`=MATCH(15,A1:A3,1)` は `2` を返します（[golden: `match_unsorted_with_approx`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/lookup.golden.json)、許容誤差 0）。これは 1 つの実測上の検索経路を固定する例です。近似検索で必要な整列済みの入力を、未整列でもよいとする保証ではありません。

列全体の参照は、データの後ろの空白セルを含む宣言された長さで検索するため、範囲を区切った場合と異なる行を調べます。`C1:C4` が `10`、`20`、`30`、`1`、`D1:D4` が `100` から `400` のとき、結果は次のとおりです。

| 数式 | Excel |
| --- | --- |
| `=MATCH(15,C1:C4,1)` | `1` |
| `=MATCH(15,C:C,1)` | `4` |
| `=LOOKUP(15,C1:C4,D1:D4)`、`=VLOOKUP(15,C1:D4,2,TRUE)` | `100` |
| `=LOOKUP(15,C:C,D:D)`、`=VLOOKUP(15,C:D,2,TRUE)` | `400` |

ケースは [`lookup_approx_whole_axis` の golden](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/lookup_approx_whole_axis.golden.json)にあり、許容誤差は 0 です。

`MATCH` は、Excel と同じく `lookup_array` を範囲か配列としてだけ受け取ります。`=MATCH(1,1,0)` と `=MATCH(1,1/(A1<>""),0)` は `#N/A` を返し、1 セルの参照と `{1}` は 1 セルの範囲として扱います。

## 空白の検索値

空白または省略した検索値の読み方は、2 つの検索関数の系統で異なります。

| | `VLOOKUP`、`HLOOKUP`、`MATCH`、`LOOKUP` | `XLOOKUP`、`XMATCH` |
| --- | --- | --- |
| 空白の検索値の読み方 | `0` | 空白 |
| 見つけるキー | `0` のキー。空白、`"0"`、`""` のキーは見つけない | 空白のキー。`0` のキーは見つけない |
| 並べ替え済みのモード | | 空白は数値、文字列、論理値、エラーのどれよりも上に並ぶ |

どちらの系統でも `""` は `""` のキーだけを見つけ、`0` が空白を見つけることはありません。

## 暗黙の共通部分

::: info 暗黙の共通部分とスピル
値を 1 つだけ受け取る場所に範囲を書くと、数式と同じ行（または列）のセル 1 つに絞り込まれます。これが暗黙の共通部分で、`@` 演算子はこの絞り込みを明示的に指定します。複数の値を返す数式は、その値を右下方向のセルに展開します。これをスピルと呼び、展開先のセルが 1 つでも埋まっていると `#SPILL!` を返します。
:::

<DiagramGrid :panels="[
  {
    title: 'C1 の =@A1:A5',
    regions: [
      { range: 'A1:A5', label: 'A1:A5: 範囲', tone: 'card' },
      { range: 'A1', label: 'A1: 1 行目のセル。C1 の結果', tone: 'alt' },
      { range: 'C1', label: 'C1: 数式', tone: 'outline' }
    ]
  },
  {
    title: 'C1 の =@A3:A8',
    regions: [
      { range: 'A3:A8', label: 'A3:A8: 1 行目なし、C1 は #VALUE!', tone: 'card' },
      { range: 'C1', label: 'C1: 数式', tone: 'outline' }
    ]
  }
]" caption="数式と同じ行がセルを決めます。その行にセルがない範囲は #VALUE! です。" />

1 セルだけの範囲は例外です。`=@D1:D1` はどの行や列に書いても `D1` の値を返し、`D1` が空なら `0` を返します。

## スピルを妨げるもの

- `=""` を持つセルは空に見えますが、スピルを妨げます。
- 結合セルもスピルを妨げます。ただし 1 セルだけの結果は、結合範囲の左上のセルに置けます。

## 関数が選ぶ参照

`IF` と `CHOOSE` は、選んだ参照を 3-D 参照も含めてそのまま渡します。`IFS` と `SWITCH` は渡しません。`Sa!A1` が 3、`Sb!A1` が 4 のとき、結果は次のとおりです（[golden: `selected_arm_3d`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/selected_arm_3d.golden.json)）。

| 数式 | Excel |
| --- | --- |
| `=SUM(IF(TRUE,Sa:Sb!A1))` | `7` |
| `=SUM(CHOOSE(1,Sa:Sb!A1))` | `7` |
| `=SUM(IFS(TRUE,Sa:Sb!A1))` | `#VALUE!` |
| `=SUM(SWITCH(1,1,Sa:Sb!A1))` | `#VALUE!` |

## 配列に持ち上げられる関数

値を 1 つ受け取る関数に配列を渡すと、要素ごとに 1 つの結果を返します。各要素は Excel の規則にそれぞれ従います。

### 検索関数

`=VLOOKUP(A1:A2,D1:E2,3,FALSE)` では、列番号 `3` はどの要素にとっても不正ですが、キー自体がエラーの要素はそのキーのエラーを返します。`=LOOKUP({100;5},A1:A3,B1:B3)` は各キーを個別に検索して 2 つの結果を縦に並べて返し、エラーのキーはその位置にエラーを返します。

### `WORKDAY` と `NETWORKDAYS` の系統

`WORKDAY`、`WORKDAY.INTL`、`NETWORKDAYS`、`NETWORKDAYS.INTL` は、開始日、日数、終了日の引数に配列を渡すと要素ごとに結果を返します。`=WORKDAY(45292,{1,2})` は 2 つの日付をスピルします。ただし、これらの引数に複数セルの参照を渡しても要素ごとには計算しません。`=WORKDAY(45292,A1:A2)` は `#VALUE!` を返し、計算結果の配列 `=WORKDAY(45292,A1:A2*1)` はスピルします。`.INTL` 形式の週末の引数は、配列でも参照でも要素ごとに計算します。祭日の引数は常に 1 つの一覧として読みます。ほかの引数がエラーの場合は、すべての要素がそのエラーになります。`=WORKDAY(NA(),{1,2})` は `#N/A` を 2 つ返します。`.INTL` 形式の週末の配列にあるエラーの要素は不正な週末として扱われ、`WORKDAY.INTL` では `#NUM!`、`NETWORKDAYS.INTL` では `#VALUE!` になります。

### `TAKE` と `DROP`

行数や列数に配列や複数セルの参照を渡すと、数ごとに 1 つの結果を返します。各結果は、その数で取り出した部分の左上のセルです。`=TAKE({1,2;3,4},{1;2})` は `{1;1}` を返します。何も残らない数の要素は `#CALC!` になるため、`=DROP({1,2;3,4},{1;2})` は `{3;#CALC!}` を返します。数に配列を渡した場合、元の配列がエラーならすべての要素がそのエラーになり、`=TAKE(A1:B2,{1;2})` のように元が参照ならすべての要素が `#VALUE!` になります。

### 値の配列に対する `ROW` と `COLUMN`

参照ではなく `IF` の結果のような値の配列に対しては、`#N/A` の要素は `#N/A` のまま、それ以外の要素は `#VALUE!` になります。そのため `=SUM(ERROR.TYPE(ROW(IF({1;0;1}=1,{5;6;7},NA()))))` は `13` です（[golden: `row_column_values`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/row_column_values.golden.json)）。

<CompatCasesDemo group="spill" />

## 次に読む

- [動的配列](/ja/workbook/dynamic-arrays) — ワークブックモデルでのスピル範囲、アンカー、`#SPILL!`。
- [編集と保存](/ja/compatibility/edge-cases/workbook) — 次の編集や保存の後にも一致が必要なもの。
