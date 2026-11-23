---
description: 'Formulon が、空白セルと空文字列、数値や論理値に見える文字列、複数の引数が失敗したときに優先されるエラー、複数範囲の参照で Excel にどう従うかを説明します。'
---

# 空白・型変換・エラーの優先順位

## 3 種類の「何もない」

Excel は「何もない」状態を 3 種類区別します。一度も書き込まれていないセル、長さ 0 の文字列定数を持つセル、`""` を返す数式です。`COUNTIF` はこの 3 つを区別します。

| セル | `COUNTIF(…,"")` で数える | `COUNTIF(…,"=")` で数える |
| --- | --- | --- |
| 一度も書き込まれていない | 数える | 数える |
| 長さ 0 の文字列定数 | 数える | 数えない |
| `""` を返す数式 | 数える | 数えない |

<SheetFigure figure="blank-kinds" />

- 空のセルに対する `CELL("contents")` も空のままです。`A1` が空のとき、`=ISBLANK(CELL("contents",A1))` は `TRUE`、その `LEN` は `0`、`&""` の結果は `""` ですが、`=CELL("contents",A1)` だけを入力したセルには `0` と表示されます。
- 空の区切り文字は無視されずにエラーになります。`=TEXTSPLIT("a,b","")` は `#VALUE!` で、列の区切り文字も行の区切り文字も指定しない `TEXTSPLIT` も `#VALUE!` です。行の区切り文字だけを指定すると、文字列を縦に分割します。

## 論理値や数値として読まれる文字列

- `IF` は文字列 `"TRUE"` を受け付けますが、`"  TRUE  "` は受け付けません。`AND` は前後の空白を取り除いて受け付けます。`SUM` は引数に直接書いた `"TRUE"` を拒否します。
- 論理値と数値は等しくならないので、`TRUE=1` は `FALSE` です。
- 行列の中の論理値は 1 や 0 としては読みません。`MMULT`、`MINVERSE`、`MDETERM`、`LINEST`、`LOGEST`、`TREND`、`GROWTH` は、行列として扱う範囲に `TRUE` や `FALSE` があると `#VALUE!` を返します。
- 日本語プロファイルの `VALUE` は先頭の `¥` を受け付けますが、末尾の `円` は受け付けません。
- `VALUE` と文字列から数値への変換は、先頭の桁グループがすべて 0 のときだけ、桁区切り付きの数値を拒否します。`046.565.118` は `de-DE`、`043,472` は `en-US` で解釈できますが、`de-DE` の `000.509` と `en-US` の `0,123` は `#VALUE!` です。

## 優先されるエラー

関数の複数の引数が失敗する場合、結果は Excel と同じ順序で関数が最初に検査した引数のエラーになります。この順序は関数ごとに異なります。

| 検査順 | 関数 | 例 |
| --- | --- | --- |
| 最初の引数から | ほとんどの関数 | `=FLOOR("x",1/0)` は `#DIV/0!` ではなく、文字列による `#VALUE!` です。 |
| 最後の引数から | `DELTA`、`GESTEP`、`RANDBETWEEN`、`VALUETOTEXT`、`DEC2BIN` や `HEX2OCT` などの基数変換関数 | `=DELTA(1/0,"x")` は `#VALUE!` です。 |
| 単一の値の引数を、配列や範囲の引数のセルより先に | `LARGE`、`SMALL`、`PERCENTILE`、`QUARTILE`、`TRIMMEAN`、`PERCENTRANK`、`IRR`、`MIRR`、`TEXTJOIN` | `LARGE(A1:A3,"x")` では、`A1:A3` のエラーのセルより、失敗した `k` のエラーが優先されます。 |
| 1 セルのデータ引数を、オプションより先に | `SORT`、`SORTBY`、`UNIQUE`、`EXPAND`、`WRAPCOLS`、`WRAPROWS`、`GROUPBY`、`PIVOTBY`、`T.TEST`、`TTEST` | 複数セルのデータ引数の中のエラーのセルは、引き続きオプションより後になります。 |
| 計算で求めた配列を、不正な書式より先に | `ARRAYTOTEXT` | |
| 値とタイムラインを通して位置順に、同じ位置では値を先に | `FORECAST.ETS` と関連関数 | |
| 範囲の中でも、セルごとに位置順に | 値を与えられたとおりに読む `GCD` と `LCM` | `A2` が `"x"`、`B2` が `=1/0` のとき、`=GCD(A2:B2)` は `#VALUE!` です。2 つのセルを入れ替えると `#DIV/0!` になります（[golden: `range_raw_order`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/range_raw_order.golden.json)）。 |

`A1:A3` が `=1/0`、`=NA()`、`5` のとき、`=VALUETOTEXT(A1)` は `#DIV/0!` を返しますが、`=ARRAYTOTEXT(A1:A3)` はエラーを文字列として書き出し、`#DIV/0!, #N/A, 5` になります。

<SheetFigure figure="error-order" />

## 複数範囲の参照

`GCD`、`LCM`、`MULTINOMIAL`、`IMSUM`、`IMPRODUCT`、`CONCAT` と `TEXTJOIN` の文字列の引数は、`(A1:A2,C1:C2)` のような括弧で囲んだ複数範囲の参照に対して、同じ範囲を 2 つ並べた場合も含めて `#VALUE!` を返します。`SUM`、`COUNT`、`AND` は複数範囲の参照のすべての範囲を読みます。`LET` が返す複数範囲の参照も同じ参照として扱うので、`SUM(LET(u,(A1,B1),u))` は両方のセルを合計し、`GCD` は受け付けません。

<CompatCasesDemo group="coercion" />

## 次に読む

- [ロケールと OS による文字列の違い](/ja/compatibility/edge-cases/text) — プロファイルごとの、2 つの文字列が一致する条件。
- [エラーモデル](/ja/compatibility/errors) — エンジンが返すすべてのエラー値とステータス。
