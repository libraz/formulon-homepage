---
description: 'Formulon の文字列比較が、ロケールと Excel が動く OS にどう従うかを説明します。かなと全角・半角の同一視、半角の長音記号、Mac 版と Windows 版の答えの違い、文字位置を扱います。'
---

# ロケールと OS による文字列の違い

2 つの文字列が一致するかどうかは、ロケールと、Excel が動いている OS によって変わります。Formulon は、各答えを取得したプロファイルのもとで返します。

## ロケールによる同一視

日本語プロファイルの `SUMIF` の条件では、次の組を次のように比較します。

| 組 | 日本語プロファイル |
| --- | --- |
| ひらがなとカタカナ | 同じ文字 |
| 全角と半角 | 同じ文字 |
| 丸数字と通常の数字 | 同じ文字 |
| `ß` / `ss` | 同じ |
| `ä` / `a` | 違う |
| かなに続く長音記号 `ー` | 伸ばす母音と同じ。英語とドイツ語のプロファイルでは別の文字 |

Mac ja-JP は、半角の長音記号 `ｰ`（U+FF70）と半角の濁点を、独自の規則で並べます。`"ﾃﾞｰﾀ"<"データ"` は `TRUE` で、`ﾃーﾀ`、`テータ`、`テー`、`デー` との同じ比較も `TRUE` です（[golden: `collation_prolonged_mark`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/collation_prolonged_mark.golden.json)）。コードポイントによる比較では `ﾃ`（U+FF83）が `デ`（U+30C7）の後ろに並び、`FALSE` になります。

## Mac 版と Windows 版の違い {#text-by-host}

同じロケールでも、Mac 版と Windows 版の Excel は答えが違います。

| 数式 | Mac ja-JP | Windows ja-JP |
| --- | --- | --- |
| `A1` に `ア` があるときの `=MATCH("あ",A1:A3,0)` | `1` | `#N/A` |
| `=CODE("髙")` | `95` | `38526` |
| `=LENB("â")` | `2` | `1` |

`CODE` と `LENB` は、それぞれのプラットフォームの古い文字セットに基づいて答えます。Windows ja-JP ではハングルが CP932 の 1 バイト `?` として扱われ、`CODE("한")` は 63、`LENB("한글")` は 2 です。

プラットフォームに依存しないケースも 2 つあります。`COUNTIF` のワイルドカードは文字列にしか一致しないので、`"12*"` は数値の 1213 を数えません。`ヴ` は半角 1 文字で表せないので、`ASC` はそのまま返します。

<CompatCasesDemo group="text" />

## 文字位置

文字位置は、プロファイルではなくワークブックの[互換性バージョン](/ja/workbook/calculation-settings#compatibility-version)で決まります。

| ワークブック | `=LEN("😀")` | `LEN`、`MID`、`FIND`、`SEARCH`、`REPLACE` での BMP 外の文字 |
| --- | --- | --- |
| バージョン 2（新しいワークブックはすべてこれです） | `1` | 1 文字分 |
| バージョン 1（バージョンを持たないファイルから読み込んだものを含みます） | `2` | 2 文字分 |

Mac ja-JP の[文字列の golden](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/text.golden.json)では、バージョン 2 のワークブックで `=LEN("😀")` が `1`（`supp_len_emoji`）、`=FIND("b","a😀b𐐨c𠀀d")` が `3`（`supp_find_after_astral`）です。バージョン 1 と 2 は Mac の Excel で実測し、Windows 側はバージョン 2 のワークブックの Windows ja-JP の golden に基づいています。

## 次に読む

- [文字列の比較と並べ替え](/ja/compatibility/text-collation) — 大文字と小文字を区別せずに比較する関数と、完全一致で比較する関数。
- [検索・共通部分・スピル](/ja/compatibility/edge-cases/lookup-spill) — 検索の経路と配列の形状。
