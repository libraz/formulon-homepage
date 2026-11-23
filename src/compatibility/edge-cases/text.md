---
description: 'How text matching follows the locale and the host Excel runs on: kana and width folding, Mac versus Windows answers, and character positions.'
---

# Text by Locale and Host

Whether two strings match depends on the locale and on the operating system Excel runs on. Formulon returns each answer under the profile that captured it.

## Folding by locale

Under the Japanese profiles, `SUMIF` criteria compare these pairs as follows:

| Pair | Japanese profiles |
| --- | --- |
| Hiragana and katakana | Same character |
| Full-width and half-width forms | Same character |
| Circled and plain digits | Same character |
| `ß` / `ss` | Same |
| `ä` / `a` | Different |
| Long-vowel mark `ー` after a kana | Folded into the vowel it extends; the English and German profiles keep it distinct |

Mac ja-JP orders the half-width prolonged sound mark `ｰ` (U+FF70) and a half-width voicing mark by a rule of their own: `"ﾃﾞｰﾀ"<"データ"` is `TRUE`, and so is the same comparison against `ﾃーﾀ`, `テータ`, `テー` and `デー` ([golden: `collation_prolonged_mark`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/collation_prolonged_mark.golden.json)). A comparison by code point puts `ﾃ` (U+FF83) after `デ` (U+30C7) and answers `FALSE`.

## Mac and Windows disagree {#text-by-host}

Mac and Windows Excel give different answers in the same locale:

| Formula | Mac ja-JP | Windows ja-JP |
| --- | --- | --- |
| `=MATCH("あ",A1:A3,0)` with `ア` in `A1` | `1` | `#N/A` |
| `=CODE("髙")` | `95` | `38526` |
| `=LENB("â")` | `2` | `1` |

`CODE` and `LENB` answer from each platform's own legacy character set. On Windows ja-JP, Hangul is the single CP932 byte `?`, so `CODE("한")` is 63 and `LENB("한글")` is 2.

Two cases do not depend on the platform. A `COUNTIF` wildcard matches text only, so `"12*"` skips the number 1213. `ASC` leaves `ヴ` as it is, because no single half-width character represents it.

<CompatCasesDemo group="text" />

## Character positions

Character positions follow the workbook's [Compatibility Version](/workbook/calculation-settings#compatibility-version), not the profile:

| Workbook | `=LEN("😀")` | A character outside the BMP in `LEN`, `MID`, `FIND`, `SEARCH`, `REPLACE` |
| --- | --- | --- |
| Version 2, which every new workbook is | `1` | One position |
| Version 1, including a loaded file that carries no version | `2` | Two positions |

The Mac ja-JP [text goldens](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/text.golden.json) record `=LEN("😀")` as `1` (`supp_len_emoji`) and `=FIND("b","a😀b𐐨c𠀀d")` as `3` (`supp_find_after_astral`) in a version 2 workbook. Versions 1 and 2 were measured on Mac Excel; the Windows side rests on the Windows ja-JP goldens of version 2 workbooks.

## Read next

- [Text comparison and sorting](/compatibility/text-collation) — which functions compare case-insensitively and which compare exactly.
- [Lookups, intersection and spills](/compatibility/edge-cases/lookup-spill) — search paths and array shape.
