---
description: 'How Formulon follows Excel on blank cells and empty text, text read as a number or a logical value, and which error wins when several arguments fail.'
---

# Blanks, Coercion and Error Order

## Three kinds of nothing

Excel distinguishes a cell that was never written, a cell holding a zero-length text constant, and a formula that returns `""`. `COUNTIF` tells them apart:

| Cell | `COUNTIF(…,"")` counts it | `COUNTIF(…,"=")` counts it |
| --- | --- | --- |
| Never written | Yes | Yes |
| Zero-length text constant | Yes | No |
| Formula returning `""` | Yes | No |

<SheetFigure figure="blank-kinds" />

- `CELL("contents")` of a blank cell is still a blank. With `A1` empty, `=ISBLANK(CELL("contents",A1))` is `TRUE`, `LEN` of it is `0` and `&""` gives `""`, although `=CELL("contents",A1)` alone shows `0`.
- An empty delimiter is refused rather than ignored: `=TEXTSPLIT("a,b","")` is `#VALUE!`, as is a `TEXTSPLIT` with neither a column nor a row delimiter. A row delimiter alone splits the text into a column.

## Text read as a logical value or a number

- `IF` accepts the text `"TRUE"` but not `"  TRUE  "`; `AND` trims the spaces and accepts it. `SUM` rejects `"TRUE"` typed as an argument.
- `TRUE=1` is `FALSE`: a logical value and a number are never equal.
- A logical value in a matrix is not read as 1 or 0. `MMULT`, `MINVERSE`, `MDETERM`, `LINEST`, `LOGEST`, `TREND` and `GROWTH` return `#VALUE!` when a range they treat as a matrix holds `TRUE` or `FALSE`.
- Under the Japanese profile, `VALUE` accepts a leading `¥` but not a trailing `円`.
- `VALUE` and text-to-number coercion reject a grouped number only when its first group is all zeros: `046.565.118` parses in `de-DE` and `043,472` in `en-US`, while `000.509` in `de-DE` and `0,123` in `en-US` are `#VALUE!`.

## Which error wins

When several arguments fail, the result is the error of the first one the function checks, in Excel's order. The order is not the same for every function:

| Check order | Functions | Example |
| --- | --- | --- |
| From the first argument | Most functions | `=FLOOR("x",1/0)` is `#VALUE!`, for the text, not `#DIV/0!`. |
| From the last argument | `DELTA`, `GESTEP`, `RANDBETWEEN`, `VALUETOTEXT` and the base conversions such as `DEC2BIN` and `HEX2OCT` | `=DELTA(1/0,"x")` is `#VALUE!`. |
| Single-value arguments before the cells of an array or range argument | `LARGE`, `SMALL`, `PERCENTILE`, `QUARTILE`, `TRIMMEAN`, `PERCENTRANK`, `IRR`, `MIRR`, `TEXTJOIN` | In `LARGE(A1:A3,"x")` the failing `k` wins over an error cell in `A1:A3`. |
| A one-cell data argument before the options | `SORT`, `SORTBY`, `UNIQUE`, `EXPAND`, `WRAPCOLS`, `WRAPROWS`, `GROUPBY`, `PIVOTBY`, `T.TEST`, `TTEST` | An error cell inside a multi-cell data argument still ranks after the options. |
| A computed array before a bad format | `ARRAYTOTEXT` | |
| By position across values and timeline, the value first at the same position | `FORECAST.ETS` and its siblings | |
| Cell by cell, in position order, inside a range too | `GCD` and `LCM`, which read every value as given | With `A2` = `"x"` and `B2` = `=1/0`, `=GCD(A2:B2)` is `#VALUE!`; swap the two cells and it is `#DIV/0!` ([golden: `range_raw_order`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/range_raw_order.golden.json)). |

With `=1/0`, `=NA()` and `5` in `A1:A3`, `=VALUETOTEXT(A1)` returns `#DIV/0!`, while `=ARRAYTOTEXT(A1:A3)` writes the errors as text: `#DIV/0!, #N/A, 5`.

<SheetFigure figure="error-order" />

## Union references

`GCD`, `LCM`, `MULTINOMIAL`, `IMSUM`, `IMPRODUCT`, `CONCAT` and the text arguments of `TEXTJOIN` return `#VALUE!` for a parenthesised union such as `(A1:A2,C1:C2)`, even a union of one area with itself. `SUM`, `COUNT` and `AND` read every area of a union. A union returned by `LET` is the same reference, so `SUM(LET(u,(A1,B1),u))` sums both cells and `GCD` refuses it.

<CompatCasesDemo group="coercion" />

## Read next

- [Text by locale and host](/compatibility/edge-cases/text) — when two strings match under each profile.
- [Error model](/compatibility/errors) — every error value and status the engine returns.
