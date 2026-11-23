---
description: 'A set of formulas with values captured from Excel, downloadable as CSV, for a quick check of any application that claims Excel compatibility.'
---

# Checking Another Application

The cases on these pages work as a quick test set for any spreadsheet application or engine that claims Excel compatibility. Each row is a formula, the cells it needs, and the value captured from Excel under the selected profile. An application that returns something else recalculates that workbook differently from Excel.

## Running the cases

1. Choose the profile. The **Profile** list above the table switches the Excel column to the values captured from that Excel: the Mac builds in 14 locales and Windows in Japanese. Set the application to the same locale, and pick the platform it claims to follow; under the Japanese locale, a note under a value shows where the other platform answers differently. Windows in other locales is not offered, because those profiles are estimated rather than captured. A row marked *not captured* has no Excel value for that profile.
2. Write the formulas as a file stores them. The formulas use English function names, `.` as the decimal separator and `,` between arguments, as in an `.xlsx` file. An application that takes localized names in its formula bar needs them entered through a file or its API instead.
3. Enter the cells. Put each listed cell in a fresh sheet. `""(text)` is a zero-length text constant, which is not the same as a blank cell or a formula returning `""`; an application with no way to store one cannot run that row.
4. Put the formula in `Z1`. The position matters for implicit intersection and spills: `=@A1:A5` is answered from row 1, and the `SEQUENCE` row expects `Z2` to be occupied.
5. Compare the stored value, not the display. Read the result through the application's API, or show it with 17 significant digits. Under the default format, `7.1000000000000005` and `7.1` both display as `7.1`.

## What a result means

- A mismatch shows that a workbook relying on that behaviour calculates differently. It does not grade the application as a whole, and some rows (the Japanese era rows, the Windows character-set rows) matter only to workbooks that use them.
- A match covers that one path. The rows inside a group are chosen because neighbouring paths follow different rules, so one passing row does not establish its neighbours.
- The **Plausible answer** column shows the value a straightforward implementation tends to return. A result equal to it usually means the application applies the textbook rule where Excel applies its own. It is left empty where the selected Excel answers differently from the profile the answer was written for.

## The cases

<CompatCaseSet />

The same rows run live against Formulon on the area pages, starting from [Numbers and rounding](/compatibility/edge-cases/numbers).

## Going further

The core repository keeps every captured case as JSON under [`tests/oracle/targets/<profile>/golden/`](https://github.com/libraz/formulon/tree/main/tests/oracle/targets/mac-365-ja_JP/golden). Each case lists its formula, its setup cells and the expected value, and each file records the Excel build and the comparison tolerance. A harness that reads those files can run the full set against another engine. [Oracle testing](/compatibility/oracle-testing) explains the format and what a golden establishes.

## Read next

- [How far compatibility goes](/compatibility/edge-cases) — the areas these cases come from.
- [Locale profiles](/compatibility/locale-profiles) — which Excel each profile was captured from.
