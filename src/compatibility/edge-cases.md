---
description: 'See where Formulon matches Excel down to rounding residues, date serials, text coercion, error precedence and spills, using captured Excel values.'
---

# How Far Compatibility Goes

Formulon follows Excel's observed results down to rounding residues, text coercion, error precedence and array shape. It also reproduces the stored formula text and workbook behaviour that affect the next edit or save. The reference is a captured Excel result for a named profile and build.

These pages show selected cases and the regression evidence behind them; they are not a complete inventory of Excel behaviour. [Formula coverage](/compatibility/formula-coverage) describes which functions run locally, and [Oracle testing](/compatibility/oracle-testing) explains how results are compared.

## Areas

| Area | One case from it |
| --- | --- |
| [Numbers and rounding](/compatibility/edge-cases/numbers) | `=0.5-0.4-0.1` is `0`, while `=(0.5-0.4-0.1)` keeps `-2.78E-17`. |
| [Dates and times](/compatibility/edge-cases/dates) | `=N(DATE(1900,2,29))` is `60`: Excel keeps a day that never existed. |
| [Blanks, coercion and error order](/compatibility/edge-cases/coercion) | `=FLOOR("x",1/0)` is `#VALUE!`, the error of the argument checked first. |
| [Text by locale and host](/compatibility/edge-cases/text) | `=MATCH("あ",A1:A3,0)` finds `ア` on Mac Excel and returns `#N/A` on Windows Excel. |
| [Lookups, intersection and spills](/compatibility/edge-cases/lookup-spill) | `=MATCH(15,C:C,1)` reads different rows from `=MATCH(15,C1:C4,1)` and returns another answer. |
| [Edits and saves](/compatibility/edge-cases/workbook) | `=sum(a1)` is stored as `=SUM(A1)`, the spelling Excel writes back. |
| [Remaining differences](/compatibility/edge-cases/differences) | The tracked cases where the two engines still differ, and why. |
| [Checking another application](/compatibility/edge-cases/evaluate) | The same cases as a CSV test set for any application that claims Excel compatibility. |

## What is checked

| Surface | What has to agree with Excel |
| --- | --- |
| Calculated value | The underlying number, text, Boolean, error or blank; a matching rounded display is not enough. |
| Evaluation rules | Which inputs are coerced or ignored, which error wins, and whether a result is a scalar or an array. |
| Stored formula and workbook state | Formula spelling, legacy array edits, inserted formats, pivot cells, and chart references and caches. |

## Reading the live tables

Each area page runs its cases in the browser against the engine on the page.

- **Plausible answer** is what a straightforward implementation tends to return: IEEE 754 arithmetic as-is, a standard calendar library, plain Unicode string comparison. It is reasonable but not what Excel gives, so a workbook built in Excel would recalculate differently. The column illustrates a possible implementation; it is not a benchmark of another product. A dash means no contrasting answer is shown.
- **Excel** is the value captured from Excel. `mac-365-ja_JP` means Mac Excel 365 with the Japanese locale; see [Locale profiles](/compatibility/locale-profiles).
- **Formulon** is computed live when the table scrolls into view. Seed cells are listed under the formula, which sits in `Z1`. The runtime version appears on each demo; during release preparation it can be an earlier published version than the documentation target.

## What a passing comparison establishes

| Comparison | Meaning |
| --- | --- |
| Live tables on these pages | Numbers compare as doubles with no tolerance; text, errors and Booleans compare in their shown form. |
| Exact oracle case | Its effective absolute and relative tolerances are both zero. A suite tolerance can be overridden per case. |
| Tolerant or specialized oracle case | Agreement holds only under that case's effective tolerance or named comparison mode. |
| Skipped case | No value agreement is established. Skips are classified in [Remaining differences](/compatibility/edge-cases/differences). |

## How the captures are kept current

- Formulon has 28 profiles. Fifteen are measured directly: all 14 Mac locales and Windows `ja_JP`. The other 13 Windows profiles are estimated from the Mac captures plus the Windows host rules.
- The formula captures for every Mac locale run as tests in CI. A result that differs from a capture fails the build unless a divergence entry covers it, and a divergence entry with no case behind it fails as well.
- Workbook-level behaviour (PivotTables, print layout) is captured from Windows Excel `ja_JP`, where Excel's automation interface is reliable.

[Oracle testing](/compatibility/oracle-testing) describes the capture tracks and how a failure is triaged, and [Compatibility model](/compatibility/model) explains the profile model.

## What this does not promise

Matching these cases does not make every workbook match every Excel build. The Windows profiles other than `ja_JP` are estimates, Excel itself changes between builds, and a workbook may use a function family covered less densely than the ones shown here. Pin the profile your users run with `wb.setProfileId()`, and keep a few of your own workbooks with known Excel results as fixtures.

## Read next

- [Formula coverage](/compatibility/formula-coverage) — which functions are implemented.
- [Locale profiles](/compatibility/locale-profiles) — the 28 profiles and how to pin one.
- [Oracle testing](/compatibility/oracle-testing) — how captures are taken and checked.
