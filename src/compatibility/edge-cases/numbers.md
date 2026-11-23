---
description: 'Where Excel snaps floating-point residues to zero, how it rounds to 15 digits, and the solver and distribution results Formulon reproduces exactly.'
---

# Numbers and Rounding

Excel does not return the raw IEEE 754 result of every calculation, and it does not round every result to the displayed decimal either. Each path below has its own rule, and Formulon follows each one.

## Where a residue becomes zero

`0.5-0.4-0.1` leaves about `-2.78E-17` in binary floating point. Excel replaces that residue with 0 only in specific places:

| Formula | Excel | Rule |
| --- | --- | --- |
| `=0.5-0.4-0.1` | `0` | At the outermost `+` or `-` of a cell formula, a result within eight units in the last place (ULPs) of zero, scaled by the left operand's binary exponent, becomes 0. |
| `=(0.5-0.4-0.1)` | `-2.7755575615628914E-17` | Parentheses around the expression remove the outermost-operation rule. |
| `=0.5-0.4-0.1=0` | `FALSE` | A comparison sees the raw result. |
| `=SUM(0.5,-0.4,-0.1)` | `0` | `SUM`, `AVERAGE`, `SUBTOTAL` and `AGGREGATE` apply the rule to the final addition only, scaled by the partial sum before it. |
| `=SUMIF(A1:A3,"<>x")` over the same three numbers | `-2.7755575615628914E-17` | `SUMIF` does not apply it. |

Each row tests a separate path, so matching one does not establish the others. Snapping every intermediate addition instead of the last one changes the result of longer sums. Windows profiles also apply the measured Windows rounding rules to the arithmetic paths that differ from Mac Excel.

## Digits, rounding and formats

- Turning a number into text keeps 15 significant digits: `=VALUETOTEXT(1234567890123456)` is `"1234567890123450"`.
- Text-to-number conversion also keeps 15 significant digits, by truncation.
- The `ROUND` family, `ROUNDUP` included, rounds from a 15-significant-digit decimal representation, so binary noise adds no unit: `ROUNDUP(0.1+0.2,1)` is 0.3.
- `MROUND` works on the binary value rather than the decimal you typed: `=MROUND(6.05,0.1)` is 6.
- A negative base takes an odd root but not every fractional power: `=(-8)^(1/3)` is `-1.9999999999999998`, while `=(-8)^(2/3)` is `#NUM!`.
- Multiplication, `^` and `POWER` flush subnormal results (below the normal double range) to zero.
- Number formats have their own rules: a fraction format's integer part takes the locale's group separator, a subnormal scientific exponent follows the integer placeholder count, and the 127-decimal cap is checked on the stored format.

Applying one decimal-rounding rule everywhere would change these results.

<CompatCasesDemo group="float" />

## The last digits in the goldens

These committed Mac ja-JP goldens show why the last digits matter. Each case has effective absolute and relative tolerances of zero, at suite level or through a case override, and each golden records the Excel build, capture time, inputs and comparison settings. They are source regression cases, separate from the browser table above.

| Formula | Captured numeric result | What it checks |
| --- | --- | --- |
| `=NUMBERVALUE("9999999999999999")` | `9999999999999990` | Text-to-number conversion truncates to Excel's significant-digit limit. [Golden: `integer_digits_truncated`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/numbervalue_rules.golden.json). |
| `=ROUNDUP(2.675,2)` | `2.6799999999999997` | The result can display as `2.68` while differing in its underlying double. [Golden: `round_digit_string_roundup_cents`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/math.golden.json). |
| `=ROUND(99.995,2)` | `100` | Decimal rounding carries into the integer part. [Golden: `round_digit_string_round_carry`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/math.golden.json). |
| `=RATE(10,-100,1000)` | `-1.963351707292562E-10` | The solver keeps Excel's small nonzero residual instead of an exact zero. [Golden: `rate_zero_outcome`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/financial.golden.json). |
| `=NORM.DIST(17.947,-3.482,1.962,FALSE)` | `2.538700187017102E-27` | A small nonzero distribution tail must not disappear under a loose absolute tolerance. [Golden: `norm_dist_pdf_far_tail`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/distributions.golden.json). |
| `=NORM.DIST(39,1,1,FALSE)` | `0` | A separate case checks the tail that Excel flushes to zero. [Golden: `norm_dist_pdf_flushed`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/distributions.golden.json). |

## Solvers and distributions

`RATE`, `IRR`, `XIRR` and `YIELD` follow Excel's solver behaviour, including starting guesses and failure conditions. Distribution tails and inverses, variance under cancellation, and regression with dependent columns exercise different numerical paths, which a simple payment or average never reaches. Inputs and comparison settings are recorded in the [RATE / IRR](https://github.com/libraz/formulon/blob/main/tests/oracle/cases/financial.yaml), [XIRR](https://github.com/libraz/formulon/blob/main/tests/oracle/cases/xirr_search.yaml), [YIELD](https://github.com/libraz/formulon/blob/main/tests/oracle/cases/financial_dcc.yaml) and [regression](https://github.com/libraz/formulon/blob/main/tests/oracle/cases/regression_advanced.yaml) suites.

## The same bits on every host

`EXP`, `LN`, `LOG`, `LOG10`, `POWER`, `SIN`, `COS`, `TAN`, `SEC`, `CSC`, `COT`, `ASIN`, `ACOS`, `ATAN`, `ACOT` and `ATAN2` compute without the host math library and return the same bits on every host, so a native and a WASM build agree. The functions built on them use the same computation: the distributions and their inverses, the financial functions, `LINEST`, `LOGEST`, the `IM*` functions, and the engine's other internal exponentials, logarithms, powers and trigonometry.

## Read next

- [Dates and times](/compatibility/edge-cases/dates) — date serials, Japanese eras and the 1904 system.
- [How far compatibility goes](/compatibility/edge-cases) — the other areas and what a passing comparison establishes.
