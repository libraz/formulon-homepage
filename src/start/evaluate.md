---
description: Evaluate a single Excel formula with Formulon from WASM, Native Node, Python, or the CLI, or against cells in an already loaded workbook.
---

# Evaluate a Formula

Evaluate a formula on its own when you need a spreadsheet result without loading a workbook file. To evaluate against cells in a workbook you already loaded, see [Evaluating against a loaded workbook](#evaluating-against-a-loaded-workbook).

::: info Excel errors are values
`#DIV/0!`, `#VALUE!`, and `#NAME?` travel as spreadsheet values. Host API failures throw `FormulonError` in JavaScript, raise `FormulonError` in Python, and exit non-zero in the CLI.
:::

<DiagramLayers
  :layers="[
    {
      title: 'Which evaluation do you need?',
      nodes: [
        { label: 'evaluateFormula / evaluate_formula', note: 'One-shot, at A1 of a blank workbook' },
        { label: 'sheet.evaluateFormula', note: 'Read-only; JS/WASM and Native Node' },
        { label: 'setFormula + recalc()', note: 'Persists; joins the dependency graph' }
      ]
    }
  ]"
  label="Three ways to evaluate a formula: a one-shot call in a blank workbook, a read-only call against a loaded workbook, and writing the formula into the workbook"
  caption="Only setFormula writes into the workbook; the other two leave it unchanged."
/>

## Run the same formula on each surface

The one-shot API evaluates the formula in a fresh workbook. This example uses the same input on WASM, Native Node, Python, and the CLI:

::: code-group

```ts [WASM]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const result = formulon.evaluateFormula('=SUM(1,2,3)')
console.log(formulon.toNative(result)) // 6
```

```ts [Native Node]
import createFormulon from '@libraz/formulon-native'

const formulon = await createFormulon()
const result = formulon.evaluateFormula('=SUM(1,2,3)')
console.log(formulon.toNative(result)) // 6
```

```python [Python]
import formulon

value = formulon.evaluate_formula("=SUM(1,2,3)")
print(value.to_python())  # 6.0
```

```sh [CLI]
formulon eval '=SUM(1,2,3)'
```

:::

`formulon.toNative(value)` turns a `Value` into a plain JavaScript value: `null` for a blank, a number, a boolean or a string. An error, array, reference or lambda value is returned as it is, so check `kind` when the formula can fail. Python's `value.to_python()` does the same and returns an `ExcelError` for an error value.

An Excel error is a value you read, not an exception you catch. Test `kind` and turn the code into Excel's text:

::: code-group

```js [JavaScript]
import createFormulon, { ErrorDisplayName, ValueKind } from '@libraz/formulon'

const formulon = await createFormulon()
const value = formulon.evaluateFormula('=1/0')
if (value.kind === ValueKind.Error) console.log(ErrorDisplayName[value.errorCode]) // #DIV/0!
```

```python [Python]
import formulon
from formulon import ValueKind

value = formulon.evaluate_formula("=1/0")
if value.kind is ValueKind.ERROR:
    print(value.error_code.display_name)  # #DIV/0!
```

:::

## Try it in the browser

`formulon eval --json '=1/0'` prints `{"format":1,"rows":[[{"kind":"error","value":"#DIV/0!"}]]}` and exits `0`. A non-zero exit is reserved for host-side failures such as a usage error or an unreadable file.

Try it in the panel below: the `=1/0` preset comes back with value kind `Error` and the text `#DIV/0!`, a value you inspect rather than an exception you catch. The second tab evaluates against a small sample workbook through [`Sheet.evaluateFormula`](#evaluating-against-a-loaded-workbook).

<FormulaEvalDemo />

## Show a formula in a user's Excel locale

Stored formulas use the invariant English function names and separators. A UI can switch the displayed locale without rewriting the workbook by passing a full Excel profile id (the name of one Excel platform and locale, such as `mac-365-de_DE`) to `localizeFormula()`. Convert edited text back with `canonicalizeFormula()` before storing it, and select the same profile on the workbook when the formula is evaluated.

```ts
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'
const displayed = formulon.localizeFormula('=SUM(1.5,TRUE)', profile) // '=SUMME(1,5;WAHR)'
const canonical = formulon.canonicalizeFormula(displayed, profile) // '=SUM(1.5,TRUE)'
```

`localizeFormula()` is a text transform on the `formulon` object, with no workbook involved. It changes function names, separators, decimal points, Boolean names, and error names while leaving strings, quoted sheet names, external qualifiers, and structured-reference brackets alone. `formulon.getLocaleFacts(profile)` supplies the separators, names, date order, currency, and localized error names needed by a custom editor. Python exposes the same functions at module level as `localize_formula`, `canonicalize_formula`, and `get_locale_facts`. The engine profile catalog has 28 ids; `mac-*` profiles and `win-365-ja_JP` are measured against Excel, and the other Windows profiles use estimated locale data.

## Evaluating against a loaded workbook

The one-shot helpers evaluate at `Sheet1!A1` in a new, empty workbook, so every cell reference reads a blank and `ROW()` / `COLUMN()` return `1`. To use the cells and defined names of an existing workbook, load it and call `evaluateFormula` on a `Sheet` handle (or its conditional-formatting counterpart, `evaluateCfFormula`). Both evaluate formula text as if it were entered at a given cell, without changing the workbook.

::: warning Read-only, and scalar-only
`evaluateFormula` / `evaluateCfFormula` never mutate the workbook and never join the dependency graph — a self-reference reads the target cell's cached value instead of raising `#REF!`. Array and spill results are reduced to their top-left element; this is the direct scalar-result behavior, not Excel's implicit-intersection or spill behavior. See [Dynamic arrays](/workbook/dynamic-arrays) for how spilling actually works.
:::

::: tip Whole-array variant
For the entire spilled result, use `ws.evaluateFormulaArray(row, col, formula)` (or `evaluateFormulaArray('B6', formula)`). It returns an `EvalArray` of `{ rows, cols, cells }`, where `cells[r][c]` holds each value; a scalar result comes back as a 1×1 array. Python's `evaluate_formula_array(...)` returns the same grid as a list of rows of `Value`.
:::

### JavaScript / WASM and Native Node

The examples read the workbook from `report.xlsx`; in a browser, pass the bytes of an uploaded file instead.

```ts
import { readFile } from 'node:fs/promises'
import createFormulon, { ValueKind } from '@libraz/formulon'

const formulon = await createFormulon()
const xlsxBytes = new Uint8Array(await readFile('report.xlsx'))
const wb = formulon.Workbook.load(xlsxBytes)

try {
  const ws = wb.sheet(0)

  // Evaluate as if `=B4*1.1` were entered at B6 (row 5, col 1) --
  // resolves against the workbook's live cells without writing anything.
  const preview = ws.evaluateFormula('B6', '=B4*1.1')

  if (preview.kind === ValueKind.Number) {
    console.log(preview.number)
  }
} finally {
  wb.dispose()
}
```

The Native Node package (`@libraz/formulon-native`, built from source) exposes the identical `evaluateFormula` / `evaluateCfFormula` methods on the same `Sheet` handles; see [Native Node integration](/runtimes/node-native).

### Python

```python
from formulon import Workbook

with open("report.xlsx", "rb") as f:
    xlsx_bytes = f.read()

with Workbook.load(xlsx_bytes) as wb:
    ws = wb[0]
    # Evaluate as if `=B4*1.1` were entered at B6; nothing is written.
    preview = ws.evaluate_formula("B6", "=B4*1.1")
    print(preview.to_python())
```

`evaluate_formula` follows the same rules as the JavaScript call: read-only, scalar-only, an array reduced to its top-left element. `evaluate_formula_array` returns the full grid as a list of rows of `Value`, and `evaluate_cf_formula` evaluates a conditional-format predicate and returns a `bool`. To store the formula, write it with `set_formula` and call `recalc()`.
