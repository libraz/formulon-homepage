---
description: Evaluate a single Excel formula with Formulon from WASM, Python or the CLI, or against cells in an already loaded workbook.
---

# Evaluate a Formula

Evaluate a formula on its own when you need a spreadsheet result without loading a workbook file. To evaluate against cells in a workbook you already loaded, see [Evaluating against a loaded workbook](#evaluating-against-a-loaded-workbook).

::: info Excel errors are values
`#DIV/0!`, `#VALUE!`, and `#NAME?` travel as spreadsheet values: a result of `ExcelError`, not an exception. Host API failures throw `FormulonError` in JavaScript, raise `FormulonError` in Python, and exit non-zero in the CLI. Formula text that does not parse is a host failure too, with the position in `parseError`.
:::

<DiagramLayers
  :layers="[
    {
      title: 'Which evaluation do you need?',
      nodes: [
        { label: 'evaluateFormula / evaluate_formula', note: 'One-shot, at A1 of a blank workbook' },
        { label: 'sheet.evaluateFormula', note: 'Read-only, against a loaded workbook' },
        { label: 'setFormula', note: 'Persists; joins the dependency graph' }
      ]
    }
  ]"
  label="Three ways to evaluate a formula: a one-shot call in a blank workbook, a read-only call against a loaded workbook, and writing the formula into the workbook"
  caption="Only setFormula writes into the workbook; the other two leave it unchanged."
/>

## Run the same formula on each surface

The one-shot API evaluates the formula in a fresh workbook. A result is a native value: a number, string, boolean or `null` for a blank, an `ExcelError` for an Excel error, and a 2-D array for an array result. A 1x1 result is the scalar, so `=SUM(1,2,3)` is `6`.

In JavaScript (WASM):

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(formulon.evaluateFormula('=SUM(1,2,3)')) // 6
```

In Python numbers come back as `float`:

```python run
import formulon

print(formulon.evaluate_formula("=SUM(1,2,3)"))  # 6.0
```

On the command line:

```sh
formulon eval '=SUM(1,2,3)'
```

The Native Node package evaluates the same way; it is built from a source checkout, see [Native Node integration](/runtimes/node-native). `evaluateTypedFormula` (Python `evaluate_typed_formula`) returns the tagged `Value` instead, for code that switches on `kind`.

An Excel error is a value you read, not an exception you catch. Test for `ExcelError` and turn it into Excel's text with `String(value)` (Python `str(value)`); `value.code` is the `ErrorCode`.

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const value = formulon.evaluateFormula('=1/0')
console.log(value instanceof formulon.ExcelError) // true
console.log(String(value)) // #DIV/0!
```

```python run
import formulon

value = formulon.evaluate_formula("=1/0")
print(isinstance(value, formulon.ExcelError))  # True
print(value)  # #DIV/0!
```

Formula text that does not parse throws `FormulonError` (Python `FormulaSyntaxError`) with a parser status (1000 to 1014) in `code` and the failure position in `parseError`: `start` and `end` as UTF-16 offsets into the text, plus 1-based `line` and `column`. `#NAME?` means a well-formed formula named something unknown.

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
try {
  formulon.evaluateFormula('=SUM(')
} catch (e) {
  if (!(e instanceof formulon.FormulonError) || !e.parseError) throw e
  console.log(`${e.parseError.line}:${e.parseError.column}`) // 1:6
}
```

```python run
import formulon

try:
    formulon.evaluate_formula("=SUM(")
except formulon.FormulaSyntaxError as e:
    print(f"{e.parse_error.line}:{e.parse_error.column}")  # 1:6
```

## Try it in the browser

`formulon eval --json '=1/0'` prints `{"format":1,"rows":[[{"kind":"error","value":"#DIV/0!"}]]}` and exits `0`. A formula that does not parse exits `65` and prints `formulon: eval: <message> at <line>:<column>` on stderr; a missing formula exits `64`. `formulon eval -` reads the formula from stdin.

Try it in the panel below: the `=1/0` preset comes back as an error value with the text `#DIV/0!`, a value you inspect rather than an exception you catch. The second tab evaluates against a small sample workbook through [`Sheet.evaluateFormula`](#evaluating-against-a-loaded-workbook).

<FormulaEvalDemo />

## Show a formula in a user's Excel locale

Stored formulas use the invariant English function names and separators. A UI can switch the displayed locale without rewriting the workbook by passing a profile id (the name of one Excel platform and locale, such as `mac-365-de_DE`) to `localizeFormula()`. Convert edited text back with `canonicalizeFormula()` before storing it, and select the same profile on the workbook with `setProfileId()` when the formula is evaluated.

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'
const displayed = formulon.localizeFormula('=SUM(1.5,TRUE)', profile)
console.log(displayed) // =SUMME(1,5;WAHR)
console.log(formulon.canonicalizeFormula(displayed, profile)) // =SUM(1.5,TRUE)
```

`localizeFormula()` is a text transform on the `formulon` object, with no workbook involved. It changes function names, separators, decimal points, Boolean names, and error names while leaving strings, external qualifiers, and structured-reference brackets alone; sheet qualifiers are requoted by the profile's display rule, and an `r1c1` option spells references in the profile's R1C1 form. `formulon.getLocaleFacts(profile)` supplies the separators, names, date order, currency, and localized error names needed by a custom editor. Python exposes the same functions at module level as `localize_formula`, `canonicalize_formula`, and `get_locale_facts`. The engine profile catalog has 28 ids (`formulon profiles` lists them); `mac-*` profiles and `win-365-ja_JP` are measured against Excel, and the other Windows profiles use estimated locale data.

## Evaluating against a loaded workbook

The one-shot helpers evaluate at `Sheet1!A1` in a new, empty workbook, so every cell reference reads a blank and `ROW()` / `COLUMN()` return `1`. To use the cells and defined names of an existing workbook, load it and call `evaluateFormula` on a `Sheet` handle (or its conditional-formatting counterpart, `evaluateCfFormula`). Both evaluate formula text as if it were entered at a given cell, without changing the workbook. On the command line, `formulon eval --in report.xlsx --sheet Data '=B4*1.1'` does the same at `A1` of one sheet of a file, without saving it.

::: warning Read-only
`evaluateFormula` / `evaluateCfFormula` never mutate the workbook and never join the dependency graph: a formula that reads its own anchor cell is a self-cycle under automatic calculation and gives 0, as the same formula in that cell would; under manual calculation, with iterative calculation enabled, or in `evaluateCfFormula`, it reads that cell's cached value. The workbook is calculated first when its calculation mode is `Auto`, so the formula sees current values.
:::

::: tip Array results
`ws.evaluateFormula` returns a scalar for a 1x1 result and the rows of the array otherwise, so `=SEQUENCE(2,2)` is `[[1, 2], [3, 4]]`. `ws.evaluateFormulaArray(...)` always returns rows, and a scalar comes back as one row of one value. Python's `evaluate_formula_array(...)` returns the same grid as a list of lists.
:::

### JavaScript

The example loads the provided `input.xlsx`; in a browser, pass the bytes of an uploaded file (`await blob.arrayBuffer()`) instead.

```js run
import { readFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.load(await readFile('input.xlsx'))
try {
  const ws = wb.sheet(0)
  ws.setValue('B4', 100)

  // Evaluate as if `=B4*2` were entered at B6; nothing is written.
  console.log(ws.evaluateFormula('B6', '=B4*2')) // 200
  console.log(JSON.stringify(ws.evaluateFormula('B6', '=SEQUENCE(2,2)'))) // [[1,2],[3,4]]
  console.log(ws.getValue('B6')) // null
} finally {
  wb.dispose()
}
```

The Native Node package (`@libraz/formulon-native`) exposes the identical `evaluateFormula` / `evaluateCfFormula` methods on the same `Sheet` handles; see [Native Node integration](/runtimes/node-native).

### Python

```python run
from formulon import Workbook

with Workbook.load("input.xlsx") as wb:
    ws = wb[0]
    ws["B4"] = 100

    # Evaluate as if `=B4*2` were entered at B6; nothing is written.
    print(ws.evaluate_formula("B6", "=B4*2"))  # 200.0
    print(ws.evaluate_formula_array("B6", "=SEQUENCE(2,2)"))  # [[1.0, 2.0], [3.0, 4.0]]
    print(ws["B6"])  # None
```

`evaluate_formula` follows the same rules as the JavaScript call: read-only, a scalar for a 1x1 result and rows otherwise. `evaluate_cf_formula` evaluates a conditional-format predicate and returns a `bool`. To store the formula, write it with `set_formula` or a string that starts with `=`.
