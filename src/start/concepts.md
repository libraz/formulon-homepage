---
description: 'Basic Formulon concepts: workbook, sheet, cell, and range addressing, formula versus calculated value versus display text, and recalculation.'
---

# Basic concepts

Formulon works with spreadsheet files without starting Excel. Before choosing a package, distinguish the calculation engine, the interface around it, and the workbook data they share.

## Choose the part that does your task

| Product | Responsibility | Start here |
| --- | --- | --- |
| Formulon | Load and edit workbook data, evaluate formulas, recalculate, and save files | [Choose a surface](/start/choose-runtime) |
| formulon-cell | Display an editable spreadsheet in a browser, using the Formulon engine | [Embed a spreadsheet](/cell/install) |
| formulon-mcp | Let an AI client call workbook tools through a local server | [Connect an MCP client](/mcp/install) |

The engine does not need either of the other products. Cell and MCP use the engine, but add their own behavior: Cell updates a mounted UI; MCP manages sessions and file paths. Follow the guide for the layer your application calls.

## Workbook, sheet, cell, and range

A **workbook** contains worksheets and shared structures such as styles and defined names. A **cell** is one row/column position on a sheet. A **range** is a rectangular area of cells.

Human-readable A1 addresses start at row 1 and column A. Numeric API coordinates start at zero and are written `(row, col)`, row first. Sheet names are separate from sheet indexes; the first sheet is not necessarily named `Sheet1`.

| Address in a workbook whose first sheet is `Sheet1` | Sheet index | Row index | Column index |
| --- | --- | --- | --- |
| `Sheet1!A1` | 0 | 0 | 0 |
| `Sheet1!B2` | 0 | 1 | 1 |
| `Sheet1!A1:B2` | 0 | 0 through 1 | 0 through 1 |

Range bounds are inclusive. The last range above contains four cells. When an API accepts a range object, use the field names in that API: engine ranges and Cell interaction-policy ranges do not use identical property names. Cell's viewport and policy options also accept A1 text such as `'B2:D20'`. See [Sheets, cells and structure](/workbook/operations) and [Cell options](/cell/options).

## Workbook and Sheet handles

The engine API has two levels. A `Workbook` holds the operations that concern the whole file: loading, saving, recalculation, the Excel profile, and the list of sheets. Everything that reads or writes cells of one sheet lives on a `Sheet` handle, which the workbook hands out.

In JavaScript:

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  // wb.sheet(0) selects by index
  const ws = wb.sheet('Sheet1')
  ws.setValue('A1', 100)
  ws.setFormula('B1', '=A1*2')

  console.log(ws.getValue('B1')) // 200
  console.log(ws.getValue(0, 1)) // 200
} finally {
  wb.dispose()
}
```

In Python:

```python run
from formulon import Workbook

with Workbook.create_default() as wb:
    # wb.sheet("Sheet1") is the same call; wb[0] selects by index
    ws = wb["Sheet1"]
    ws.set_value("A1", 100)
    ws.set_formula("B1", "=A1*2")

    print(ws["B1"])  # 200.0
    print(ws[0, 1])  # 200.0
```

`wb.sheet(key)` returns the handle for one sheet, `listSheets()` returns all of them, and `addSheet(name?, { insertBefore? })` and `copySheet(source, { insertBefore?, newName? })` return the handle of the new sheet. Python spells these `list_sheets()`, `add_sheet(name=None, insert_before=None)`, and `copy_sheet(...)`; a `Workbook` is also iterable over its sheets. A sheet is addressed by index, name or handle, and a handle keeps pointing at its sheet through add, move and rename. A table, a PivotTable, a chart and the other objects are handles too. [API conventions](/guides/api-conventions) states the addressing forms and the lifetime of a handle.

Every method of a handle that takes a cell accepts two forms: 0-based coordinates `(row, col)` (`setNumber(0, 1, 5)`) or one A1 string such as `B3`, `$B$3`, or `b3` (`setNumber('B3', 5)`). A method that takes a rectangle accepts `'A1:B2'` as well as a `CellRect`. An A1 address with a sheet name (`Sheet1!B3`) or more than one cell where one is expected (`B3:C4`) fails with `StatusCode.InvalidArgument`, because the handle already fixes the sheet. Python `ws["B3"]` and `ws[row, col]` read and write native values.

A read returns a native value: `null` (Python `None`) for a blank cell, a number, a boolean or a string, and an `ExcelError` for an Excel error. In the default `Auto` calculation mode a read computes dirty cells first. [Editing and recalculation](#editing-and-recalculation) covers the other modes.

## A formula, its value, and its display are different

Consider `A1` containing `100` and `B1` containing `=A1*2`:

| Part | Example | Meaning |
| --- | --- | --- |
| Literal input | `100` in A1 | A stored number; it is not a formula |
| Formula text | `=A1*2` in B1 | The expression the engine evaluates |
| Calculated value | `200` in B1 after calculation | The result held in the formula cell's [cached value](/glossary) |
| Number format | `0.00` | A rule for displaying a number |
| Display text | `200.00` | The formatted string; the underlying value is still the number `200` |

An error such as `#DIV/0!` is also a spreadsheet value, read as an `ExcelError`. It differs from a host API failure such as an invalid sheet index or formula text that does not parse, which throws `FormulonError` (Python raises `FormulonError` or a subclass). See [Error model](/compatibility/errors).

## Editing and recalculation

Changing A1 to `150` makes B1 need recalculation. The calculation mode decides when that happens:

- In `Auto`, the default, the next read or `save` computes the dirty cells first, so B1 reads `300` with no extra call.
- In `Manual`, a read returns the cached value, and B1 keeps `200` until `recalc()` runs.
- `recalc()` computes the dirty cells now, in either mode.

<CellFeatureDemo feature="formula-value" />

<DiagramFlow
  :steps="[
    { label: 'Write input', note: 'A1 becomes 150' },
    { label: 'Read result', note: 'Auto mode computes B1 first' },
    { label: 'B1 is 300', note: 'A1 × 2' },
    { label: 'Save bytes', note: 'host writes the output file' }
  ]"
  label="A direct engine edit followed by a read that computes the dirty cell, and saving"
  caption="In Auto mode a read or save computes dirty cells; in Manual mode call recalc() to choose when."
/>

Loading a file marks its formulas dirty, so the first read or `save` recomputes them; to read the values stored in the file, switch to `Manual` right after loading. Full recalculation updates the workbook; partial recalculation updates the requested output cells and the inputs they depend on, leaving unrelated results dirty. Cell and MCP call recalculation as part of their higher-level operations; check those operations' defaults rather than assuming every read recalculates. See [Workbook lifecycle](/workbook/lifecycle), [Recalculation](/workbook/recalculation), and [MCP workflow](/mcp/workflow).

## Three settings called “profile” or “locale”

| Setting | What it changes |
| --- | --- |
| [Excel profile](/glossary), such as `win-365-en_US` | Calculation behavior, text comparison, and locale-sensitive formatting |
| Cell UI locale, such as `en` or `ja` | Translated controls; `update({ locale })` also coordinates the mounted workbook's Excel profile |
| Cell UI profile, such as `embedded` or `full` | Which spreadsheet controls and features are shown |

These settings do not select the host language or package. A UI profile selects controls independently of calculation compatibility and translation.

Stored formulas use invariant English names. A displayed formula can be localized and converted back before storage. The Excel profile is a runtime setting (`setProfileId`, Python `set_profile_id`) that must be applied again after loading; choosing it does not translate stored formulas. See [Formula language](/workbook/language) and the [language switching demo](/cell/language-switching).

## One set of rules for JavaScript and Python

The two APIs follow the same conventions: range arguments, `update` as a partial change, unknown keys that throw `TypeError`, lookups that return `null` or throw `NotFound`, and a workbook you release with `dispose()`. Learn a rule on one method and it holds for the rest of the family and in the other language. [API conventions](/guides/api-conventions) states each rule with an example.

## Continue with one working example

Choose an [execution surface](/start/choose-runtime), then [install](/start/install) and [evaluate a formula](/start/evaluate). That page has a live demo for both standalone formulas and formulas that read workbook cells. Then [recalculate a representative workbook](/start/recalculate) to check the behavior your application needs. The [glossary](/glossary) defines terms used throughout the guides.
