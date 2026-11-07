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

Range bounds are inclusive. The last range above contains four cells. When an API accepts a range object, use the field names in that API: engine ranges and Cell viewport options do not use identical property names. See [Workbook operations](/workbook/operations) and [Cell options](/cell/options).

## Workbook and Sheet handles

The engine API has two levels. A `Workbook` holds the operations that concern the whole file: loading, saving, recalculation, the Excel profile, and the list of sheets. Everything that reads or writes cells of one sheet lives on a `Sheet` handle, which the workbook hands out.

::: code-group

```ts [JavaScript]
const ws = wb.sheet('Sheet1') // wb.sheet(0) selects by index
ws.setValue('A1', 100) // A1 address
ws.setFormula('B1', '=A1*2')
wb.recalc()
ws.getValue('B1') // { kind: ValueKind.Number, number: 200 }
ws.getValue(0, 1) // the same cell by (row, col)
```

```python [Python]
ws = wb["Sheet1"]  # wb.sheet("Sheet1"); wb[0] selects by index
ws.set_value("A1", 100)  # A1 address
ws.set_formula("B1", "=A1*2")
wb.recalc()
ws.get_value("B1")  # Value(NUMBER, 200.0)
ws["B1"]  # 200.0, the cell as a native Python value; ws[0, 1] is the same cell
```

:::

`wb.sheet(key)` returns the handle for one sheet, `listSheets()` returns all of them, and `addSheet(name)` and `copySheet(...)` return the handle of the new sheet. Python spells these `list_sheets()`, `add_sheet(name)`, and `copy_sheet(...)`. The key is a `SheetRef`, and every workbook method that targets a sheet accepts the same three forms:

| Form | Example | Notes |
| --- | --- | --- |
| Index | `wb.sheet(0)` | 0-based position. An index past the last sheet fails with `StatusCode.SheetIndexOutOfRange` (Python `IndexOutOfRangeError`) |
| Name | `wb.sheet('Data')` | Compared case-insensitively. An unknown name fails with `StatusCode.NotFound` (Python `NotFoundError`) |
| Handle | `wb.setActiveSheet(ws)` | A `Sheet` of the same workbook. A handle of another workbook is a `TypeError` |

A handle identifies a sheet, not a position or a name:

- The workbook keeps one handle per sheet, so `wb.sheet(0) === wb.sheet('Sheet1')` for the sheet at index 0 named `Sheet1` (Python `is`).
- A handle follows its sheet across add, copy, move, and rename. `ws.index` and `ws.name` report the current position and name.
- After `removeSheet`, every use of that handle throws `StatusCode.NotFound`. After the workbook is disposed (Python: closed), every use throws `StatusCode.BindingInvalidHandle` (Python `WorkbookClosedError`).

Objects other than sheets work the same way. A table, a PivotTable, a pivot cache, a chart, a picture, a shape and a slicer are handles too: `wb.table(name)`, `ws.pivot(name)`, `wb.pivotCache(id)`, `ws.chart(id)`, `ws.picture(id)`, `ws.shape(id)` and `ws.slicer(id)`. The parent keeps `add*`, `remove*`, `list*` and the lookup, and every `add*` returns the handle; an operation on the object is a method of the handle (`ws.pivot('Sales').addField(spec)`, `ws.chart(1).setTitle('Revenue')`). Chart, picture, shape and slicer share the members of `Drawing` (`ws.drawing(id)`). A handle follows its object while others are added or removed and throws `StatusCode.NotFound` once the object is gone. Python has the same classes: `formulon.Table`, `Pivot`, `PivotCache`, `Drawing`, `Picture`, `Chart`, `Shape` and `Slicer`.

Every method of a handle that takes a cell accepts two forms: 0-based coordinates `(row, col)` (`setNumber(0, 1, 5)`) or one A1 string such as `B3`, `$B$3`, or `b3` (`setNumber('B3', 5)`). A method that takes a rectangle accepts `'A1:B2'` as well as a `CellRect`. An A1 address with a sheet name (`Sheet1!B3`) or more than one cell where one is expected (`B3:C4`) fails with `StatusCode.InvalidArgument`, because the handle already fixes the sheet. Python `ws["B3"]` and `ws[row, col]` read and write native values.

Reads return the value cached by the last full `recalc()`. A formula cell written after that recalculation reads as blank, and a cell whose precedent changed keeps its old result, until `recalc()` runs again. `wb.hasDirtyCells()` (Python `has_dirty_cells()`) reports whether edits are waiting for that recalculation.

## A formula, its value, and its display are different

Consider `A1` containing `100` and `B1` containing `=A1*2`:

| Part | Example | Meaning |
| --- | --- | --- |
| Literal input | `100` in A1 | A stored number; it is not a formula |
| Formula text | `=A1*2` in B1 | The expression the engine evaluates |
| Calculated value | `200` in B1 after recalculation | The result held in the formula cell's cache |
| Number format | `0.00` | A rule for displaying a number |
| Display text | `200.00` | The formatted string; the underlying value is still the number `200` |

An error such as `#DIV/0!` is also a spreadsheet value. It differs from a host API failure such as an invalid sheet index, which throws `FormulonError` (Python raises `FormulonError`). See [Error model](/compatibility/errors).

## Editing and recalculation are separate steps

Changing A1 to `150` makes B1 need recalculation. On the direct engine API, reading or saving the workbook does not itself run the calculation. Call `recalc()` before expecting B1 to contain `300`; it throws if the recalculation fails.

<DiagramFlow
  :steps="[
    { label: 'Write input', note: 'A1 becomes 150' },
    { label: 'Recalculate', note: 'B1 evaluates A1 × 2' },
    { label: 'Read result', note: 'B1 is 300' },
    { label: 'Save bytes', note: 'host writes the output file' }
  ]"
  label="A direct engine edit followed by recalculation, reading, and saving"
  caption="On the direct engine API, reading or saving never recalculates; call recalc() first."
/>

Loading a file initially reads the cached values stored in it. Full recalculation updates the workbook; partial recalculation updates the requested output cells and the inputs they depend on, leaving unrelated results pending. Cell and MCP can call recalculation as part of their higher-level operations; check those operations' defaults rather than assuming every read recalculates. See [Workbook lifecycle](/workbook/lifecycle), [Recalculation](/workbook/recalculation), and [MCP workflow](/mcp/workflow).

## Three settings called “profile” or “locale”

| Setting | What it changes |
| --- | --- |
| Excel profile, such as `win-365-en_US` | Calculation behavior, text comparison, and locale-sensitive formatting |
| Cell UI locale, such as `en` or `ja` | Translated controls; `setLocale()` also coordinates the mounted workbook's Excel profile |
| Cell UI profile, such as `embedded` or `full` | Which spreadsheet controls and features are shown |

These settings do not select the host language or package. A UI profile selects controls independently of calculation compatibility and translation.

Stored formulas use invariant English names. A displayed formula can be localized and converted back before storage. The Excel profile is a runtime setting that must be applied again after loading; choosing it does not translate stored formulas. See [Formula language](/workbook/language) and the [language switching demo](/cell/language-switching).

## One set of rules for JavaScript and Python

The two APIs follow the same conventions: range arguments, `update` as a partial change, unknown keys that throw, lookups that return `null` or throw `NotFound`, and a workbook you release with `dispose()`. Learn a rule on one method and it holds for the rest of the family and in the other language. [API conventions](/start/api-rules) states each rule with an example.

## Continue with one working example

Choose an [execution surface](/start/choose-runtime), then [install](/start/install) and [evaluate a formula](/start/evaluate). That page has a live demo for both standalone formulas and formulas that read workbook cells. Then [recalculate a representative workbook](/start/recalculate) to check the behavior your application needs. The [glossary](/glossary) defines terms used throughout the guides.
