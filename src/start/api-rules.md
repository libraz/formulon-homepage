---
description: 'The rules JavaScript and Python share: range arguments, partial updates, unknown keys, lookups, errors, enums and object lifetime.'
---

# API conventions

The JavaScript and Python APIs follow the same rules, so what you learn from one method carries over to the rest of its family and to the other language. Python names are the snake_case forms of the JavaScript ones (`setCellFormat` is `set_cell_format`), and a Python keyword argument has the name of the JavaScript object key. This page states each rule once. The [WASM API](/api/wasm) and [Python API](/api/python) pages list the methods that follow them.

## Rows, columns and ranges

A method that **inserts or deletes** rows or columns takes `(start, count)`. Every other row or column span is a closed interval `(first, last)`. The parameter names say which form a method uses: `insertRows(row, count)` against `setRowHeight(first, last, height)`. Both forms also accept a span string, `'3:5'` for rows and `'C:E'` for columns.

A rectangle argument takes a `CellRect` or an A1 string such as `'A1:B2'`. The exceptions are a rectangle that carries a sheet (`SheetRect`), an array of rectangles, and the reference formatter, which builds A1 text from coordinates.

```js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.insertRows(2, 3) // start, count: three rows from row index 2
  ws.setRowHeight('3:5', 30) // first, last: rows 3 to 5, as a span string
  ws.setColumnWidth('C:E', 14)
} finally {
  wb.dispose()
}
```

Three readers cover a block of cells. `getValues(range)` returns a dense grid with a slot for every position, `listCells(range?)` lists only the cells that hold a value or a formula, and `getCellsInRange(range, cursor, limit)` pages through a large range. [Workbook operations](/workbook/operations) compares them.

## Set, update and patch

`update` and `update<X>` always change only the keys you pass. The argument is a patch (`TablePatch`, `ShapePatch`, and so on), and a key you leave out keeps its value. `set<X>` follows the type of its argument: a record replaces the whole value, a patch changes part of it, and an input record fills in defaults for what it leaves out.

- A patch accepts `null` (Python `None`) only for a key that can be cleared, meaning a key whose read-back type includes `null`. It clears that key. `null` for any other key throws `TypeError`.
- A key that a getter reports as `null` but that cannot be written back as "absent" (a shape's `fillKind` and `lineKind`) accepts `null` as "leave unchanged", so a record you read can be passed straight back.
- An unknown key throws `TypeError` at any depth, so a misspelled `{ font: { bogus: 1 } }` fails instead of being ignored. The keys of a record a getter returns are known: a key that exists on the record but not on the patch (`objectId`, `kind`, `columns`) is ignored.

```js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setCellFormat('A1:B1', { font: { bold: true } }) // other format keys keep their values
  ws.setCellFormat('A1:B1', { font: { bold: null } }) // null clears a clearable key
  console.log(ws.getCellFormat('A1').font.bold) // null
} finally {
  wb.dispose()
}
```

In Python a partial update takes keyword-only arguments that default to `formulon.UNCHANGED`. Pass a value to set it, leave the argument out to keep it, and pass `None` to clear a key that can be cleared. `None` anywhere else is a `TypeError`. Do not use `None` to mean "unchanged".

```python
ws.set_view(zoom_scale=125)  # other view fields keep their values
table.update(style_name=None)  # None clears the table style
```

## Lookups: null or NotFound

A getter that finds a record by its own key returns `null` (Python `None`) when nothing matches, as `wb.getDefinedName('Rate')` does. A call that hands you a handle or a result, such as `wb.sheet('Missing')`, `wb.table('Missing')`, `ws.pivot('Missing')`, a drawing handle, or `chart.getData()`, throws `FormulonError` with `StatusCode.NotFound` instead. A position past the end of a collection throws `StatusCode.IndexOutOfRange`.

Python does not accept negative indexes: `wb[-1]` raises `ValueError` rather than returning the last sheet.

## Errors: a wrong call and a refused value

A value the API cannot represent is a programming error. It throws before the engine runs: `TypeError` for a wrong type, and `RangeError` in JavaScript (`ValueError` in Python) for a non-integer or an integer outside its range. A value that is representable but that the engine refuses throws `FormulonError` with `StatusCode.InvalidArgument`. `recalcParallel()` shows the three cases:

- no argument is a `TypeError`;
- `1.5` or a negative count is a `RangeError`;
- `9` is a `FormulonError` with `InvalidArgument`, because the engine accepts at most 8 threads.

An Excel error such as `#DIV/0!` is neither: it is a value you read, as [Evaluate a formula](/start/evaluate) shows.

## Enums

An enum is a table of numbers wherever the C library defines a set of values: a const object with a matching union type in JavaScript (`FillPattern.Solid`), an `IntEnum` in Python (`FillPattern.SOLID`). A table is a set of strings only when the C library also uses strings, as for table totals functions.

Some tables look alike and stay separate on purpose:

- `ReadingOrder` (cell alignment) and `CfDataBarDirection` (data bars) hold the same three directions, because both name a reading direction. Each keeps its own name so a call reads in the terms of its feature.
- `AnchorKind` says what kind of anchor an object has, and `AnchorEditAs` says how a two-cell anchor follows row and column edits. `ChartBlanksAs` and `SparklineEmptyCells` say how blank cells are drawn. Each pair holds the same numbers and is kept as two names for two concepts.
- `DynamicFilterType.Today` and `PivotFilterType.DateToday` keep the names of their OOXML filter types.
- `Col` is the short form in coordinates and axes (`firstCol`, `PivotAxis.Col`). `Column` appears where a name mirrors an OOXML attribute: a table's `showColumnStripes` and a PivotTable style's `showColStripes` differ because the two attributes do.
- `ChartDataSource.kind` is a `ChartSourceKind` number (`None`, `Ref`, `Literal`), not a string.

## Lifetime

`wb.dispose()` (Python `wb.close()`, or the `with` block) releases the workbook at that call. After it, every call on the workbook or its `Sheet` handles throws `StatusCode.BindingInvalidHandle` (Python `WorkbookClosedError`). A workbook you forget to dispose may be released when the garbage collector reclaims it, in both npm packages. That is best-effort: the collector can run late or never, so release a workbook with `dispose()` when you need the memory back at a known point.

## Where to go next

- [Common tasks](/start/tasks) uses these rules in short recipes.
- [Upgrading](/start/upgrading) lists what changed in the current release.
