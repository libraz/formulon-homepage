---
description: 'How recalculation turns edits into updated values: dependency tracking, full and partial recalc, clock pinning, iteration, and What-If data tables.'
---

# Recalculation

Recalculation is the step that turns workbook edits into updated calculated values. Every host surface — WASM, Python, Native Node, CLI, MCP — flows through the same recalculation core, so behavior should not drift between runtimes.

Consider this three-cell chain:

| Cell | Contents | Value after full recalculation |
| --- | --- | --- |
| `A1` | `10` | `10` |
| `B1` | `=A1*2` | `20` |
| `C1` | `=B1+1` | `21` |

If `A1` changes to `12`, `B1` and `C1` become dirty, but their cached values stay `20` and `21` until recalculation. A successful full `recalc()` updates them to `24` and `25`. This is why hosts must recalculate before they rely on values across the workbook; a partial recalculation only updates the requested cells and the formulas they read.

Recalculation is always explicit: a read (`getValue`, `getValues`, `getDisplayText`) returns the value as of the last full `recalc()` or `recalcParallel()`, never a fresh evaluation. `wb.hasDirtyCells()` (Python `has_dirty_cells()`) tells whether edits have been made since then. It covers cells, names, the profile, and row, column and sheet edits, but not volatile functions: a workbook whose only formula is `=NOW()` reports `false` after `recalc()`. A workbook that has formulas reports `true` right after `load()`, since loaded formulas start dirty. `recalcViewport` computes the cells it needs but does not shrink the dirty set, so a dependent left outside the requested rectangle keeps the flag `true`; a failed `recalc()` leaves it set. Calling it from inside the iterative-progress callback throws `FormulonError` with `StatusCode.GraphRecalcReentrant`, like every other `Workbook` method.

::: info Glossary: dependency graph
A directed graph the engine builds from formulas. Each formula cell points to the cells (or named ranges, or external links) it reads from, so the recalc engine can compute things in the right order and recompute only what changed.
:::

::: info Glossary: dirty cell
A cell whose computed value is no longer known to be up to date because something it depends on changed. Recalculation visits dirty cells, evaluates them, and marks them clean again.
:::

::: info Glossary: volatile function
A function whose value depends on something other than its arguments (clock, randomness, workbook structure) and so must be re-evaluated on every recalc, even when no input has changed. Volatiles drag their dependents into the dirty set every time.
:::

## What the engine tracks

The recalculation engine keeps state across edits:

| State | Purpose |
| --- | --- |
| Dependency graph | Forward / reverse edges between formula cells, defined names, tables, and external links |
| Dirty set | Cells whose value must be recomputed before reads are valid |
| Volatile functions | `NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `OFFSET`, `INDIRECT`, `INFO`, `CELL`, `FORMULATEXT`, `SHEET`, and `SHEETS`, which are always treated as dirty |
| Workbook clock | An optional local civil-time reading shared by `NOW`, `TODAY`, and pivot relative-period filters |
| Iterative settings | Iteration enabled / disabled, max iterations, max change for cyclic models |
| Dynamic-array spill shapes | Per-anchor result shapes so dependents can be re-shaped or invalidated correctly |
| Calc mode | Excel's automatic / manual / automatic-except-tables setting, kept for round-trip; the engine recalculates only when the host calls `wb.recalc()` or `ws.recalcViewport()`, whatever the mode. Only `AutoNoTable` changes what `recalc()` computes: it skips [data tables](#what-if-data-tables) |
| Data tables | What-If `TABLE()` ranges, recomputed by `recalc()` after a pass that had work to do |

<DiagramLayers :layers="[
  { title: 'Edit', nodes: [{ label: 'Edit / set_cell', note: 'changes a cell value or formula' }, { label: 'Volatile functions', note: 'NOW · RAND · INDIRECT · …' }] },
  { title: 'Dirty tracking', nodes: [{ label: 'Mark dirty', note: 'walks reverse edges of the graph' }] },
  { title: 'Recalc', nodes: [{ label: 'recalc / recalcViewport', note: 'all dirty cells, or a requested closure' }] },
  { title: 'Per cell', nodes: [{ label: 'Non-array result', note: 'writes the value' }, { label: 'Dynamic array', note: 'updates spill shape and dependents' }] },
  { title: 'Done', nodes: [{ label: 'Mark clean', note: 'a full recalc clears the whole dirty set' }] }
]" label="Edits and volatile functions mark cells dirty; recalc evaluates them, writes values or updates spill shapes, then marks them clean" caption="recalcViewport makes only the requested cells current; only a full recalc() clears the whole dirty set." />

That graph can also be read back through the `Sheet` handle. For `C1 = B1+1`, `ws.getPrecedents(0, 2, 1)` returns `B1`, the cell that `C1` reads. For `B1 = A1*2`, `ws.getDependents(0, 1, 1)` returns `C1`, the formula cell that reads `B1`. Both take `(row, col, depth)` and return `{ sheet, row, col }` nodes; Python spells them `ws.get_precedents()` and `ws.get_dependents()`, with `depth` defaulting to `1`. Pick a cell in the seeded sheet below and the arrows are drawn from the addresses those calls returned. Raise the depth and the chain behind `D1` unwinds a column at a time, back to the literals in column A.

<TraceDemo />

## Full vs partial recalculation

`recalc()` walks every dirty cell in topological order, and visits cells in a deterministic order, so spill winners and legacy array blocks resolve the same way on every run. `ws.recalcViewport(rect)` (Python `ws.recalc_viewport(rect)`) recomputes the dirty formula cells needed to make the requested rectangle of that sheet current, including their transitive precedents, and returns how many cells it recomputed. Dirty cells outside that dependency closure, including dependents of cells just recomputed, remain dirty and keep their previous cached values. A later full recalc or a partial recalc whose closure includes them refreshes them. Pass the output cells you want to display; use `recalc()` to update the whole workbook.

The rectangle is a `CellRect` with inclusive bounds. For example, if `B1` refers to `A1` and `C1` refers to `B1`, pass `B1:C1` after changing `A1` so both displayed results become current:

::: code-group

```ts [JavaScript]
const ws = wb.sheet(0)
const recomputed = ws.recalcViewport({ firstRow: 0, firstCol: 1, lastRow: 0, lastCol: 2 })
console.log(`recomputed ${recomputed} cell(s)`)
```

```python [Python]
from formulon import CellRect

ws = wb[0]
recomputed = ws.recalc_viewport(CellRect(0, 1, 0, 2))  # first_row, first_col, last_row, last_col
print(f"recomputed {recomputed} cell(s)")
```

:::

## Pinning clock-dependent calculations

When a workbook has no pinned clock, `NOW()`, `TODAY()`, and pivot relative-period filters read the host clock. Each read can observe a different instant, including across a midnight boundary. A pin gives all of them one local civil-time reading for a reproducible recalculation.

The pin lives on the `Workbook`. JavaScript uses `wb.getPinnedNow()` and `wb.setPinnedNow(time)`, where `time` is a `CivilTime` object (`year`, `month`, `day`, `hour`, `minute`, `second`) and `null` clears the pin; the getter returns `null` while the host clock is active. Python uses `wb.get_pinned_now()` and `wb.set_pinned_now(t)` with a naive `datetime.datetime` or `None`. The CLI takes `--now <date[Thh:mm:ss]>`.

::: code-group

```ts [JavaScript]
wb.setPinnedNow({ year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 })
wb.recalc()
console.log(wb.getPinnedNow()) // { year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 }
wb.setPinnedNow(null)
console.log(wb.getPinnedNow()) // null
```

```python [Python]
import datetime

wb.set_pinned_now(datetime.datetime(2026, 8, 19, 12, 0, 0))
wb.recalc()
print(wb.get_pinned_now())  # 2026-08-19 12:00:00
wb.set_pinned_now(None)
print(wb.get_pinned_now())  # None
```

:::

The pin uses local civil fields rather than a timestamp, so it has no residual timezone interpretation. An invalid pin throws `FormulonError` with `StatusCode.InvalidArgument`: `setPinnedNow()` rejects a year outside 1900–9999, a month outside 1–12, an invalid day for that month, an hour outside 0–23, or a minute / second outside 0–59; it does not roll invalid fields into another date. Setting or clearing the pin marks every formula cell dirty and clears affected derived PivotTable results, but does not recompute cached values until `recalc()` runs. The pin is model state, not file state: saving does not record it and a reloaded workbook follows the host clock until pinned again.

## Workbook-wide invalidation

Changing iterative-calculation options, the Excel compatibility profile, or the pinned clock marks every formula cell dirty. Context-dependent changes also clear derived PivotTable results that depend on them. Call `recalc()` to refresh the formulas and any dependent pivot results; setting an identical effective value is a no-op.

## Calculation settings and file persistence

Calc mode (`wb.getCalcMode()` / `wb.setCalcMode()`, with `CalcMode.Auto`, `Manual`, or `AutoNoTable`; `get_calc_mode()` / `set_calc_mode()` in Python) and iterative settings are workbook state while the workbook is open. The mode is a setting saved in the file. The engine recalculates only when `recalc()` is called; it does not calculate on its own, `Auto` included. A host UI can show the mode, but apart from `AutoNoTable` the engine does not act on it.

The other `<calcPr>` settings have typed accessors too, and every attribute of the element is kept across a resave:

| Setting | JavaScript (`wb`) | Python (`wb`) |
| --- | --- | --- |
| Set precision as displayed (`fullPrecision`; metadata only) | `getFullPrecision()` / `setFullPrecision(value)` | `get_full_precision()` / `set_full_precision(value)` |
| Recalculate before saving (`calcOnSave`, default on) | `getCalcOnSave()` / `setCalcOnSave(value)` | `get_calc_on_save()` / `set_calc_on_save(value)` |
| Reference notation (`refMode`) | `getRefMode()` / `setRefMode(RefMode.A1 \| RefMode.R1C1)` | `get_ref_mode()` / `set_ref_mode(mode)` |
| 1904 date system (`<workbookPr date1904>`) | `getDate1904()` / `setDate1904(value)` | `get_date1904()` / `set_date1904(value)` |

The flag getters return `boolean` (`bool` in Python), and the reference-notation getter returns a `RefMode`. `setDate1904()` switches the date system without converting stored serials, so every date shifts by 1462 days.

XLSX stores these in `<calcPr>` and `<workbookPr>`. The XLSB writer emits them as `BrtCalcProp` and `BrtWbProp`, so manual calculation and iteration settings survive a binary save. See [File formats](/workbook/file-formats) for what XLSB leaves out.

## What-If data tables

A What-If data table (`<f t="dataTable">`) is modelled, not frozen into values. The sheet keeps each table's result range, its orientation and its input cells, and a save writes the formula back on the anchor cell. Substitution values sit in the row above the result range and the column to its left. A one-variable table has a row or a column input cell; a two-variable table has both.

A full `recalc()` fills the result cells by substituting each value into the input cell(s), recalculating the cells that read them, and restoring the inputs. Under `CalcMode.AutoNoTable` it leaves them alone until `wb.recalcDataTables()` (`recalc_data_tables()`), which computes every table on demand whatever the mode. `ws.recalcViewport()` never computes data tables.

::: code-group

```ts [JavaScript]
// Column input B1 receives the values in A3:A5; B3:B5 holds =B1*2 results.
const ws = wb.sheet(0)
ws.setNumber('B1', 10)
ws.setFormula('B2', '=B1*2') // the formula row
ws.setValues('A3', [[1], [2], [3]])
ws.addDataTable({
  rect: { firstRow: 2, firstCol: 1, lastRow: 4, lastCol: 1 },
  colInput: { row: 0, col: 1 },
})
wb.recalc()
console.log(ws.getValue('B4')) // { kind: 1, number: 4 }
console.log(ws.getDataTable(3, 1)?.twoDimensional) // false
```

```python [Python]
from formulon import CellRect

ws = wb[0]
ws.set_number("B1", 10)  # the column input cell
ws.set_formula("B2", "=B1*2")  # the formula row
ws.set_values("A3", [[1], [2], [3]])
ws.add_data_table(CellRect(2, 1, 4, 1), col_input=(0, 1))  # first_row, first_col, last_row, last_col
wb.recalc()
print(ws.get_value("B4").to_python())  # 4.0
print(ws.get_data_table(3, 1).two_dimensional)  # False
```

:::

- `ws.addDataTable({ rect, rowInput, colInput })` / `ws.add_data_table(rect, row_input=..., col_input=...)` creates a table over the result range; the range needs a row above and a column to its left, and the inputs must lie outside it. Otherwise it throws `FormulonError` with `StatusCode.DataTableInvalid` (8005), as it does for a range that overlaps another table. The result cells read `0` until the next recalc.
- `ws.getDataTable(row, col)` / `get_data_table(row, col)` returns the table whose result range contains the cell, or `null` (Python `None`) when none does. `ws.removeDataTable(row, col)` removes it and blanks its result cells.
- The result range refuses cell writes with `StatusCode.PreconditionFailed` ("cannot change part of a data table"). Row and column inserts and deletes that cut into a table, either its result range or the header row and column, are refused with the same status; deleting the whole block removes the table. Edits outside shift the range and its input cells.
- Deleting an input cell marks that input `deleted`, and the table evaluates to `#REF!`.
- Result cells report `=TABLE(row_input,col_input)` through the formula getters. `FORMULATEXT` returns `{=TABLE(...)}` as it does for an array formula, and `ISFORMULA` is `TRUE`.

XLSX and XLSB both round-trip data tables; XLSB writes them as `BrtTable`.

## Recovering a missing-sheet reference

A formula entered while a referenced sheet is absent initially evaluates to `#REF!`. Adding that sheet, or renaming an existing sheet into the referenced name, reparses the affected formulas and rebuilds their dependencies. After values are written, the next `recalc()` produces the result and later edits continue to propagate. Recovery covers direct references, ranges, 3-D spans, defined-name aliases, and spill references; unrelated spills remain intact.

## `INDIRECT` and R1C1 references

`INDIRECT(ref_text, FALSE)` parses `ref_text` as R1C1 text. Absolute references use forms such as `R5C2`; relative axes use forms such as `R[-1]C`, resolved from the cell containing the formula. A bare `R` or `C` means the current row or column, and an endpoint naming only one axis is unbounded along the other (`R5` is the whole of row 5, just as `5:5` is). The `a1` argument selects a grammar rather than adding a fallback: A1 text with `FALSE`, and R1C1 text with `TRUE`, return `#REF!`. Relative R1C1 text also returns `#REF!` when an ad-hoc evaluation entry point has no formula cell to use as its anchor.

## Iterative calculation

Workbooks with intentional cycles — interest accrual, goal-seek style fixed points — need iterative calculation. The solver sweeps independent cyclic components together and applies a workbook-wide change test, stopping when the maximum change falls below the configured tolerance or the iteration cap is hit.

::: code-group

```ts [JavaScript]
wb.setIterative({ enabled: true, maxIterations: 100, maxChange: 0.001 })
wb.setIterativeProgress((iteration, maxResidual) => {
  console.log(`iteration ${iteration}, max residual ${maxResidual}`)
  return true // false aborts the solve
})
wb.recalc()
console.log(wb.getIterative()) // { enabled: true, maxIterations: 100, maxChange: 0.001 }
```

```python [Python]
wb.set_iterative(enabled=True, max_iterations=100, max_change=0.001)
wb.recalc()
print(wb.get_iterative())  # IterativeSettings(enabled=True, max_iterations=100, max_change=0.001)
```

:::

`wb.setIterativeProgress(callback)` registers a callback, called as `(iteration, maxResidual, maxIterations)`, that fires after every sweep over the cyclic cells; `null` removes it. The limits themselves are fields of the `setIterative()` patch, and an omitted field keeps its stored value, so `wb.setIterative({ enabled: false })` toggles iteration while keeping the limits. The callback is JavaScript-only. It runs while the solver holds the workbook mid-sweep, so it must not call any method on that workbook: such a call, a read included, throws `FormulonError` with `code === StatusCode.GraphRecalcReentrant` (4005) and changes nothing. Python's `set_iterative()` takes the same three fields as keyword-only arguments.

`wb.getIterative()` returns `{ enabled, maxIterations, maxChange }`; Python's `get_iterative()` returns an `IterativeSettings` record with `enabled`, `max_iterations`, and `max_change`. `maxIterations` is capped at `32767` when it is set, and the getter reports the capped value; the cap also applies when a loaded workbook declares a larger `iterateCount`. Read the settings after a write when a host UI must show the value the engine will use.

A `maxChange` that is not finite throws `FormulonError` with `StatusCode.InvalidArgument`. A negative `maxChange` is ignored in JavaScript and leaves the stored value unchanged, while Python raises `ValueError`. JavaScript throws `TypeError` for a `maxIterations` that is not an integer `Number` (fractional, `NaN`, a numeric string) and `RangeError` outside `[0, 2147483647]`; accepted values are then clamped to `[1, 32767]`. Python raises `TypeError` for a fractional, `NaN`, or non-numeric `max_iterations` and `ValueError` for an out-of-range one.

::: warning Cycles outside iteration need inspection
If iterative calculation is **off**, a cycle containing a single formula cell (for example, `=A1+1` in `A1`) holds `0`; a cycle involving multiple cells produces `#REF!`. A cycle that closes through dynamic references such as `OFFSET` or `INDIRECT` may retain its prior cached values instead. These results are not host exceptions: `recalc()` returns normally. Turn iteration on explicitly when cycles are intentional.
:::

The panel below solves a two-cell cycle with those same three arguments exposed. Tighten `maxChange` and the solve takes more sweeps to get under it; set an iteration cap below what the tolerance needs and the solve stops early, reporting the run as not converged with its last residual still above the guide line.

<IterativeDemo />

## Correctness over speed

All recalculation uses the tree-walker. Release, development, and test builds use one evaluator and one evaluation path. Goldens (committed Excel-derived reference values) gate compatibility changes, and speed work that would diverge from them is rejected.

## Read next

- [Formula engine](/workbook/formula-engine) — value kinds, coordinates, error propagation.
- [Dynamic arrays](/workbook/dynamic-arrays) — spill shape and recalc interaction.
- [Oracle testing](/compatibility/oracle-testing) — how reference values are captured.
