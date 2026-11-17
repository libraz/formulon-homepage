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

If `A1` changes to `12`, `B1` and `C1` become dirty: their cached values stay `20` and `21` until the engine computes them. In the default Auto mode that happens when a value is read or the workbook is saved, so `ws.getValue('C1')` returns `25` without a call to `recalc()`. `recalc()` computes the dirty cells at a moment the host picks, and it is the only trigger under Manual mode. A partial recalculation only updates the requested cells and the formulas they read.

A cell is dirty when an edit or a load has left its calculated value out of date; the dirty cells are what a calculation computes. (A pivot whose sheet cells are out of date after a cache change is called pending instead; see [Pivot tables](/workbook/pivots).)

`wb.hasDirtyCells()` (Python `has_dirty_cells()`) tells whether edits have been made since the last full calculation. It covers cells, names, the profile, and row, column and sheet edits, but not volatile functions: a workbook whose only formula is `=NOW()` reports `false` after a calculation. Right after `load()` it reports `true` when the file loads with its formulas dirty, or when the file marks some formulas for recalculation or leaves some without a cached value, as [Reading the values stored in a file](#reading-the-values-stored-in-a-file) describes. `recalcViewport` computes the cells it needs but does not shrink the dirty set, so a dependent left outside the requested rectangle keeps the flag `true`; a failed calculation leaves it set. Calling `recalc()` from inside the iterative-progress callback throws `FormulonError` with `StatusCode.GraphRecalcReentrant`, like every other `Workbook` method.

## When calculation runs

The calc mode (`CalcMode`) decides which calls compute dirty cells.

| `CalcMode` | Value reads and `save()` | `recalc()` |
| --- | --- | --- |
| `Auto` (default) | Compute dirty cells first | Computes them now |
| `AutoNoTable` | As `Auto`, but [data tables](#what-if-data-tables) are skipped | Skips data tables too; `recalcDataTables()` computes them |
| `Manual` | Return the stored value, `null` for a cell that has none; `save()` computes only when `calcOnSave` is on | Computes them |

Reads are the value getters (`getValue`, `getValues`, `getTypedValue`, `getDisplayText`, `listCells`, `getCellsInRange`, `iterRows`) and the formula evaluators. A read that triggers a calculation can fail with a `StatusCode.Graph*` code (4000–4006) when the calculation does, for example on a re-entrant call from the progress callback; the cells it did not finish stay dirty and the next read tries again.

Call `recalc()` when:

- the workbook is in Manual mode, where nothing else computes;
- a calculation should happen at a known point, such as before a timed section or inside a `try` that handles its failure;
- the host wants the parallel scheduler (`recalcParallel`) or an iterative-progress callback to run once for the whole workbook.

`recalcViewport` computes the cells one rectangle needs and nothing more; see [Full vs partial recalculation](#full-vs-partial-recalculation).

`wb.recalcFull()` (Python `recalc_full()`, C `fm_workbook_recalc_full`) computes every formula in every sheet, dirty or not, under any calc mode, as Excel's full calculation does. A file that opens with its stored values keeps them until something recomputes them, and this is the call that computes all of them afresh. Data tables follow the calc mode as in `recalc()`, so under `AutoNoTable` call `recalcDataTables()` for them. A call that fails leaves every formula dirty. `wb.recalcFullParallel(threadCount)` (WASM and Native Node, C `fm_workbook_recalc_full_parallel`) runs the same pass on the parallel scheduler and returns its statistics, as `recalcParallel` does.

### Reading the values stored in a file

A file is read the way Excel opens it. A file saved in Auto mode that asks for a full calculation on load (`fullCalcOnLoad`), or whose `calcId` differs from the one the current Excel stamps, has every formula marked dirty, so the first read or `save()` recomputes them and replaces the values the file carried. Any other file keeps its cached values, and only two kinds of formula start dirty: the formulas the file marks for recalculation and the formulas without a cached value. A file saved in Manual mode stays in Manual mode, keeps its cached values the same way and ignores `fullCalcOnLoad`; there, the first `recalc()` computes the dirty formulas and the cells that read them. `recalcFull()` recomputes every formula of a file that opened with its stored values. To read the stored values of a file that loads dirty as they are, switch to Manual mode right after the load. `wb.setCalcOnSave(false)` additionally makes a Manual-mode `save()` write the stored values unchanged; in Auto mode `save()` always computes first.

::: code-group

```js run [JavaScript]
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
let bytes
{
  using wb = formulon.Workbook.createDefault()
  const ws = wb.sheet(0)
  ws.setNumber('A1', 10)
  ws.setFormula('B1', '=A1*2')
  wb.recalc()
  // Change the input without recomputing and save the stored values as they are.
  wb.setCalcMode(CalcMode.Manual)
  wb.setCalcOnSave(false)
  ws.setNumber('A1', 20)
  bytes = wb.save()
}

using loaded = formulon.Workbook.load(bytes)
loaded.setCalcMode(CalcMode.Manual)
console.log(loaded.sheet(0).getValue('B1')) // 20
loaded.setCalcMode(CalcMode.Auto)
console.log(loaded.sheet(0).getValue('B1')) // 40
```

```python run [Python]
from formulon import CalcMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 10
    ws["B1"] = "=A1*2"
    wb.recalc()
    # Change the input without recomputing and save the stored values as they are.
    wb.set_calc_mode(CalcMode.MANUAL)
    wb.set_calc_on_save(False)
    ws["A1"] = 20
    data = wb.save()

with Workbook.load(data) as loaded:
    loaded.set_calc_mode(CalcMode.MANUAL)
    print(loaded[0]["B1"])  # 20.0
    loaded.set_calc_mode(CalcMode.AUTO)
    print(loaded[0]["B1"])  # 40.0
```

:::

### Telling which values are stale {#stale-values}

Under `Manual` or `AutoNoTable`, a formula cell can hold a value that its inputs have since outdated. `ws.isCellStale(row, col)` (or an A1 address; Python `is_cell_stale()`) tells whether it does, without recalculating, so a host can draw those cells differently. Under `Auto` it is always `false`, because a read computes the cell first. A cell without a formula, an empty cell and a member of a spill read `false`; ask the spill's anchor instead. While any edit is pending, every volatile formula (`NOW`, `RAND`, `OFFSET`, `INDIRECT` and the like) and every formula that reads one, directly or through other cells, is stale too, as Excel marks them. A Manual-mode save computes every pending formula first, so nothing stays stale, unless `wb.setCalcOnSave(false)` (Python `set_calc_on_save(False)`) is set. With it off, the save records every stale formula as needing recalculation, as Excel does, and marks the workbook as not fully calculated. Either way, every volatile formula and every formula that reads one is recorded as needing recalculation. Loading a file saved in Manual mode reports the recorded formulas as stale again.

::: code-group

```js run [JavaScript]
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
wb.setCalcMode(CalcMode.Manual)
ws.setValue('A1', 1)
ws.setFormula('B1', '=A1')
wb.recalc()
ws.setValue('A1', 2)
console.log(ws.isCellStale('B1'), ws.isCellStale('A1')) // true false
wb.recalc()
console.log(ws.isCellStale('B1')) // false
```

```python run [Python]
from formulon import CalcMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    wb.set_calc_mode(CalcMode.MANUAL)
    ws["A1"] = 1
    ws["B1"] = "=A1"
    wb.recalc()
    ws["A1"] = 2
    print(ws.is_cell_stale("B1"), ws.is_cell_stale("A1"))  # True False
    wb.recalc()
    print(ws.is_cell_stale("B1"))  # False
```

:::

### Volatile functions

`NOW`, `TODAY`, `RAND` and the other volatile functions re-evaluate when an edit or a `recalc()` calculates them. A read does not re-evaluate them: two reads of `=RAND()` with no edit in between return the same number.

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
| Dirty set | Cells whose value must be recomputed before a read returns a current value |
| Volatile functions | `NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `OFFSET`, `INDIRECT`, `INFO`, `CELL`, `FORMULATEXT`, `SHEET`, and `SHEETS`, which are always treated as dirty |
| Workbook clock | An optional local civil-time reading shared by `NOW`, `TODAY`, and pivot relative-period filters |
| Iterative settings | Iteration enabled / disabled, max iterations, max change for cyclic models |
| Dynamic-array spill shapes | Per-anchor result shapes so dependents can be re-shaped or invalidated correctly |
| Calc mode | `Auto`, `Manual` or `AutoNoTable`, saved in the file; it decides whether reads and saves compute dirty cells (see [When calculation runs](#when-calculation-runs)). `AutoNoTable` skips [data tables](#what-if-data-tables) |
| Data tables | What-If `TABLE()` ranges, recomputed by a calculation pass that had work to do |

<DiagramLayers :layers="[
  { title: 'Edit', nodes: [{ label: 'Edit / set_cell', note: 'changes a cell value or formula' }, { label: 'Volatile functions', note: 'NOW · RAND · INDIRECT · …' }] },
  { title: 'Dirty tracking', nodes: [{ label: 'Mark dirty', note: 'walks reverse edges of the graph' }] },
  { title: 'Recalc', nodes: [{ label: 'Read, save, recalc or recalcViewport', note: 'all dirty cells, or a requested closure' }] },
  { title: 'Per cell', nodes: [{ label: 'Non-array result', note: 'writes the value' }, { label: 'Dynamic array', note: 'updates spill shape and dependents' }] },
  { title: 'Done', nodes: [{ label: 'Mark clean', note: 'a full calculation clears the whole dirty set' }] }
]" label="Edits and volatile functions mark cells dirty; recalc evaluates them, writes values or updates spill shapes, then marks them clean" caption="recalcViewport makes only the requested cells current; only a full calculation clears the whole dirty set." />

That graph can also be read back through the `Sheet` handle. For `C1 = B1+1`, `ws.getPrecedents(0, 2, 1)` returns `B1`, the cell that `C1` reads. For `B1 = A1*2`, `ws.getDependents(0, 1, 1)` returns `C1`, the formula cell that reads `B1`. Both take `(row, col, depth)` and return `{ sheet, row, col }` nodes; Python spells them `ws.get_precedents()` and `ws.get_dependents()`, with `depth` defaulting to `1`. Pick a cell in the seeded sheet below and the arrows are drawn from the addresses those calls returned. Raise the depth and the chain behind `D1` unwinds a column at a time, back to the literals in column A.

<TraceDemo />

## Full vs partial recalculation

A full calculation (`recalc()`, or the one a read or save runs) walks every dirty cell in topological order, and visits cells in a deterministic order, so spill winners and legacy array blocks resolve the same way on every run. `ws.recalcViewport(rect)` (Python `ws.recalc_viewport(rect)`) recomputes the dirty formula cells needed to make the requested rectangle of that sheet current, including their transitive precedents, and returns how many cells it recomputed. Dirty cells outside that dependency closure, including dependents of cells just recomputed, remain dirty and keep their previous cached values. A later read in Auto mode, a `recalc()`, or a partial recalc whose closure includes them refreshes them. Pass the output cells you want to display; use `recalc()` to update the whole workbook under Manual mode.

The rectangle is an A1 string or a `CellRect` with inclusive bounds. For example, if `B1` refers to `A1`, `C1` to `B1` and `D1` to `C1`, pass `B1:C1` after changing `A1` so both displayed results become current while `D1` stays dirty until it is read:

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setNumber('A1', 10)
ws.setFormula('B1', '=A1*2')
ws.setFormula('C1', '=B1+1')
ws.setFormula('D1', '=C1+1')
const recomputed = ws.recalcViewport('B1:C1')
console.log(`recomputed ${recomputed} cell(s)`) // recomputed 2 cell(s)
console.log(wb.hasDirtyCells()) // true
console.log(ws.getValue('D1')) // 22
console.log(wb.hasDirtyCells()) // false
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 10
    ws["B1"] = "=A1*2"
    ws["C1"] = "=B1+1"
    ws["D1"] = "=C1+1"
    recomputed = ws.recalc_viewport("B1:C1")
    print(f"recomputed {recomputed} cell(s)")  # recomputed 2 cell(s)
    print(wb.has_dirty_cells())  # True
    print(ws["D1"])  # 22.0
    print(wb.has_dirty_cells())  # False
```

:::

## Pinning clock-dependent calculations

When a workbook has no pinned clock, `NOW()`, `TODAY()`, and pivot relative-period filters read the host clock. Each read can observe a different instant, including across a midnight boundary. A pin gives all of them one local civil-time reading for a reproducible recalculation.

The pin lives on the `Workbook`. JavaScript uses `wb.getPinnedNow()` and `wb.setPinnedNow(time)`, where `time` is a `CivilTime` object (`year`, `month`, `day`, `hour`, `minute`, `second`) or a `Date` (read through its local getters, milliseconds dropped), and `null` clears the pin; the getter returns `null` while the host clock is active. Python uses `wb.get_pinned_now()` and `wb.set_pinned_now(t)` with a `datetime.datetime`, a `datetime.date` (midnight) or `None`. The CLI takes `--now <date[Thh:mm:ss]>`.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setFormula('A1', '=TODAY()')
wb.setPinnedNow({ year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 })
console.log(ws.getValue('A1')) // 46253
console.log(wb.getPinnedNow()) // { year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 }
wb.setPinnedNow(null)
console.log(wb.getPinnedNow()) // null
```

```python run [Python]
import datetime

from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = "=TODAY()"
    wb.set_pinned_now(datetime.datetime(2026, 8, 19, 12, 0, 0))
    print(ws["A1"])  # 46253.0
    print(wb.get_pinned_now())  # 2026-08-19 12:00:00
    wb.set_pinned_now(None)
    print(wb.get_pinned_now())  # None
```

:::

The pin uses local civil fields rather than a timestamp, so it has no residual timezone interpretation. An invalid pin throws `FormulonError` with `StatusCode.InvalidArgument`: `setPinnedNow()` rejects a year outside 1900–9999, a month outside 1–12, an invalid day for that month, an hour outside 0–23, or a minute / second outside 0–59; it does not roll invalid fields into another date. Setting or clearing the pin marks every formula cell dirty and clears affected derived PivotTable results; the cached values are recomputed by the next read in Auto mode or by `recalc()`. The pin is model state, not file state: saving does not record it and a reloaded workbook follows the host clock until pinned again.

## Workbook-wide invalidation

Changing iterative-calculation options, the Excel profile, or the pinned clock marks every formula cell dirty. A profile given to `Workbook.load` (`{ profileId }`, Python `profile_id=`) is not a change: the workbook opens under it with the dirty state the file sets, so a file saved in Manual mode keeps its own stale formulas. Selecting a profile with `setProfileId` after the load marks every formula dirty instead. Context-dependent changes also clear derived PivotTable results that depend on them. The next calculation, which is the next read in Auto mode or a `recalc()`, refreshes the formulas and any dependent pivot results; setting an identical effective value is a no-op.

## Calculation settings and file persistence

Calc mode (`wb.getCalcMode()` / `wb.setCalcMode()`, with `CalcMode.Auto`, `Manual`, or `AutoNoTable`; `get_calc_mode()` / `set_calc_mode()` in Python) and iterative settings are workbook state while the workbook is open, and the mode is saved in the file. The mode decides when dirty cells are computed, as [When calculation runs](#when-calculation-runs) describes. A workbook loaded with `Manual` stays manual, so reading it returns its stored values until `recalc()`.

The other `<calcPr>` settings have typed accessors too, and every attribute of the element is kept across a resave:

| Setting | JavaScript (`wb`) | Python (`wb`) |
| --- | --- | --- |
| Set precision as displayed (`fullPrecision`; metadata only) | `getFullPrecision()` / `setFullPrecision(value)` | `get_full_precision()` / `set_full_precision(value)` |
| Recalculate before saving under Manual mode (`calcOnSave`, default on) | `getCalcOnSave()` / `setCalcOnSave(value)` | `get_calc_on_save()` / `set_calc_on_save(value)` |
| Reference notation (`refMode`) | `getRefMode()` / `setRefMode(RefMode.A1 \| RefMode.R1C1)` | `get_ref_mode()` / `set_ref_mode(mode)` |
| 1904 date system (`<workbookPr date1904>`) | `getDate1904()` / `setDate1904(value)` | `get_date1904()` / `set_date1904(value)` |
| [Compatibility Version](#compatibility-version) | `getCompatibilityVersion()` / `setCompatibilityVersion(version)` | `get_compatibility_version()` / `set_compatibility_version(version)` |

The flag getters return `boolean` (`bool` in Python), and the reference-notation getter returns a `RefMode`. `setDate1904()` switches the date system without converting stored serials, so every date shifts by 1462 days.

XLSX stores these in `<calcPr>` and `<workbookPr>`. The XLSB writer emits them as `BrtCalcProp` and `BrtWbProp`, so manual calculation and iteration settings survive a binary save. See [File formats](/workbook/file-formats) for what XLSB leaves out.

### Compatibility Version {#compatibility-version}

Excel's Compatibility Version decides how `LEN`, `MID`, `FIND`, `SEARCH` and `REPLACE` count positions in text. Under version 2 they count characters, so a character outside the Basic Multilingual Plane, such as an emoji or a rare CJK ideograph, is one position. Under version 1 they count UTF-16 units, and such a character is two. `LEFT` and `RIGHT` count it as one position under every version, as Excel does. The rule is the same on every profile, Mac and Windows alike.

| Formula, with `A1` holding `a😀b😁c` | Version 2 | Version 1 |
| --- | --- | --- |
| `=LEN(A1)` | `5` | `7` |
| `=FIND("b",A1)` | `3` | `4` |
| `=MID(A1,2,3)` | `😀b😁` | `😀b` |
| `=LEFT(A1,3)` | `a😀b` | `a😀b` |

`wb.getCompatibilityVersion()` (Python `get_compatibility_version()`) returns a `CompatibilityVersion`: `Version1`, `Version2` or `Version3` (Python `VERSION_1` to `VERSION_3`), whose values 1 to 3 are the numbers the file stores. A new workbook is version 2. A loaded workbook whose file carries no version is version 1, as in Excel, and `getCompatibilityVersion()` returns `Version1` for it; such files include those written by other tools and those Excel saved under version 1. Version 3 adds nested arrays, which Formulon does not implement, and evaluates as version 2. A number above 3, stamped by a later Excel, is returned as stored (a plain number in JavaScript, a `CompatibilityVersion` value named `VERSION_<n>` in Python), evaluates as version 2 and is written back unchanged. `setCompatibilityVersion(version)` marks every formula dirty only when the change crosses between version 1 and the other two; setting the current value changes nothing, and a value outside the enum, including a number above 3 read back from the getter, fails with `StatusCode.InvalidArgument` and leaves the workbook unchanged. Both `.xlsx` and `.xlsb` read and write the version. A save writes what the workbook holds: a loaded file keeps the version it carries, a file without one stays without one, and a new workbook is saved with version 2.

::: code-group

```js run [JavaScript]
import createFormulon, { CompatibilityVersion } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', 'a😀b😁c')
ws.setFormula('B1', '=LEN(A1)')
console.log(wb.getCompatibilityVersion(), ws.getValue('B1')) // 2 5
wb.setCompatibilityVersion(CompatibilityVersion.Version1)
console.log(ws.getValue('B1')) // 7
```

```python run [Python]
from formulon import CompatibilityVersion, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = "a😀b😁c"
    ws["B1"] = "=LEN(A1)"
    print(int(wb.get_compatibility_version()), ws["B1"])  # 2 5.0
    wb.set_compatibility_version(CompatibilityVersion.VERSION_1)
    print(ws["B1"])  # 7.0
```

:::

Under version 1, a `MID` or `REPLACE` cut that falls inside a two-unit character takes the whole character, where Excel returns half of it. When Mac Excel opens a file that carries no version and has no cached values, it calculates under version 2 until the next full recalculation. Formulon does not recalculate at open, so cached values stay as written, and computes such a file as version 1 on its first recalculation ([Differences that remain](/compatibility/edge-cases#differences-that-remain)).

## What-If data tables

A What-If data table (`<f t="dataTable">`) is modelled, not frozen into values. The sheet keeps each table's result range, its orientation and its input cells, and a save writes the formula back on the anchor cell. Substitution values sit in the row above the result range and the column to its left. A one-variable table has a row or a column input cell; a two-variable table has both.

A full calculation fills the result cells by substituting each value into the input cell(s), recalculating the cells that read them, and restoring the inputs. Under `CalcMode.AutoNoTable` a calculation leaves them alone until `wb.recalcDataTables()` (`recalc_data_tables()`), which computes every table on demand whatever the mode. `ws.recalcViewport()` never computes data tables.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
// Column input B1 receives the values in A3:A5; B3:B5 holds =B1*2 results.
ws.setNumber('B1', 10)
ws.setFormula('B2', '=B1*2') // the formula row
ws.setValues('A3', [[1], [2], [3]])
ws.addDataTable({ range: 'B3:B5', columnInput: 'B1' })
console.log(ws.getValue('B4')) // 4
console.log(ws.getDataTable('B4')?.twoDimensional) // false
```

```python run [Python]
from formulon import DataTableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    # Column input B1 receives the values in A3:A5; B3:B5 holds =B1*2 results.
    ws["B1"] = 10
    ws["B2"] = "=B1*2"  # the formula row
    ws["A3:A5"] = [[1], [2], [3]]
    ws.add_data_table(DataTableInput(range="B3:B5", column_input="B1"))
    print(ws["B4"])  # 4.0
    print(ws.get_data_table("B4").two_dimensional)  # False
```

:::

- `ws.addDataTable({ range, rowInput, columnInput })` / `ws.add_data_table(DataTableInput(range=range, row_input=..., column_input=...))` creates a table over the result range (`range` and the input cells take A1 strings or the record forms; the `DataTable` a read returns passes back as is); the range needs a row above and a column to its left, and the inputs must lie outside it. Otherwise it throws `FormulonError` with `StatusCode.DataTableInvalid` (8005), as it does for a range that overlaps another table. The result cells are filled by the next calculation.
- `ws.getDataTable(row, col)` / `get_data_table(row, col)` returns the table whose result range contains the cell, or `null` (Python `None`) when none does. `ws.removeDataTable(row, col)` removes it and blanks its result cells.
- The result range refuses cell writes with `StatusCode.PreconditionFailed` ("cannot change part of a data table"). Row and column inserts and deletes that cut into a table, either its result range or the header row and column, are refused with the same status; deleting the whole block removes the table. Edits outside shift the range and its input cells.
- Deleting an input cell marks that input `deleted`, and the table evaluates to `#REF!`.
- Result cells report `=TABLE(row_input,column_input)` through the formula getters. `FORMULATEXT` returns `{=TABLE(...)}` as it does for an array formula, and `ISFORMULA` is `TRUE`.

XLSX and XLSB both round-trip data tables; XLSB writes them as `BrtTable`.

## Recovering a missing-sheet reference

A formula entered while a referenced sheet is absent initially evaluates to `#REF!`. Adding that sheet, or renaming an existing sheet into the referenced name, reparses the affected formulas and rebuilds their dependencies. The next calculation produces the result, and later edits continue to propagate. Recovery covers direct references, ranges, 3-D spans, defined-name aliases, and spill references; unrelated spills remain intact.

## `INDIRECT` and R1C1 references

`INDIRECT(ref_text, FALSE)` parses `ref_text` as R1C1 text. Absolute references use forms such as `R5C2`; relative axes use forms such as `R[-1]C`, resolved from the cell containing the formula. A bare `R` or `C` means the current row or column, and an endpoint naming only one axis is unbounded along the other (`R5` is the whole of row 5, just as `5:5` is). The `a1` argument selects a grammar rather than adding a fallback: A1 text with `FALSE`, and R1C1 text with `TRUE`, return `#REF!`. Relative R1C1 text also returns `#REF!` when an ad-hoc evaluation entry point has no formula cell to use as its anchor.

## Iterative calculation

Workbooks with intentional cycles — interest accrual, goal-seek style fixed points — need iterative calculation. The solver sweeps independent cyclic components together and applies a workbook-wide change test, stopping when the maximum change falls below the configured tolerance or the iteration cap is hit.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
// A1 and B1 read each other: A1 = B1 / 2 + 1 settles at 2.
ws.setFormula('A1', '=B1*0.5+1')
ws.setFormula('B1', '=A1')
wb.updateIterative({ enabled: true, maxIterations: 100, maxChange: 0.001 })
let sweeps = 0
wb.setIterativeProgress(() => {
  sweeps += 1
  return true // false aborts the solve
})
wb.recalc()
console.log(wb.getIterative()) // { enabled: true, maxIterations: 100, maxChange: 0.001 }
const a1 = ws.getValue('A1')
console.log(sweeps > 0, typeof a1 === 'number' && a1.toFixed(2)) // true 2.00
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    # A1 and B1 read each other: A1 = B1 / 2 + 1 settles at 2.
    ws["A1"] = "=B1*0.5+1"
    ws["B1"] = "=A1"
    wb.update_iterative(enabled=True, max_iterations=100, max_change=0.001)
    wb.recalc()
    print(wb.get_iterative())  # IterativeSettings(enabled=True, max_iterations=100, max_change=0.001)
    print(f"{ws['A1']:.2f}")  # 2.00
```

:::

`wb.setIterativeProgress(callback)` registers a callback, called as `(iteration, maxResidual, maxIterations)`, that fires after every sweep over the cyclic cells; `null` removes it. The limits themselves are fields of the `updateIterative()` patch, and an omitted field keeps its stored value, so `wb.updateIterative({ enabled: false })` toggles iteration while keeping the limits. The callback is JavaScript-only. It runs while the solver holds the workbook mid-sweep, so it must not call any method on that workbook: such a call, a read included, throws `FormulonError` with `code === StatusCode.GraphRecalcReentrant` (4005) and changes nothing. Python's `update_iterative()` takes the same three fields as keyword-only arguments.

`wb.getIterative()` returns `{ enabled, maxIterations, maxChange }`; Python's `get_iterative()` returns an `IterativeSettings` record with `enabled`, `max_iterations`, and `max_change`. `maxIterations` must be in `1..32767`: 0 or a larger value throws `InvalidArgument` and is not stored. A loaded workbook that declares a larger `iterateCount` reads back as `32767`.

A `maxChange` that is not finite throws `FormulonError` with `StatusCode.InvalidArgument`. A negative `maxChange` fails the same way, and the stored value stays. JavaScript throws `TypeError` for a `maxIterations` that is not a `Number`, `RangeError` for a fractional or non-finite one or one beyond 32 bits, and `StatusCode.InvalidArgument` for 0, a negative number or one above 32767 (`Workbook.updateIterative maxIterations must be in 1..32767`). Python raises `TypeError` for a `float` or `bool`, `ValueError` for an integer beyond 32 bits, and `InvalidArgumentError` for 0, a negative value or one above 32767.

::: warning Cycles outside iteration need inspection
If iterative calculation is **off**, a cycle containing a single formula cell (for example, `=A1+1` in `A1`) holds `0`; a cycle involving multiple cells produces `#REF!`. A cycle that closes through dynamic references such as `OFFSET` or `INDIRECT` may retain its prior cached values instead. These results are not host exceptions: `recalc()` returns normally. Turn iteration on explicitly when cycles are intentional.
:::

### Finding the cells in a cycle {#circular-references}

`ws.listCircularReferences()` (Python `list_circular_references()`) returns the cells of the sheet that sit in an unresolved circular reference, as `{ row, col }` in row-major order, and an empty list when there are none. Excel's status bar names one cell of a cycle, and which one depends on the order the formulas were entered, which a workbook does not record, so Formulon lists every member. A cell that only reads a cycle is not listed. A cycle that crosses sheets is listed on each sheet for that sheet's own cells. Under `Auto` the call calculates first; while iterative calculation is on, nothing is listed. Call it when the list is shown rather than on every render.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setFormula('C2', '=A1')
ws.setFormula('A1', '=B3')
ws.setFormula('B3', '=C2')
ws.setFormula('D1', '=A1+1') // reads the cycle, is not part of it
console.log(ws.listCircularReferences().map(({ row, col }) => [row, col])) // [ [ 0, 0 ], [ 1, 2 ], [ 2, 1 ] ]
wb.updateIterative({ enabled: true })
console.log(ws.listCircularReferences().length) // 0
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["C2"] = "=A1"
    ws["A1"] = "=B3"
    ws["B3"] = "=C2"
    ws["D1"] = "=A1+1"  # reads the cycle, is not part of it
    print([(c.row, c.col) for c in ws.list_circular_references()])  # [(0, 0), (1, 2), (2, 1)]
    wb.update_iterative(enabled=True)
    print(len(ws.list_circular_references()))  # 0
```

:::

The panel below solves a two-cell cycle with those same three arguments exposed. Tighten `maxChange` and the solve takes more sweeps to get under it; set an iteration cap below what the tolerance needs and the solve stops early, reporting the run as not converged with its last residual still above the guide line.

<IterativeDemo />

## Correctness over speed

All recalculation uses the tree-walker. Release, development, and test builds use one evaluator and one evaluation path. Goldens (committed Excel-derived reference values) gate compatibility changes, and speed work that would diverge from them is rejected.

## Read next

- [Formula engine](/workbook/formula-engine) — value kinds, coordinates, error propagation.
- [Dynamic arrays](/workbook/dynamic-arrays) — spill shape and recalc interaction.
- [Oracle testing](/compatibility/oracle-testing) — how reference values are captured.
