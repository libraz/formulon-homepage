---
description: 'Follow a workbook from open to save: load .xlsx or .xlsb bytes, edit cells, recalculate, then read values or write bytes, plus threading and reuse notes.'
---

# Workbook Lifecycle

Most Formulon integrations follow the same lifecycle: open bytes, mutate, read or save, with the recalculation in between. Knowing where each step happens helps separate calculation responsibilities from IO, UI, and persistence.

<CellFeatureDemo feature="save-reload" />

<DiagramFlow :steps="[
  { label: 'Open workbook bytes', note: 'XLSX or XLSB, sniffed from content' },
  { label: 'Parse workbook model', note: 'sheets · cells · styles · names' },
  { label: 'Apply edits', note: 'values, formulas, structure' },
  { label: 'Update dependency graph', note: 'forward and reverse edges' },
  { label: 'Recalculate', note: 'before a read or save, or on recalc()' },
  { label: 'Read or save', note: 'values, or bytes' }
]" label="Workbook lifecycle: open bytes, parse the model, apply edits, update the dependency graph, recalculate, then read values or save bytes" caption="Edits only mark cells dirty; values are current again once the engine calculates, on the next read or save in Auto mode or on recalc()." />

::: info Glossary: workbook model
The in-memory representation of a workbook after parsing — sheets, cells, styles, defined names, tables, and the engine state that drives recalculation. Host APIs operate on this model rather than on raw file bytes.
:::

## Create a profile-shaped workbook

`createDefault()` / `create_default()` creates one `Sheet1` with the default runtime profile `win-365-en_US`. Its sheet declares no default row height, so rows lay out on screen at the Normal font's row height on the profile's host (15 pt for this workbook), and print layout uses 102/7 pt ([sheet defaults](/workbook/presentation#sheet-defaults)).

To start with the locale-specific template Excel uses for a new workbook, call `Workbook.createForProfile(profileId)` in JavaScript (WASM and Native Node), or `Workbook.create_for_profile(profile_id)` in Python. The factory sets the profile, body font, localized Normal style and first sheet names, page margins, the Mac row and base-column metrics, and the Windows default row height. CJK locales also receive a phonetic font and vertically centred Normal style.

Mac defaults are measured. Under a Windows profile the default row height is measured for Calibri, ＭＳ Ｐゴシック, 游ゴシック and Meiryo UI at 8 to 12, 14, 16 and 18 pt, Aptos Narrow takes Calibri 11's 15 pt, and the column metrics are estimates. No theme part is created, so the engine resolves the default Office theme.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createForProfile('mac-365-ja_JP')
console.log(wb.getProfileId(), wb.ooxml.getFont(0).name) // mac-365-ja_JP 游ゴシック
```

```python run [Python]
from formulon import Workbook

with Workbook.create_for_profile("mac-365-ja_JP") as wb:
    print(wb.get_profile_id(), wb.ooxml.get_font(0).name)  # mac-365-ja_JP 游ゴシック
```

:::

Native Node exposes the same `Workbook` through the `createFormulon()` of its staged entry; see [Native Node](/runtimes/node-native).

### Load under a profile {#load-under-a-profile}

`Workbook.load(bytes, { profileId })` (Python `Workbook.load(source, profile_id=...)`) loads a file under a profile. Omitted, the workbook gets `win-365-en_US`, as a new default workbook does; an unknown or empty id throws `FormulonError` with `StatusCode.InvalidArgument`.

Loading under a profile keeps every cached value and stale mark the file has; sheet names are still checked under the default host while the file is read. `wb.setProfileId()` / `wb.set_profile_id()` on a loaded workbook changes the profile too, but marks every formula dirty. Neither applies the new-workbook fonts, sheet names, margins, or other template defaults.

## Open

Load `.xlsx` or `.xlsb` bytes with `Workbook.load`, which takes a `Uint8Array`, a Node `Buffer` or an `ArrayBuffer` (read a `Blob` with `await blob.arrayBuffer()`). The format is detected from the package contents, not from a file name.

A load that fails throws `FormulonError`: empty input is `StatusCode.InvalidArgument`, and bytes that are not a ZIP package throw a `StatusCode.Io*` code. Python's `Workbook.load` also accepts a path or a binary file object, and raises `FormulonError` (an `InvalidArgumentError` for empty input):

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
let bytes
{
  using source = formulon.Workbook.createDefault()
  bytes = source.save()
}

using wb = formulon.Workbook.load(bytes)
console.log(wb.listSheets().length) // 1

try {
  formulon.Workbook.load(new Uint8Array(0))
} catch (e) {
  console.log(e.name, e.code === StatusCode.InvalidArgument) // FormulonError true
}
```

```python run [Python]
from formulon import FormulonError, InvalidArgumentError, Workbook

with Workbook.create_default() as source:
    blob = source.save()

with Workbook.load(blob) as wb:
    print(len(wb))  # 1

try:
    Workbook.load(b"")
except InvalidArgumentError as e:
    print(isinstance(e, FormulonError))  # True
```

:::

The reader builds the model from cells, formulas, styles, defined names, tables, comments, hyperlinks, merges, validations, conditional formats, pivot caches, and external-link tables. Parts it does not model are kept as passthrough bytes so the file round-trips; `wb.ooxml.listPassthroughs()` / `wb.ooxml.list_passthroughs()` lists their paths, and `hasPassthrough(path)` / `has_passthrough(path)` tells whether one part is kept this way.

Both cover only parts the reader keeps as stored without modelling them. Parts the workbook writes from its model are not listed:

- the styles part and every PivotTable read into the model;
- the VML drawing of a sheet's notes;
- on an `.xlsb`, each sheet's binary index and the parts of each external-book link.

The calculation chain and volatile dependencies are not kept at all. A PivotTable from an `.xlsb` file that the reader cannot read is missing from `ws.listPivots()` and has its parts listed.

Loading computes nothing yet:

- Formulas are marked dirty.
- A pivot cache is not rebuilt from its source range.
- An external reference such as `[1]Sheet1!A1` reads the values cached in the file.

Formulon never opens the source workbook or fetches a network target. See [File formats](/workbook/file-formats) for what each format preserves.

::: warning WASM workbook handles wrap native memory
WASM `Workbook` instances own C++ memory allocated inside the WASM heap and must be released with `wb.dispose()`, or a `using wb = ...` declaration, once you are done. `dispose()` is idempotent; after it, `wb.disposed` is `true` and every call on the workbook or on one of its `Sheet` handles throws `FormulonError` with `StatusCode.BindingInvalidHandle`.

Both npm packages may also release a workbook the caller forgot when the garbage collector reclaims it, but that is best-effort: the collector can run late or never, so call `dispose()` when memory must come back at a known point.

Python's `with Workbook.load(...)` block calls `close()` for you, and a closed workbook raises `WorkbookClosedError`. CLI processes need no cleanup.
:::

## Edit

Cells, formulas, sheet structure, defined names, tables, styles, and many other workbook properties can be updated through the binding's surface. WASM, Native Node, and Python expose broad workbook APIs; the CLI does not edit cells directly and instead focuses on recalculation and inspection commands.

## Recalculate

In the default Auto calc mode the engine computes dirty cells itself: before a value read and before `save()`.

- `wb.recalc()` computes them at a chosen moment and is what Manual mode relies on.
- `ws.recalcViewport(range)` updates only the dirty formula cells needed for the requested output range of one sheet and leaves unrelated dirty cells for later.
- `wb.hasDirtyCells()` (Python `has_dirty_cells()`) reports whether edits have been made since the last full calculation; a workbook reports `true` right after `load` when its file loads with formulas dirty, and `recalcViewport` does not clear it.
- `wb.recalcFull()` (Python `recalc_full()`) computes every formula, dirty or not.

See [Recalculation](/workbook/recalculation) for the calc modes, volatile functions, dependency closure, and iterative calculation.

## Read or save

A read returns a current value without a preceding `recalc()`. `save()` computes dirty cells first, so the saved bytes hold formula and cached-value pairs for downstream consumers that do not run a calculation engine:

::: code-group

```js run [JavaScript]
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
let saved
{
  using wb = formulon.Workbook.createDefault()
  const ws = wb.sheet(0)
  ws.setNumber('A1', 4)
  ws.setFormula('B1', '=A1*A1')
  console.log(ws.getValue('B1')) // 16
  ws.setNumber('A1', 5)
  saved = wb.save() // Uint8Array; B1 is computed before writing
}

// Manual mode reads the value cached in the file instead of recomputing it.
using reloaded = formulon.Workbook.load(saved)
reloaded.setCalcMode(CalcMode.Manual)
console.log(reloaded.sheet(0).getValue('B1')) // 25
```

```python run [Python]
from formulon import CalcMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 4
    ws["B1"] = "=A1*A1"
    print(ws["B1"])  # 16.0
    ws["A1"] = 5
    saved = wb.save()  # bytes; B1 is computed before writing

# Manual mode reads the value cached in the file instead of recomputing it.
with Workbook.load(saved) as reloaded:
    reloaded.set_calc_mode(CalcMode.MANUAL)
    print(reloaded[0]["B1"])  # 25.0
```

:::

Load a workbook or generate a sample, then watch it recalculate and download the saved bytes.

<RecalcDemo />

`wb.save(formulon.WorkbookFormat.Xlsb)` writes XLSB in JavaScript. Python's `wb.save("out.xlsx")` writes a file and picks the format from the `.xlsx` or `.xlsb` extension; any other extension needs `format=`, and `save()` without a path returns bytes. To read the values a file stores instead of recomputing them, or to save stored values unchanged, set Manual mode and turn off `calcOnSave`; see [Reading the values stored in a file](/workbook/recalculation#reading-the-values-stored-in-a-file).

Iterating a workbook yields its sheets (`for (const ws of wb)` in JavaScript, `for ws in wb` in Python), and `ws.getUsedRange()` / `get_used_range()` returns the rectangle of populated cells, or `null` (`None`) for an empty sheet.

## Threading and reuse

`recalc()` is serial on every surface, and so is `recalcFull()` (Python `recalc_full()`), which computes every formula whether or not it is dirty. `wb.recalcParallel(threadCount)` (WASM and Native Node) runs the same calculation on worker threads where the build has them. `threadCount` is:

- `0` detects the thread count automatically, capped at 8.
- `1` for the caller thread only.
- `2`–`8` sets that number as the thread cap.

Results match `recalc()` either way. `wb.recalcFullParallel(threadCount)` is the parallel form of `recalcFull()`.

- The default `@libraz/formulon` WASM package is single-threaded and needs no cross-origin isolation. `recalcParallel()` still works there and returns stats with `workerThreadsStarted: 0`. Import `@libraz/formulon/threads` for pthread workers; a browser deployment then needs COOP/COEP headers.
- `@libraz/formulon-native` is built with pthreads.
- Python recalculates serially. The process runs one WASM instance: calls from different threads are serialized, memory the instance grew is not returned, the address space is 32-bit, and a trap makes every open workbook unusable. Use `multiprocessing`, with each process owning its workbooks, for parallel work.
- The CLI is serial unless `recalc` is given `--threads`.

A `Workbook` handle is **not safe to share across threads or workers**. If a host needs concurrent recalculation, give each worker its own `Workbook` instance:

<DiagramLayers :layers="[
  { title: 'Workers', nodes: [
      { label: 'Worker 1', note: 'owns one Workbook handle' },
      { label: 'Worker 2', note: 'owns one Workbook handle' },
      { label: 'Worker N', note: 'owns one Workbook handle' }
    ] },
  { title: 'Handles', nodes: [
      { label: 'Workbook A', note: 'used by one worker only' },
      { label: 'Workbook B', note: 'used by one worker only' },
      { label: 'Workbook N', note: 'used by one worker only' }
    ] }
]" label="Each worker owns an independent Workbook handle; no handle is shared across workers" caption="A Workbook handle is not safe to share across threads or workers, so concurrent recalculation needs one instance per worker." />

## Read next

- [Sheets, cells and structure](/workbook/operations) — sheets, cells, structures.
- [Recalculation](/workbook/recalculation) — the inner work between edit and read.
- [Lifecycle errors](/start/troubleshooting) — common failure messages and fixes.
