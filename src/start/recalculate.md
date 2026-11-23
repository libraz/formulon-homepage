---
title: Recalculate an Excel Workbook without Excel
description: Load .xlsx bytes, change input cells, recalculate formulas, and save the workbook from JavaScript, Python, or the CLI with no Excel installed.
---

# Recalculate an Excel Workbook without Excel

Load workbook bytes, change inputs, read the recalculated results, and save new bytes. No desktop application is involved.

<CellFeatureDemo feature="recalc-chain" />

::: tip Test with a real workbook early
Single-formula tests prove the package loads. A representative workbook proves whether file structures, formulas, and locale assumptions fit your use case.
:::

<DiagramFlow
  :steps="[
    { label: 'Input bytes', note: 'An .xlsx read by the host', tone: 'alt' },
    { label: 'Workbook.load', note: 'Python: the same name' },
    { label: 'Change inputs', note: 'Sheet setValue, setFormula' },
    { label: 'Read results', note: 'Auto mode computes dirty cells first' },
    { label: 'save()', note: 'Computes dirty cells, then writes' },
    { label: 'Output bytes', note: 'The host stores the file', tone: 'alt' }
  ]"
  label="Load workbook bytes, change inputs, read the recalculated results, then save new bytes for the host to store"
  caption="Bytes in, bytes out: the host owns the files, and in Auto mode both a read and save() compute dirty cells first."
/>

## JavaScript / WASM

```js run
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

// Write an input workbook first, so the example needs no existing file.
const source = formulon.Workbook.createDefault()
try {
  const sheet = source.sheet(0)
  sheet.setValue('B4', 100000)
  sheet.setFormula('B6', '=B4*1.1')
  await writeFile('input.xlsx', source.save())
} finally {
  source.dispose()
}

const wb = formulon.Workbook.load(await readFile('input.xlsx'))
try {
  wb.setProfileId('win-365-en_US')
  wb.setPinnedNow({ year: 2026, month: 10, day: 9, hour: 9, minute: 30, second: 0 })

  const ws = wb.sheet('Sheet1')
  ws.setValue('B4', 125000)

  console.log(ws.getValue('B6')) // 137500

  await writeFile('output.xlsx', wb.save())
} finally {
  wb.dispose()
}
```

`Workbook.load` takes a `Uint8Array` or an `ArrayBuffer`, and `save` returns a `Uint8Array`, so in a browser the same calls work on the bytes of an uploaded file (`await blob.arrayBuffer()`); only the file reads and writes change. `dispose()` releases the native workbook; where the runtime supports explicit resource management (Node 24 and newer), `using wb = formulon.Workbook.load(bytes)` does it at the end of the scope.

## Python

```python run
from datetime import datetime

from formulon import Workbook

# Write an input workbook first, so the example needs no existing file.
with Workbook.create_default() as source:
    source[0]["B4"] = 100_000
    source[0].set_formula("B6", "=B4*1.1")
    source.save("input.xlsx")

with Workbook.load("input.xlsx") as wb:
    wb.set_profile_id("win-365-en_US")
    wb.set_pinned_now(datetime(2026, 10, 9, 9, 30, 0))

    ws = wb["Sheet1"]
    ws["B4"] = 125_000

    print(ws["B6"])  # 137500.0

    wb.save("output.xlsx")
```

`Workbook.load` also accepts bytes or a binary stream, and `save` accepts a destination in the same forms; without a destination it returns the bytes. The extension of a path picks the format: `.xlsx` and `.xlsb` are accepted, and any other extension is refused unless `format=` is given.

## CLI

```sh
formulon recalc --profile win-365-en_US --now 2026-10-09T09:30:00 input.xlsx -o output.xlsx
formulon dump --profile win-365-en_US --now 2026-10-09T09:30:00 --view values --sheet Sheet1 --range B4:B6 output.xlsx
```

The CLI cannot change an input cell: `recalc` recalculates the file as stored and writes the result. Edit cells with the JavaScript or Python API first, as the `input.xlsx` written above shows, then hand the file to the CLI. `-o` needs an `.xlsx` or `.xlsb` extension; for another name, pass `--format xlsx|xlsb`.

The profile and the pinned clock are runtime state: neither is saved in the output file, so pass the profile to `Workbook.load` (`{ profileId }`, Python `profile_id=`) and pin the clock again after every load.

`setPinnedNow` (Python `set_pinned_now`) fixes what `NOW()`, `TODAY()` and relative date filters read, which keeps date-dependent results reproducible; it takes a `Date` (`datetime`) or civil fields, and passing `null` (Python `None`) releases the pin. Setting or clearing the pin marks every formula dirty: in Auto mode the next read uses it, and in Manual mode `recalc()` does.

`--profile` selects the Excel profile in the CLI; formula text stays in en-US unless `--local` is given.

## When a calculation happens

The calculation mode (`CalcMode`) is a setting saved in the file, and the default is `Auto`.

- **Auto.** A read (`getValue`, `getValues`, `evaluateFormula`, and the rest) and `save` compute the dirty cells first, so no `recalc()` call is needed between a write and a read. Loading a file marks its formulas dirty, so the first read or `save` recomputes them.
- **Manual.** A read returns the cached value, or `null` where there is none, and `save` computes dirty cells unless `setCalcOnSave(false)` is set.
- **`recalc()`.** Computes the dirty cells now, in either mode. Call it to choose when the work happens, or before a read in `Manual` mode. `wb.hasDirtyCells()` reports whether edits are waiting.

Volatile functions such as `NOW()` and `RAND()` re-evaluate when a cell they depend on changes or when `recalc()` runs, not on every read.

`wb.recalcFull()` computes every formula, dirty or not, which a file that opens with its stored values needs before its values are fresh.

To read the values stored in a file that loads dirty instead of recomputing them, call `wb.setCalcMode(CalcMode.Manual)` right after loading, and `wb.setCalcOnSave(false)` to save them unchanged; [Open, edit and save a workbook](/tasks/files#read-the-values-a-file-carries-without-recalculating) shows both.

A partial recalculation may leave formula caches outside its requested dependency closure unchanged.

Saving keeps the workbook structures Formulon models and passes through parts it does not model. What survives depends on the container and the feature; check [File format support](/compatibility/file-format-support) and the save diagnostics.

Saving the same unchanged in-memory workbook twice produces identical bytes because each saved archive entry uses a fixed timestamp; this does not mean the output bytes match the original input file.

## Handle errors

A host-side failure throws `FormulonError`. Its `code` is a `StatusCode` and its `context` holds `key=value` detail. Bytes that are not a ZIP archive fail in `Workbook.load` with `StatusCode.IoZipCorrupt`, and an unknown sheet name fails with `StatusCode.NotFound`. A formula that does not parse fails in `setFormula` (and in a string starting with `=` given to `setValue`) with a parser status from 1000 to 1014, and `parseError` locates it; [Evaluate a formula](/start/evaluate) shows the fields. A cell holding `#DIV/0!` is a value, not a failure.

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  wb.sheet('Missing')
} catch (e) {
  if (!(e instanceof formulon.FormulonError)) throw e
  console.log(e.code === formulon.StatusCode.NotFound) // true
} finally {
  wb.dispose()
}
```

```python run
import formulon

with formulon.Workbook.create_default() as wb:
    try:
        wb["Missing"]
    except formulon.NotFoundError as e:
        print(e.code.name)  # NOT_FOUND
```

An argument of the wrong type is a programming error and throws `TypeError` (and `RangeError` for a fractional or non-finite number in JavaScript, `ValueError` for an integer wider than the parameter in Python) before any engine work; a negative position is `IndexOutOfRange` and a negative row, column or count is `InvalidArgument`; so does an extra positional argument (`TypeError: <Class>.<method> takes at most N arguments`).

Python's `FormulonError` has the subclasses `InvalidArgumentError`, `NotFoundError`, `IndexOutOfRangeError`, `WorkbookClosedError` and, for a formula that does not parse, `FormulaSyntaxError`. Each also derives from a built-in (`ValueError`, `KeyError`, `IndexError`), so `except KeyError` catches a missing sheet too.

## Run the round trip here

The panel below runs the same sequence in the browser. Pick a workbook, or let it generate a sample; the bytes are parsed with `Workbook.load()`, recalculated, and saved back to `.xlsx` bytes you can download. The sheet under the panel reopens those saved bytes in an embedded `formulon-cell` grid, so the values on screen are what the engine computed, not the values cached in the original file.

<RecalcDemo />
