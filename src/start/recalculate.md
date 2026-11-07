---
title: Recalculate an Excel Workbook without Excel
description: Load .xlsx bytes, change input cells, recalculate formulas, and save the workbook from JavaScript, Python, or the CLI with no Excel installed.
---

# Recalculate an Excel Workbook without Excel

Load workbook bytes, change inputs, recalculate, and save new bytes. No desktop application is involved.

::: tip Test with a real workbook early
Single-formula tests prove the package loads. A representative workbook proves whether file structures, formulas, and locale assumptions fit your use case.
:::

<DiagramFlow
  :steps="[
    { label: 'Input bytes', note: 'An .xlsx read by the host', tone: 'alt' },
    { label: 'Workbook.load', note: 'Python: the same name' },
    { label: 'Change inputs', note: 'Sheet setNumber, setFormula' },
    { label: 'recalc()', note: 'Evaluates dependent formulas' },
    { label: 'save()', note: 'Writes current state, no recalculation' },
    { label: 'Output bytes', note: 'The host stores the file', tone: 'alt' }
  ]"
  label="Load workbook bytes, change inputs, recalculate, then save new bytes for the host to store"
  caption="Bytes in, bytes out: the host owns the files, and save() does not recalculate."
/>

## JavaScript / WASM

```ts
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

// Write an input workbook first, so the example needs no existing file.
const source = formulon.Workbook.createDefault()
try {
  const sheet = source.sheet(0)
  sheet.setNumber('B4', 100000)
  sheet.setFormula('B6', '=B4*1.1')
  source.recalc()
  await writeFile('input.xlsx', source.save())
} finally {
  source.dispose()
}

const xlsxBytes = new Uint8Array(await readFile('input.xlsx'))
const wb = formulon.Workbook.load(xlsxBytes)
try {
  wb.setExcelProfileId('win-365-en_US')
  wb.setPinnedNow({ year: 2026, month: 10, day: 9, hour: 9, minute: 30, second: 0 })

  const ws = wb.sheet('Sheet1')
  ws.setNumber('B4', 125000)
  wb.recalc()

  const forecast = formulon.toNative(ws.getValue('B6')) // holding =B4*1.1
  console.log(forecast) // 137500

  await writeFile('output.xlsx', wb.save())
} finally {
  wb.dispose()
}
```

`Workbook.load` takes a `Uint8Array` and `save` returns one, so in a browser the same calls work on the bytes of an uploaded file; only the file reads and writes change. `dispose()` releases the native workbook; where the runtime supports explicit resource management (Node 24 and newer), `using wb = formulon.Workbook.load(xlsxBytes)` does it at the end of the scope.

## Python

```python
from datetime import datetime

from formulon import Workbook

# Write an input workbook first, so the example needs no existing file.
with Workbook.create_default() as source:
    source[0].set_number("B4", 100_000)
    source[0].set_formula("B6", "=B4*1.1")
    source.recalc()
    source.save("input.xlsx")

with open("input.xlsx", "rb") as f:
    blob = f.read()

with Workbook.load(blob) as wb:
    wb.set_excel_profile_id("win-365-en_US")
    wb.set_pinned_now(datetime(2026, 10, 9, 9, 30, 0))

    ws = wb["Sheet1"]
    ws.set_number("B4", 125_000)
    wb.recalc()

    forecast = ws.get_value("B6")  # holding =B4*1.1
    print(forecast.to_python())  # 137500.0
    output = wb.save()

with open("output.xlsx", "wb") as f:
    f.write(output)
```

`Workbook.load` also accepts a path or a binary stream, and `save` accepts a destination in the same forms; the example passes bytes to keep the file handling visible. `wb.save("output.xlsb")` picks XLSB from the extension, and any other path writes XLSX.

## CLI

```sh
formulon recalc --profile win-365-en_US --now 2026-10-09T09:30:00 input.xlsx -o output.xlsx
formulon dump --profile win-365-en_US --now 2026-10-09T09:30:00 --values output.xlsx
```

The CLI cannot change an input cell: `recalc` recalculates the file as stored and writes the result. Edit cells with the JavaScript or Python API first, as the `input.xlsx` written above shows, then hand the file to the CLI.

The profile and the pinned clock are runtime state: neither is saved in the output file, so set both again after every load. `setPinnedNow` (Python `set_pinned_now`) fixes what `NOW()`, `TODAY()` and relative date filters read, which keeps date-dependent results reproducible; passing `null` (Python `None`) releases the pin. Neither setting recomputes cached values, so call `recalc()` after changing either.

## Recalculate before you save

The calculation mode (`CalcMode`) is a setting saved in the file. The engine recalculates only when `recalc()` is called; it does not calculate on its own, `Auto` included.

Call `recalc()` before saving when every formula cache in the workbook must be current. Saving writes the values currently held by the workbook; it does not run a recalculation itself. A partial recalculation may leave formula caches outside its requested dependency closure unchanged. Saving keeps the workbook structures Formulon models and passes through parts it does not model. What survives depends on the container and the feature; check [File format support](/compatibility/file-format-support) and the save diagnostics. Saving the same unchanged in-memory workbook twice produces identical bytes because each saved archive entry uses a fixed timestamp; this does not mean the output bytes match the original input file.

## Handle errors

A host-side failure throws `FormulonError`. Its `code` is a `StatusCode` and its `context` holds `key=value` detail. Bytes that are not a ZIP archive fail in `Workbook.load` with `StatusCode.IoZipCorrupt`, an unknown sheet name fails with `StatusCode.NotFound`, and a formula that does not parse fails in `setFormula` with `StatusCode.ParserUnexpectedToken`. A cell holding `#DIV/0!` is a value, not a failure.

::: code-group

```ts [JavaScript]
import { FormulonError, StatusCode } from '@libraz/formulon'

try {
  const ws = wb.sheet('Missing')
} catch (e) {
  if (e instanceof FormulonError && e.code === StatusCode.NotFound) {
    console.error(e.message, e.context) // no sheet is named "Missing" sheet_name=Missing
  } else {
    throw e
  }
}
```

```python [Python]
import formulon

try:
    ws = wb["Missing"]
except formulon.NotFoundError as e:
    print(e.code.name, e.message)  # NOT_FOUND no sheet is named 'Missing'
```

:::

An argument of the wrong type or range is a programming error and throws `TypeError` or `RangeError` in JavaScript (`TypeError` or `ValueError` in Python) before any engine work. Python's `FormulonError` has the subclasses `InvalidArgumentError`, `NotFoundError`, `IndexOutOfRangeError`, and `WorkbookClosedError`. Each also derives from a built-in (`ValueError`, `KeyError`, `IndexError`), so `except KeyError` catches a missing sheet too.

## Run the round trip here

The panel below runs the same sequence in the browser. Pick a workbook, or let it generate a sample; the bytes are parsed with `Workbook.load()`, recalculated, and saved back to `.xlsx` bytes you can download. The sheet under the panel reopens those saved bytes in an embedded `formulon-cell` grid, so the values on screen are what the engine computed, not the values cached in the original file.

<RecalcDemo />
