---
title: Recalculate .xlsx Files in Python
description: 'Recalculate Excel reports and models in Python scheduled jobs and notebooks: load a template, set inputs, read results, validate, and save the .xlsx.'
---

# Recalculate .xlsx Files in Python

Use Python when spreadsheet recalculation is part of a scheduled job, notebook, or data pipeline. The same engine that runs in the browser runs here — only the host language changes.

::: tip Keep workbook IO at the edges
Load the workbook at the start, set inputs, read and validate the results, and write the file at the end. Keeping unrelated data-loading code out of that block makes failures easier to attribute and the job easier to test.
:::

## Flow

<DiagramFlow
  :steps="[
    { label: 'Load the template', note: 'Workbook.load(path or bytes), in a with block' },
    { label: 'Pin profile and clock', note: 'set_profile_id / set_pinned_now' },
    { label: 'Set inputs', note: 'ws[B4] = 125000.0, or set_values' },
    { label: 'Read results', note: 'ws[B9] recalculates first (Auto mode)' },
    { label: 'Validate', note: 'Check numbers and ExcelError values' },
    { label: 'save() or raise', note: 'Pass: write the file. Fail: log, raise' }
  ]"
  label="Batch job flow: load the template, pin the profile and the clock, set inputs, read results (which recalculates), validate, then either save the output or log and raise"
  caption="The with block releases the engine handle on every path, including the one that raises."
/>

The `with` block around the `Workbook` releases the engine handle on exit, including when the failure branch raises.

## Example job

```python run
import datetime
from pathlib import Path
from formulon import Workbook

def report(input_path: Path, output_path: Path, a1: float) -> float:
    with Workbook.load(input_path) as wb:
        wb.set_profile_id("win-365-en_US")
        wb.set_pinned_now(datetime.datetime(2026, 10, 9, 9, 30, 0))
        ws = wb[0]
        # A1 is an input; C1 holds =A1+B1.
        ws["A1"] = a1
        total = ws["C1"]
        wb.save(output_path)
    return total

print(report(Path("input.xlsx"), Path("report.xlsx"), 125_000.0))  # 125020.0
```

The job sets the profile and the clock on every run because neither is saved in the file. Without them, locale-sensitive and date-dependent results can differ between runs. See [Locale profiles](/compatibility/locale-profiles).

`ws["C1"]` returns a plain `float` (every Excel number is a double), and the workbook is in the default Auto calculation mode, so the read computes whatever the write left dirty. No `recalc()` call is needed before it. `wb.recalc()` remains the verb for "compute dirty cells now", for example under `CalcMode.MANUAL` after a batch of edits. `save(path)` takes the container from the extension (`.xlsx` or `.xlsb`) and refuses any other extension unless `format=` is given, so `wb.save("report.dat")` raises `ValueError` and `wb.save("report.dat", format=WorkbookFormat.XLSX)` writes an `.xlsx`.

## Mutating many cells

```python run
from formulon import ExcelError, Workbook

INPUTS = [
    ("Sheet1", "A1", 125_000.0),
    ("Sheet1", "B1", 80_000.0),
]

with Workbook.load("input.xlsx") as wb:
    for sheet, cell, value in INPUTS:
        wb[sheet][cell] = value

    total = wb[0]["C1"]
    if isinstance(total, ExcelError) or total < 0:
        raise RuntimeError(f"Unexpected total: {total}")

    wb.save("report.xlsx")
    print(total)  # 205000.0
```

`ws["A1"] = value` writes a native value, and `wb[0]` / `wb["Sheet1"]` pick the sheet by index or name. For a block, `ws["A1:B1"] = [[125_000.0, 80_000.0]]` or `ws.set_values("A1", [[125_000.0, 80_000.0]])` writes several inputs at once, and `ws["A1:B1"]` reads a block back as a list of rows. A string that starts with `=` is entered as a formula; text that comes from outside the job goes through `ws.set_text(cell, text)`, which always stores text. See [Sheets, cells and structure](/workbook/operations).

## Validation pattern

Keep a small set of fixture workbooks in your repository:

```sh
python jobs/recalc_reports.py
formulon dump --profile win-365-en_US --now 2026-10-09T09:30:00 --view values report.xlsx > report.values.txt
git diff --exit-code report.values.txt
```

Running the job and then snapshotting its output with `dump --view values` catches changes in both the job code and the workbook.

::: warning Volatile inputs need handling
`NOW`, `TODAY`, `RAND`, and `RANDBETWEEN` are volatile. External-service functions such as `WEBSERVICE`, CUBE functions, and `STOCKHISTORY` do not perform network I/O; they return a fixed unavailable Excel error. For golden snapshots, replace volatile inputs with fixed values or move them out of the snapshotted range, and record or exclude unavailable-service cells according to [formula coverage](/compatibility/formula-coverage).
:::

## Error handling

```python run
from formulon import ExcelError, FormulaSyntaxError, FormulonError, Workbook

with Workbook.load("input.xlsx") as wb:
    ws = wb[0]
    try:
        ws["D1"] = "=SUM(A1:"
    except FormulaSyntaxError as e:
        # Host failure with a position: the formula text did not parse.
        print(e.parse_error.line, e.parse_error.column)  # 1 9
    except FormulonError:
        # Any other host failure, such as unreadable workbook bytes.
        raise

    ws["D2"] = "=1/0"
    value = ws["D2"]
    # A cell-level Excel error is data, not an exception.
    print(isinstance(value, ExcelError), value)  # True #DIV/0!
```

A formula that does not parse raises `FormulaSyntaxError`, which is both a `FormulonError` and an `InvalidArgumentError`; `parse_error` (`code`, `start`, `end`, `line`, `column`) locates the problem in the text you passed. `#NAME?` is reserved for a well-formed formula that names something unknown.

## Fit check

| Workflow | Recommended runtime |
| --- | --- |
| Cron-driven nightly reports | Python |
| Jupyter / Colab notebooks | Python |
| Browser-local recalculation | WASM |
| Node service with large workbook throughput | Native Node |
| Shell-driven CI snapshots | CLI |

## Read next

- [Python API](/api/python) — top-level surface.
- [Workbook lifecycle](/workbook/lifecycle) — engine flow behind the script.
- [CI workbook regression](/scenarios/ci-regression) — pairing Python with snapshots.
- [openpyxl returns None for formula cells](/scenarios/openpyxl-formula-values) — filling the cached values openpyxl reads.
