---
title: Recalculate .xlsx Files in Python
description: 'Recalculate Excel reports and models in Python scheduled jobs and notebooks: load a template, set inputs, recalc, validate, and save the .xlsx.'
---

# Recalculate .xlsx Files in Python

Use Python when spreadsheet recalculation is part of a scheduled job, notebook, or data pipeline. The same engine that runs in the browser runs here — only the host language changes.

::: tip Keep workbook IO at the edges
Load bytes at the start, mutate and recalculate explicitly, and write bytes at the end. Keeping unrelated data-loading code out of that block makes failures easier to attribute and the job easier to test.
:::

## Flow

<DiagramFlow
  :steps="[
    { label: 'Read template', note: 'Bytes from the file system' },
    { label: 'Workbook.load(bytes)', note: 'Used in a with block' },
    { label: 'Set inputs', note: 'ws.set_number / ws.set_formula' },
    { label: 'recalc()', note: 'Evaluates dependent formulas' },
    { label: 'Validate', note: 'ws.get_value on the checked cells' },
    { label: 'save() or raise', note: 'Pass: write bytes. Fail: log, raise' }
  ]"
  label="Batch job flow: read template bytes, Workbook.load, ws.set_number/ws.set_formula for inputs, recalc, ws.get_value to validate, then either save and write output on success or log and raise on failure"
  caption="The with block releases the engine handle on every path, including the one that raises."
/>

The `with` block around the `Workbook` releases the engine handle on exit, including when the failure branch raises.

## Example job

```python
import datetime
from pathlib import Path
from formulon import Workbook

def recalc_report(input_path: Path, output_path: Path, revenue: float) -> None:
    with Workbook.load(input_path.read_bytes()) as wb:
        wb.set_excel_profile_id("win-365-en_US")
        wb.set_pinned_now(datetime.datetime(2026, 10, 9, 9, 30, 0))
        wb[0].set_number("B4", revenue)  # B4 on Sheet1
        wb.recalc()
        output_path.write_bytes(wb.save())

recalc_report(Path("template.xlsx"), Path("report.xlsx"), 125_000.0)
```

The job sets the profile and the clock on every run because neither is saved in the file. Without them, locale-sensitive and date-dependent results can differ between runs. See [Locale profiles](/compatibility/locale-profiles).

## Mutating many cells

```python
import datetime
from formulon import Workbook, ValueKind

INPUTS = [
    ("Sheet1", "B4", 125_000.0),   # revenue
    ("Sheet1", "B5",  80_000.0),   # COGS
    ("Sheet1", "B6",  12_000.0),   # marketing
]

with Workbook.load(template_bytes) as wb:
    wb.set_excel_profile_id("win-365-en_US")
    wb.set_pinned_now(datetime.datetime(2026, 10, 9, 9, 30, 0))
    for sheet, cell, value in INPUTS:
        wb[sheet].set_number(cell, value)
    wb.recalc()

    margin = wb[0].get_value("B9")  # gross margin
    if margin.kind is ValueKind.NUMBER and margin.number < 0:
        raise RuntimeError(f"Negative margin: {margin.number}")

    output_path.write_bytes(wb.save())
```

`set_number` / `set_text` / `set_formula` are the canonical mutators on a `Sheet` (`wb[0]` by index, `wb["Sheet1"]` by name); a cell is an A1 string or a zero-based `(row, col)` pair. For a block, `ws.set_values("B4", [[125_000.0], [80_000.0], [12_000.0]])` writes the three inputs at once. See [Workbook operations](/workbook/operations).

## Validation pattern

Keep a small set of fixture workbooks in your repository:

```sh
python jobs/recalc_reports.py
formulon dump --profile win-365-en_US --now 2026-10-09T09:30:00 --values report.xlsx > report.values.txt
git diff --exit-code report.values.txt
```

Running the job and then snapshotting its output with `dump --values` catches changes in both the job code and the workbook.

::: warning Volatile inputs need handling
`NOW`, `TODAY`, `RAND`, and `RANDBETWEEN` are volatile. External-service functions such as `WEBSERVICE`, CUBE functions, and `STOCKHISTORY` do not perform network I/O; they return a fixed unavailable Excel error. For golden snapshots, replace volatile inputs with fixed values or move them out of the snapshotted range, and record or exclude unavailable-service cells according to [formula coverage](/compatibility/formula-coverage).
:::

## Error handling

```python
from formulon import Workbook, FormulonError, ValueKind

try:
    with Workbook.load(blob) as wb:
        wb.recalc()
        value = wb[0].get_value("A1")
        if value.kind is ValueKind.ERROR:
            # Cell-level Excel error — surface as data, not as exception
            log.warning("cell error: %s", value.error_code.display_name)
except FormulonError as e:
    # Host failure — unreadable workbook bytes or another engine status error
    log.error("formulon host failure: %s", e)
    raise
```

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
