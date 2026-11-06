---
title: openpyxl Returns None for Formula Cells
description: 'Why openpyxl reads None for formula cells in a workbook it wrote, and how to recalculate the .xlsx with Formulon in Python so the values are there.'
---

# openpyxl Returns None for Formula Cells

openpyxl does not calculate formulas. With `data_only=True` it reads the value cached in the file, and only a program that calculates writes that cache. A workbook saved by openpyxl therefore has formulas but no cached values, and every formula cell reads back as `None`.

Recalculating the file with Formulon fills in the cache. Formulas stay in place, and openpyxl reads the values afterwards. Excel does not have to be installed.

## Recalculate, then read

```sh
pip install formulon openpyxl
```

```python
from pathlib import Path
from formulon import Workbook
from openpyxl import load_workbook

path = Path("report.xlsx")  # written by openpyxl; A3 holds =SUM(A1:A2)

with Workbook.load(path.read_bytes()) as book:
    book.set_excel_profile_id("win-365-en_US")
    book.recalc()
    path.write_bytes(book.save())

sheet = load_workbook(path, data_only=True).active
print(sheet["A3"].value)  # 200
```

`load_workbook(path)` without `data_only` still returns the formula `=SUM(A1:A2)`, so the file can go back into the same openpyxl pipeline.

## Things to know

- **Recalculate last.** Formulon writes the values it holds when `save()` runs. If openpyxl edits and saves the file after that, the cache is gone again.
- **Pick a profile.** Text formats, decimal separators and some text functions depend on the Excel locale. The profile is not saved in the file, so set it after every load. See [Locale profiles](/compatibility/locale-profiles).
- **Pin the clock for dates.** `NOW()` and `TODAY()` read the current time. Call `set_pinned_now(datetime.datetime(...))` before `recalc()` when the output must be reproducible.
- **Check what your workbook uses.** Function coverage and the parts of `.xlsx` that survive a save are listed in [Formula coverage](/compatibility/formula-coverage) and [File format support](/compatibility/file-format-support).

## Related

- [Recalculate .xlsx files in Python](/scenarios/python-batch): setting inputs and validating results in a batch job.
- [Python API](/api/python): every `Workbook` and `Sheet` method.
