---
title: Excel Calculation Engine for Python
description: Install the formulon package to recalculate and edit Excel workbooks from Python scripts, notebooks, and pipelines without launching Excel.
---

# Excel Calculation Engine for Python

The `formulon` package recalculates and edits Excel workbooks from scripts, notebooks, tests, and data pipelines without launching Excel.

## Install and first call

```sh
python -m pip install formulon=={{ DOCS_VERSION }}
```

```python run
import formulon
from formulon import Workbook

print(formulon.evaluate_formula("=SUM(1,2,3)"))  # 6.0

with Workbook.create_default() as wb:
    # wb.sheet(0) and wb["Sheet1"] return the same Sheet handle.
    ws = wb.sheet(0)
    ws["A2"] = 21
    ws["A1"] = "=A2*2"
    print(ws["A1"])  # 42.0
```

Reads return native Python values: `None` for a blank cell, `float` for a number (every Excel number is a double, so `6.0` and not `6`), `bool`, `str`, and an `ExcelError` for an Excel error. A string that starts with `=` assigned through `ws[...]`, `set_value` or `set_values` is entered as a formula; `ws.set_text(cell, text)` always stores text, which is the call for text that comes from outside.

Cell operations live on the `Sheet` handle that `wb.sheet(key)` (or `wb[key]`) returns, and a cell is a zero-based `(row, col)` pair or one A1 string.

The `with` block releases the workbook on exit, including when an exception is raised; call `close()` yourself where a context manager does not fit.

In the default Auto calculation mode a read computes whatever an earlier write left dirty, so no `recalc()` call sits between the write and the read above. `wb.recalc()` is still the call for "compute now".

::: tip Best fit
Use Python when the spreadsheet is part of a batch job or analysis workflow. Use WASM when the workbook should stay in the browser.
:::

## Packaging

The PyPI package is one `py3-none-any` wheel for Python 3.10 and later. It contains `formulon_capi.wasm`, the [C ABI](/api/c) compiled to WebAssembly, and a pure-Python wrapper. `pip` also installs `wasmtime`, which supplies the platform-specific runtime. There is no Cython, pybind11, or NumPy dependency.

::: info Glossary: wasmtime
A standalone WebAssembly runtime maintained by the Bytecode Alliance. `formulon` loads its module through `wasmtime` at import time, so the one wheel works on every platform that has a `wasmtime` wheel.
:::

## Batch recalculation pattern

```python run
from formulon import Workbook

with open("input.xlsx", "rb") as f:
    blob = f.read()

with Workbook.load(blob) as wb:
    ws = wb.sheet(0)
    ws["A1"] = 125_000.0
    output = wb.save()

with open("output.xlsx", "wb") as f:
    f.write(output)
```

This is the canonical pattern: `load → mutate → read → save`, where a read or a save recalculates dirty cells first.

`Workbook.load` and `save` also accept a path or a binary stream. `save(path)` takes the container from the extension: `.xlsx` and `.xlsb` (any case) write that format, and any other extension raises `ValueError` unless `format=WorkbookFormat.XLSX` or `WorkbookFormat.XLSB` is passed.

`save()` with no destination, or to a stream, writes XLSX unless `format` says otherwise. See [Python batch recalculation](/scenarios/python-batch) for a fuller example.

## Differences from the other runtimes

- `recalc()` is serial. Python has no `recalc_parallel()`; use `@libraz/formulon/threads`, Native Node, or the CLI's `--threads` when the parallel scheduler is required. Several Python threads do not add parallelism either; see [Threads and memory](#threads-and-memory).
- `evaluate_formula()` evaluates against a fresh workbook; `Sheet.evaluate_formula()` and `Sheet.evaluate_formula_array()` evaluate read-only against a loaded one. A 1x1 result is the scalar and anything else a list of rows; `evaluate_formula_array()` is always a list of rows.
- Worksheet parsing has the same memory ceiling as the npm WASM build; see [Memory limits](/runtimes/wasm#memory-limits).
- `wb.get_profile_id()` and `wb.set_profile_id(id)` read and select the Excel profile; a new workbook uses `win-365-en_US`.

[Method differences](/api/surfaces#method-differences) lists the remaining per-binding gaps.

## Threads and memory {#threads-and-memory}

The wheel runs the engine as WebAssembly inside the Python process, which fixes the following:

- One WebAssembly instance serves the whole process, and calls into it are serialized. Threads do not run workbook code in parallel, and a long call blocks every other thread that calls Formulon.
- Memory the instance has grown is not given back while the process lives. A job that loads one very large workbook keeps the high-water mark until the process exits.
- The instance has a 32-bit address space, the same ceiling as the npm WASM build.
- A trap in the instance makes every open workbook unusable. Start a new process to continue.
- For parallel work, use `multiprocessing` and give each process its own workbooks. A worker pool that recycles its processes also returns the memory.

## Errors

A host-side failure such as invalid bytes or an out-of-range sheet raises `FormulonError`. An Excel cell error is a value: a read returns an `ExcelError` (`str(value)` is `#DIV/0!`), and `get_typed_value()` returns the tagged `Value`.

Formula text that does not parse raises `FormulaSyntaxError`, a `FormulonError` and an `InvalidArgumentError`, with `parse_error` (`code`, `start`, `end`, `line`, `column`) locating the problem; `#NAME?` is only for a well-formed formula that names something unknown.

The exception carries `code` (a `StatusCode`), `message`, and `context`, and has the subclasses `InvalidArgumentError`, `NotFoundError`, `IndexOutOfRangeError`, and `WorkbookClosedError`. [Python API](/api/python#error-handling) lists the exception attributes.

## Read next

- [Python API](/api/python) — top-level surface and method list.
- [Workbook lifecycle](/workbook/lifecycle) — the same flow in engine terms.
- [Python batch recalculation](/scenarios/python-batch) — end-to-end pipeline.
- [openpyxl returns None for formula cells](/scenarios/openpyxl-formula-values) — recalculating a workbook openpyxl wrote.
