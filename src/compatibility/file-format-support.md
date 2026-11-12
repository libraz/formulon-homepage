---
description: 'Check which .xlsx and .xlsb features Formulon can read, write and preserve in a round-trip, plus load limits and what affects recalculation.'
---

# File Format Support

## Summary

::: info Read, write, and preserve are separate concepts
Read means Formulon can parse the structure. Write means it can emit it. Preserve means it can carry it through a round-trip. Only evaluated features affect calculation.
:::

| Area | Status |
| --- | --- |
| `.xlsx` read | Implemented for workbook, sheets, cells, styles, shared strings, relationships, tables, names, comments, threaded comments and people, hyperlinks, merges, typed AutoFilters, validations, conditional formatting, pivot structures, drawing objects, pictures, shapes, sparkline groups, table slicers, protected ranges, What-If data tables, and custom table styles |
| `.xlsx` write | Writes the modeled workbook features listed above, including typed AutoFilter, picture, shape and chart edits, and preserves package parts where supported; verify business-critical structures in the emitted package |
| Data-validation evaluation | `ws.validateValue()` checks an explicit proposed value and `ws.getInvalidCells()` checks stored cell values; neither mutates cells or enforces later edits |
| `.xlsb` read/write | Models/emits styles (including gradient fills and dxf font effects), row/column layout, merges, `date1904`, calculation settings, workbook properties, every workbook window and its sheet views, frozen and split panes, dynamic-array metadata, supported tokenized formulas, conditional formatting (including custom icon sets), data validation, tables with calculated columns, totals and structured references, sparkline groups, What-If data tables, protected ranges, and sheet/workbook protection metadata. AutoFilters loaded from XLSB remain opaque worksheet tails; typed edits are deferred and reported. Pictures, charts, and shapes are written as a sheet drawing. Classic notes and threaded comments are omitted on XLSB save and reported; see the [XLSB boundaries](/workbook/file-formats#xlsb). |
| `.xlsm` macro bytes | Preserve, never execute |
| Legacy `.xls` | Out of scope |
| Password-protected packages | Not decrypted. An encrypted workbook and a legacy `.xls` are both OLE compound files, and loading either fails with `StatusCode.IoZipEncrypted`; decrypt or convert to `.xlsx` first |
| Chart structure and data | XLSX: typed reading, creation, editing, and series-data resolution. Charts loaded from XLSB are editable under the same limits. Saving refreshes chart series caches from the values currently held by the workbook; references follow row, column, and sheet edits. |
| Engine chart/drawing rendering | Out of scope. XLSX picture bytes and anchors can be probed, read, inserted, and removed; drawing objects and shapes can be listed, and shapes can be inserted, updated, and removed, but the calculation engine does not render charts, shapes, or groups. The browser UI in [formulon-cell](/cell/) renders supported charts. |
| Pivot cache refresh | From a worksheet range, defined name or table in the workbook: supported (`cache.refresh()`). From external data connections: out of scope; supported cached structures can be preserved and projected |

<DiagramLayers
  label="Support by file format: .xlsx and .xlsb are modeled, .xlsm macro bytes are preserved but never executed, and legacy .xls is out of scope."
  caption="Formulon preserves .xlsm macro bytes but never runs them, and legacy .xls is out of scope."
  :layers="[
  { title: 'Support by format', nodes: [
    { label: '.xlsx', note: 'Modeled + preserved parts' },
    { label: '.xlsb', note: 'Notes omitted' },
    { label: '.xlsm', note: 'Macro bytes kept, not run' },
    { label: '.xls', note: 'Out of scope' }
  ] }
]" />

`formulon recalc` picks the output container from the `-o` extension, which must be `.xlsx` or `.xlsb`; any other name needs `--format xlsx|xlsb` and otherwise exits 64. Bindings pick it from the explicit `WorkbookFormat` passed to `save(format)` (Python: `save(format=...)`), which defaults to XLSX; Python `save(path)` picks the format from a `.xlsx` or `.xlsb` extension and refuses any other extension unless `format=` is given; in JavaScript, `save('xlsb')` writes XLSB. Readers inspect package contents, so a file name does not select the input format.

## Load limits

Loading caps how much a package may expand, so a crafted file fails with a thrown `FormulonError` instead of exhausting memory. Every ceiling the engine sets itself fails with `StatusCode.SecurityResourceLimit`, and the error's context names the limit and both numbers; only the compression-ratio check keeps `StatusCode.IoZipBomb`. Python spells the codes in upper snake case (`StatusCode.SECURITY_RESOURCE_LIMIT`) and raises `SecurityError` for the first and `InvalidFileError` for the second.

| Limit | Value | `code` when exceeded |
| --- | --- | --- |
| One package part, uncompressed | 100 MiB | `StatusCode.SecurityResourceLimit` |
| Compression ratio of one package part | 1024 to 1 | `StatusCode.IoZipBomb` |
| Parts in one package | 2,048 | `StatusCode.SecurityResourceLimit` |
| All parts read during one load, uncompressed | 256 MiB | `StatusCode.SecurityResourceLimit` |
| Load budget of one worksheet, `.xlsx` and `.xlsb` alike | 256 MiB, charged 90 bytes per stored cell (about 2.98 million cells), 112 bytes per row and 16 bytes per run of formatted blanks | `StatusCode.SecurityResourceLimit` |
| Record slots in one pivot cache (records times cache fields) | 33,554,432 (2^25) | `StatusCode.SecurityResourceLimit` |

## Preservation rule

For XLSX, Formulon semantically owns the typed AutoFilter, picture, and chart operations described above. [Charts](/workbook/charts) support typed reading, creation, editing, and series-data resolution in XLSX; charts loaded from XLSB are editable the same way. Shapes and groups are listed and editable as records; rendering belongs to another tool. For XLSB, an AutoFilter read from the package stays opaque and typed edits are deferred. Classic notes and threaded comments are omitted on XLSB save, and a drawing that also holds slicer frames, SmartArt, or other non-chart graphic frames is not linked and counts once per sheet. Page setup, margins, print options, header/footer, and manual breaks of a workbook that did not come from XLSB are also deferred, as are table slicers from an `.xlsx` source, security descriptors of protected ranges, `workbookPr` `dateCompatibility` and `allowRefreshQuery`, custom table and PivotTable styles, sparkline groups whose references cannot be encoded, and PivotTables from an `.xlsx` source; see [File formats](/workbook/file-formats#xlsb). `wb.saveWithDiagnostics()` / `wb.save_with_diagnostics()` expose these deferred features through `deferredFeatureCount` / `deferred_feature_count`. Table slicers loaded from an `.xlsb` file survive an `.xlsb` resave. Other features that Formulon does not semantically own are preserved as package structure where practical, so another tool can continue to own authoring or rendering.

## Calculation rule

Only features represented in the calculation engine affect recalculation. `ws.evaluateAutoFilter()` and `ws.validateValue()` are explicit checks; `ws.applyAutoFilter()` changes row visibility and marks dependent `SUBTOTAL` / `AGGREGATE` formulas dirty, so call `recalc()` before reading updated values, while `validateValue()` never stores its proposed value. Preserved structures are not automatically interpreted.

See [Filters and validation](/workbook/filters-validation), [Comments and images](/workbook/comments-images), and [Presentation and geometry](/workbook/presentation) for the API boundaries behind this matrix.
