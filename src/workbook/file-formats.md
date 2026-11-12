---
description: Which Excel file formats Formulon reads and writes (.xlsx, .xlsm, .xltx, .xlsb), what is preserved on save, what is evaluated, and what is out of scope.
---

# File Formats

Formulon focuses on modern Office Open XML and binary spreadsheet formats. The same calculation core sits behind every reader and writer, so the format layer is responsible for shape preservation and feature mapping rather than calculation behavior.

::: info Glossary: OOXML
Office Open XML — the ISO/IEC 29500 family of zipped XML formats Microsoft Office uses, including `.xlsx`, `.xlsm`, and `.xltx`. Each `.xlsx` is a ZIP container whose parts (workbook, sheets, styles, shared strings, relationships, …) describe the document.
:::

::: info Glossary: passthrough part
A workbook part that Formulon parses just enough to preserve on save without claiming semantic ownership. The bytes survive a recalculation round-trip even when the engine does not evaluate the feature.
:::

## XLSX

The OOXML reader/writer handles:

- workbook parts and relationships,
- worksheets and their cells, formulas, and cached values,
- styles, number formats, fonts, fills, borders, themes,
- shared strings,
- tables and defined names,
- comments and threaded comments,
- typed sheet and table AutoFilters,
- hyperlinks,
- merges,
- data validations,
- conditional formatting,
- pivot tables and pivot caches,
- drawing objects and raster pictures,
- external links,
- phonetic (furigana) annotations, including per-run UTF-16 spans and their `phoneticPr` rendering properties,
- protection metadata,
- sheet views, freeze panes, hidden tabs,
- per-row / per-column overrides.

Print settings have typed setters (see [Workbook operations](/workbook/operations#author-worksheet-print-settings)), with raw XML setters on `ws.ooxml` for fields the model does not cover; a malformed fragment is rejected before it is stored. External references entered in formulas create or reuse an external-link record, and both writers keep the link table and the formula through a save and reload. The values still come only from the cache in the file. Typed AutoFilters, data-validation checks, and picture editing are covered in [Filters and validation](/workbook/filters-validation) and [Comments and images](/workbook/comments-images).

Phonetic runs and rendering properties round-trip through XLSX and XLSB. The per-cell Show Phonetic flag is read and written with `ws.getCellShowPhonetic(row, col)` / `ws.setCellShowPhonetic(row, col, show)` (`get_cell_show_phonetic` / `set_cell_show_phonetic` in Python). It lives on constants and blanks only: Excel does not keep it on formula cells, so a formula cell's flag is neither saved nor read from a file. Font theme `scheme` values also round-trip, so a theme-linked Normal font remains linked after save.

Attributes and children the model does not interpret on comments, conditional formats, styles, pivot caches and tables are kept across a resave. Sizes read from a file are bounded on load, recalculation and save; a pivot cache above 2^25 record slots fails the load with `StatusCode.SecurityResourceLimit` (see [Load limits](/compatibility/file-format-support#load-limits)). Every saved worksheet carries `<sheetViews>`, a default view as `<sheetView workbookViewId="0"/>`, as Excel writes it; Mac Excel opens a worksheet without that element with every custom row height scaled by 4/3. A sheet name that begins or ends with an apostrophe makes the file fail to load with `StatusCode.IoSheetCorrupt`, since Excel refuses such a name too.

`wb.ooxml.getNumberFormat(numFmtId)` (`wb.ooxml.get_number_format` in Python) also resolves built-in ids that have no ECMA-376 format code, such as the East Asian date ids 31 and 55–58, the Thai-digit ids 59–81 and the currency ids 5–8. It returns the code the workbook's Excel profile renders them with, so a cell saved by a Japanese, Chinese or Korean desktop spreadsheet reports its date format. Ids with an ECMA-376 code return that code.

::: tip Caching behavior
On load, formula cells keep both the formula text and the cached value found in the file, and the formulas are marked dirty. In the default Auto calc mode the first read or save replaces the cached values with the engine's computed values, so the file written contains coherent formula / value pairs. To read the cached values as the file stores them, set `CalcMode.Manual` right after the load (see [Recalculation](/workbook/recalculation#reading-the-values-stored-in-a-file)).
:::

### Formatted blank cells

A blank cell that carries only a format is held as a run of columns in its row. A save writes such cells in the form the desktop application saves:

- a blank whose format equals the row or column format it would inherit is not written;
- an explicit default format (cell format 0) is written as a bare `<c r="A1"/>`, and only where it overrides a row or column format;
- a row whose default-format blanks cover every styled column, three or more, is written as a row format of XF 0 with no cells, and a row format of XF 0 is written without `s`;
- `<dimension>` spans the written rows (row 1 when there are none) by the written cell columns plus the styled columns (column A when there are none), and `.xlsb` writes its dimension record for every sheet, an empty one included.

Loading reads the same forms back: a bare `<c r="A1"/>` under a row or column format is an explicit default format, and a `<c s="0"/>` with no row or column format under it is not a cell.

::: info Saving does not change the open workbook
The writer drops and folds blanks in the file only. Until the file is reloaded, `getRowXfIndex` reports no format for a row saved as a row format, `getCellXfIndex` and `listCellXfIndices` still report the blanks that were not written, and `getEffectiveStyle` names the cell as the source. Display, `getUsedRange`, pagination and the saved file are unaffected.
:::

### Hyperlinks in a saved file

A save writes a local hyperlink target relative to the folder of `wb.getLocation()` when the two share at least one folder, compared case-sensitively. With the location's folder at `/Users/me/Reports/2026`, the target `/Users/me/Documents/f.xlsx` is written `../../Documents/f.xlsx`, and that relative text is also the saved `display` (followed by ` - <location>` when there is one) unless the link has its own. In the relative form a `%` is written `%25`. Other local targets stay absolute, and a space in an external target is written `%20`. The model keeps the absolute target.

The folder of `getLocation` is written as the file's absolute folder path in `.xlsx` and `.xlsb`, and left out when there is none. The folder path in a loaded file is not kept and does not set the location.

## XLSB

XLSB shares the workbook model with XLSX, but its writer does not emit everything the model holds. Save with diagnostics to see what was left out:

::: code-group

```js run [JavaScript]
import createFormulon, { WorkbookFormat } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', 42)
ws.setComment(0, 0, { text: 'Checked' }) // a note: the XLSB writer leaves it out

const out = wb.saveWithDiagnostics(WorkbookFormat.Xlsb)
console.log(out.deferredFeatureCount, out.downgradedFormulaCount) // 1 0
```

```python run [Python]
from formulon import Comment, Workbook, WorkbookFormat

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 42
    ws.set_comment(0, 0, Comment("Checked"))  # a note: the XLSB writer leaves it out

    out = wb.save_with_diagnostics(format=WorkbookFormat.XLSB)
    print(out.deferred_feature_count, out.downgraded_formula_count)  # 1 0
```

:::

`deferredFeatureCount` counts features the XLSB writer did not emit, such as a note or a typed AutoFilter edit. `downgradedFormulaCount` counts formulas written as cached literals because they have no XLSB token encoding. Unmodeled worksheet tails loaded from XLSB, such as AutoFilter records, print setup, breaks, and table references, and any drawing the reader cannot lift into the model, are kept verbatim with their relationships. An AutoFilter loaded from XLSB therefore stays opaque and is not visible to the typed API. XLSB pivot parts are decoded and evaluated when their record encoding is supported; unmeasured encodings are skipped rather than guessed. The table lists the current behavior feature by feature.

| XLSB feature | Current behavior |
| --- | --- |
| Styles (`BrtFmt` / `BrtXF`) and differential formats (`BrtDXF`) | modeled and emitted; loading decodes `BrtDXF`, so conditional-format rules keep a resolvable `dxfIndex` and converting `.xlsb` to `.xlsx` keeps their formatting. An unedited styles table is written byte for byte, and after a style edit such as `addDxf()` the styles part is regenerated from the model |
| Row/column layout, merges | modeled and emitted |
| Workbook properties (`BrtWbProp`, including `date1904`) and calculation settings (`BrtCalcProp`) | modeled and emitted, so manual calculation and iteration survive a save; `workbookPr dateCompatibility` / `allowRefreshQuery` are not written and are reported |
| Sheet views, zoom, frozen and split panes, selections | modeled and emitted: panes as `BrtPane` with the column split first, one `BrtSel` selection per pane, every workbook window (`BrtBookView`) and the sheet views of extra windows |
| Gradient fills, dxf font outline / shadow / condense / extend | modeled and emitted (`BrtFill`, `BrtDXF`) |
| Dynamic-array metadata and supported tokenized formulas | modeled and emitted |
| Pivot cache and PivotTable parts | evaluated when the record encoding is supported; unmeasured encodings are skipped. Pivot filters and style info are read. Pivot tables from an XLSX source are not written and are reported |
| Conditional formatting | modeled and emitted; supported predicates are evaluated and visual payloads, including x14 data bars and custom icon sets (`BrtCFIcon`), are retained. The legacy copy Excel adds beside an x14 rule loads as one rule |
| Data validation | modeled and emitted; explicit proposed-value and stored-cell checks are available, without automatic mutation or enforcement |
| Sheet/workbook protection | modeled and emitted as metadata, including `lockWindows`, `lockRevision` and the revisions password (`BrtBookProtection`, `BrtBookProtectionIso`) and protected ranges (`BrtRangeProtection`); the engine does not enforce cell locks. A protected range's security descriptor is not written and is reported |
| AutoFilter | XLSB-loaded definitions remain opaque and are not visible to the typed API; typed edits are deferred and reported |
| Hyperlinks | modeled and emitted from the workbook model |
| Print settings/breaks, drawing/table references, and relationships | preserved verbatim when unmodeled; modeled edits are deferred and reported; compatible retained tails may pass through |
| Classic notes / threaded comments | omitted and reported by `deferredFeatureCount` |
| OOXML drawings: pictures, charts, and shapes | written with a sheet relationship and a drawing record; a drawing that also holds slicer frames, SmartArt, or other non-chart graphic frames is not linked and is reported once per sheet. A drawing loaded from XLSB is editable like an XLSX drawing; one the reader cannot lift is retained verbatim and passes through |
| Modeled page setup, margins, print options, header/footer, manual breaks | changes are not emitted and are reported; compatible retained XLSB tails may pass through |
| Tables and structured references | modeled and emitted (`BrtBeginList` with style, flags, totals, calculated columns, AutoFilter and sort state; `PtgList`); a table setting the records cannot hold is reported |
| What-If data tables | emitted as `BrtTable` ahead of the anchor cell's value record, with the always-calculate flag |
| Sparkline groups | read, listed and edited the same way as from XLSX, and written; a group whose references cannot be encoded is not written and is reported |
| Table slicers | kept across an XLSB resave; those from an XLSX source are not written and are reported |
| Custom table and PivotTable styles | not written; reported |
| Unrepresentable sheet defaults | reported when omitted |
| Unsupported formulas | may downgrade to cached literals; downgrade count is reported |

A nonzero `deferredFeatureCount` after a save means the XLSB differs from the model. Both containers keep the source file's sheet ids instead of renumbering them by position.

Print area and print titles are defined names and are emitted to XLSB; they are separate from the deferred page/print fields above. Do not infer comment or pivot preservation from the tail-preservation rule. Keep a source workbook and verify the emitted package when those features matter.

Saving is explicit about container format: `wb.save(format)` takes a `WorkbookFormat` to choose XLSB over XLSX (XLSX when omitted; Python `save(format=...)`). Python `save(path)` without `format` picks XLSX for `.xlsx` and XLSB for `.xlsb` (any case); any other extension is refused with `ValueError` unless `format=` is given, and a `format` that contradicts a `.xlsx` or `.xlsb` extension raises `InvalidArgumentError`. `wb.saveWithDiagnostics(format)` / `save_with_diagnostics(format=...)` use the same selector and expose partial loss counters, while `wb.getDiagnostics()` / `get_diagnostics()` expose counters captured during load. The CLI's `-o` follows the same rule, with `--format xlsx|xlsb` for another name; without it, any other extension exits with status 64. Loading, in contrast, is content-sniffed: `Workbook.load()` opens both formats as ZIP packages and inspect their workbook parts and content types, normally `xl/workbook.xml` for XLSX and `xl/workbook.bin` for XLSB. The file name is not used for detection.

The panel below writes one workbook into both containers and hands each result straight back to `Workbook.load()`, with no file name to go on. The counters are whatever `saveWithDiagnostics()` reported for that write; an all-zero panel means none of the reported loss categories occurred on it. The counters are partial diagnostics, so verify business-critical structures in the emitted package as well.

All ZIP entries in saved XLSX and XLSB files use the fixed timestamp `1980-01-01 00:00`. Saving the same unchanged workbook model in the same format produces identical bytes, allowing byte-for-byte comparisons in regression tests.

<FormatDemo />

## What is preserved vs. evaluated

<DiagramLayers :layers="[
  { title: 'Input', nodes: [{ label: '*.xlsx / *.xlsb bytes', note: 'format sniffed from content' }] },
  { title: 'Read', nodes: [
      { label: 'Modeled parts', note: 'cells · formulas · names · tables · validations' },
      { label: 'Passthrough parts', note: 'shapes · VBA · controls · XLSB tails', tone: 'alt' }
    ] },
  { title: 'Handling', nodes: [
      { label: 'Engine recalc', note: 'formula values and CF predicates' },
      { label: 'Preserved as bytes', note: 'carried to the writer where practical', tone: 'alt' }
    ] },
  { title: 'Write', nodes: [{ label: '*.xlsx / *.xlsb bytes', note: 'save(format) picks the container' }] }
]" label="The reader splits a file into modeled parts, which the engine recalculates where supported, and passthrough parts, which are preserved as bytes; both converge at the writer" caption="Only modeled parts are recalculated; passthrough parts are carried through as bytes." />

| Feature | Read | Recalculate | Write |
| --- | --- | --- | --- |
| Formulas in cells | yes | yes | yes |
| Styles / number formats | yes | n/a | yes |
| Defined names | yes | yes (resolved as references) | yes |
| Tables | yes | yes (resolved as references) | yes in both containers; a table setting XLSB cannot hold is reported |
| Conditional formatting | yes | partial (evaluate subset) | yes |
| Data validation | yes | explicit `validateValue()` / `getInvalidCells()` checks; no automatic mutation or enforcement | yes |
| Sheet/workbook protection | yes | no (metadata only; locks are not enforced) | yes |
| AutoFilter | typed when parsed; XLSB-loaded filters are opaque | explicit `evaluateAutoFilter()`; `applyAutoFilter()` updates row visibility and marks dependent `SUBTOTAL` / `AGGREGATE` formulas dirty; the next read returns the updated values | XLSX yes; XLSB typed edits deferred and reported |
| Hyperlinks | modeled | no | modeled hyperlinks are emitted in XLSX and XLSB |
| Print settings / breaks | typed in XLSX; opaque tails when loaded from XLSB | no | XLSX yes; XLSB modeled edits are deferred and reported; compatible retained tails may pass through |
| Drawing references | drawing objects can be listed; picture/chart support applies | no | preserved where supported; XLSB follows the picture and chart rules |
| Pivot tables | layout / supported cache | `pivot.getLayout()` / `GETPIVOTDATA` can aggregate or read supported cached records; `cache.refresh()` rebuilds a cache from its worksheet source | XLSX yes; XLSB unchanged compatible retained parts pass through, missing counterparts are deferred and reported, and changed retained parts fail the save |
| Pictures | picture bytes and anchors can be read and edited in XLSX and XLSB | no | XLSX and XLSB yes |
| Threaded comments | XLSX modeled | no | XLSX yes; omitted from XLSB and reported |
| Charts | typed structure and data can be read; charts can be created and edited in XLSX and XLSB | resolves series against cell values; no rendering | caches refreshed in XLSX and XLSB |
| Shapes / groups | drawing objects can be listed; parts are preserved where supported | no rendering | parts are preserved where supported; no rendering |
| Form controls | passthrough | no | yes |
| VBA project | passthrough | never | yes |

Saved XLSX and XLSB files carry Excel's rich error values. A `#SPILL!`, a `#CALC!` or a `#VALUE!` with a reason is stored the way Excel stores it, so Excel shows that error, not a plain `#VALUE!`, before it recalculates. Loading reads them back before any recalc: each cell gets its real error, a blocked formula keeps its spill range, and a blocked PivotTable report is blocked again ([When a report is blocked](/workbook/pivots#blocked-report)). A workbook that holds other rich values, such as images in cells or linked data types, or metadata Formulon does not recognize, keeps them as they were and gets no rich errors.

::: warning VBA is preserved, not run
Workbooks containing VBA can round-trip through Formulon, but macros are never executed. Calculations that depend on macro-side state will diverge from Excel.
:::

## Non-goals

- Legacy `.xls` (BIFF) read / write.
- CSV read/write is not implemented. Parse CSV in the host and populate cells through the workbook API.
- Live external connections (Power Query, OLE DB, Web).

## Read next

- [Lifecycle](/workbook/lifecycle) — how bytes become the workbook model.
- [Operations](/workbook/operations) — sheet, cell, and structure edits.
- [Filters and validation](/workbook/filters-validation) — typed AutoFilters and explicit data-validation checks.
- [Comments and images](/workbook/comments-images) — threaded comments and anchored picture operations.
- [Presentation and geometry](/workbook/presentation) — drawing boundaries and workbook presentation metadata.
- [Compatibility / File format support](/compatibility/file-format-support) — read / write / preserve matrix.
