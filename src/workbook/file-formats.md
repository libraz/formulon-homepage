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

Print settings have typed setters (see [Workbook operations](/workbook/presentation#author-worksheet-print-settings)), with raw XML setters on `ws.ooxml` for fields the model does not cover; a malformed fragment is rejected before it is stored. External references entered in formulas create or reuse an external-link record, and both writers keep the link table and the formula through a save and reload. The values still come only from the cache in the file. Typed AutoFilters, data-validation checks, and picture editing are covered in [Filters and validation](/workbook/filters-validation) and [Comments and images](/workbook/comments-images).

Phonetic runs and rendering properties round-trip through XLSX and XLSB. The per-cell Show Phonetic flag is read and written with `ws.getCellShowPhonetic(row, col)` / `ws.setCellShowPhonetic(row, col, show)` (`get_cell_show_phonetic` / `set_cell_show_phonetic` in Python). It lives on constants and blanks only: Excel does not keep it on formula cells, so a formula cell's flag is neither saved nor read from a file. Font theme `scheme` values also round-trip, so a theme-linked Normal font remains linked after save. A sheet's phonetic settings (`<phoneticPr>` font, type and alignment) are written to and read from `.xlsb` too, so they survive a conversion either way; one whose font index lies past the workbook's font table points at font 0 when the file is opened, as Excel reads it.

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
- a row format of XF 0 is kept, as `customFormat="1"` with no `s`, while some column has a style, because its cells would otherwise take that column's format; with no styled column it is dropped, and a column style of XF 0 is written without `style`, so a column with nothing else to state writes no `<col>`;
- a styled, outlined or hidden column without a width of its own is written at the sheet's default width without `customWidth` (in `.xlsb`, without the user-set flag), because Excel opens a column with no width as a hidden zero-width column; `customWidth` marks only a width that was set, and a width stored without it loads and saves unchanged;
- `<dimension>` spans the written rows (row 1 when there are none) by the written cell columns plus the styled columns (column A when there are none), and `.xlsb` writes its dimension record for every sheet, an empty one included.

Loading reads the same forms back: a bare `<c r="A1"/>` under a row or column format is an explicit default format, and a `<c s="0"/>` with no row or column format under it is not a cell.

::: info Saving does not change the open workbook
The writer drops and folds blanks in the file only. Until the file is reloaded, `getRowXfIndex` reports no format for a row saved as a row format, `getCellXfIndex` and `listCellXfIndices` still report the blanks that were not written, and `getEffectiveStyle` names the cell as the source. Display, `getUsedRange`, pagination and the saved file are unaffected.
:::

### Cell formats in a saved file

A save compacts the cell format table (`<cellXfs>`, and its counterpart in the `.xlsb` styles part) as Excel does:

- formats that would be written identically collapse into the first of them;
- formats that no cell, row or column uses are dropped, except the default format 0;
- the rest keep their order, and cells inside a merged range take entries of their own after the others, as Excel writes them.

Every cell, row and column style index in the file is renumbered to match, so a workbook saved and reopened can report different `getCellXfIndex` values for the same cells. The formats and cell style names they resolve to are unchanged, and the open workbook is not modified. An `.xlsb` whose styles part is written back unchanged keeps its cell formats as stored, and so does a workbook that holds a macro sheet, a dialog sheet or a shared-workbook revision log.

Differential formats (dxfs) are written the same way: a save keeps only the ones something in the saved file references (conditional-format rules, table and column formats, custom table style elements, colour filters, sort conditions, PivotTable formats) and renumbers every reference, as Excel does. Each user gets its own record, so a reopened file can hold more dxfs than the open workbook, whose dxf indices do not change.

### Fonts and named styles in a saved file {#fonts-and-styles-in-a-saved-file}

A save writes fonts and named cell styles the way Excel does under the workbook profile's locale.

- A font linked to the theme (`scheme` `Minor` or `Major`) already carries the theme's face for the profile's script, because it takes that name when the workbook is loaded and whenever the theme, the font or the profile changes ([Workbook operations](/workbook/operations)); the save writes the name it holds. A minor font stored as `ＭＳ Ｐゴシック` in a workbook whose theme has a Calibri minor Latin face reads and saves as `Calibri` once loaded under an `en_US` profile. A workbook without a theme part uses the built-in Office theme. Fonts without a scheme are written as stored.
- Under a `ja_JP`, `zh_CN`, `zh_TW` or `ko_KR` profile, each sheet that has no `<phoneticPr>` gets the locale's phonetic font: font 0's face and theme link at the locale's phonetic size (6 pt with charset 128 for `ja_JP`; 9 pt, 9 pt and 8 pt with `type="noConversion"` for the others). An equal font already in the table is reused, and a sheet that states its own `<phoneticPr>` is written as it is. A workbook whose font 0 has no theme link gets no phonetic font, because Excel picks that face from the fonts installed on the machine.
- A built-in cell style is written under its name in the profile's UI language (`Comma` becomes `桁区切り [0.00]` under `ja_JP`). It is dropped unless a cell, row or column format uses it, or it is Normal, hidden or marked `customBuiltin`; custom styles are always kept.
- Styles whose saved names are equal under the profile's collation are written as one: the first keeps its name and flags and takes the last one's format, and the cell formats that pointed at any of them point at it. `<cellStyles>` is sorted by name under the same collation, and `<cellStyleXfs>` lists Normal first, then the outline styles, then the rest.
- A table or table column keeps a cell style name only when it names a style the workbook holds; an English built-in spelling is removed under another language.

A new workbook of any profile saves its fonts and styles unchanged, and so does a workbook whose styles are already in that form. An Excel file saved under a profile of another language has its styles part rewritten, except an `.xlsb` saved without a style edit, which writes its styles part back byte for byte.

### Hyperlinks in a saved file

A save writes a local hyperlink target relative to the folder of `wb.getLocation()` when the two share at least one folder, compared case-sensitively. With the location's folder at `/Users/me/Reports/2026`, the target `/Users/me/Documents/f.xlsx` is written `../../Documents/f.xlsx`, and that relative text is also the saved `display` (followed by ` - <location>` when there is one) unless the link has its own. A stray `%` in a plain path, relative or absolute (one that does not start a `%XX` escape), is written `%25`, and a load reads `%20` in a plain absolute path as a space, as Excel does. Other local targets stay absolute, and a space in an external target is written `%20`. The model keeps the absolute target.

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
console.log(wb.saveWithDiagnostics(WorkbookFormat.Xlsb).deferredFeatureCount) // 0

// A custom style usable by neither tables nor PivotTables: the XLSB writer leaves it out.
wb.setTableStyle({ name: 'Ledger', table: false, pivot: false })
const out = wb.saveWithDiagnostics(WorkbookFormat.Xlsb)
console.log(out.deferredFeatureCount, out.downgradedFormulaCount) // 1 0
```

```python run [Python]
from formulon import TableStyle, Workbook, WorkbookFormat

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 42
    print(wb.save_with_diagnostics(format=WorkbookFormat.XLSB).deferred_feature_count)  # 0

    # A custom style usable by neither tables nor PivotTables: the XLSB writer leaves it out.
    wb.set_table_style(TableStyle(name="Ledger", table=False, pivot=False))
    out = wb.save_with_diagnostics(format=WorkbookFormat.XLSB)
    print(out.deferred_feature_count, out.downgraded_formula_count)  # 1 0
```

:::

`deferredFeatureCount` counts features the XLSB writer did not emit; a new workbook of any profile saves with none. An XLSX save counts in it too: rich values kept as stored, each PivotTable of an XLSB source the reader could not read, each custom view of an XLSB source with no XLSX form, each macro name of an XLSB source (a workbook without a macro sheet cannot hold one in XLSX, so it is left out as Excel leaves it out), and each print record family of an XLSB sheet (print options, margins, page setup, header/footer, row breaks, column breaks) whose stored records the model cannot state exactly. Both formats count each drawing adjust guide a save leaves out because the shape's preset does not define it or it repeats an earlier one, since Excel refuses to open a file that holds one; a guide on a preset that defines none is left out uncounted, as Excel leaves it out. `downgradedFormulaCount` counts formulas written as cached literals because they have no XLSB token encoding. Worksheet records loaded from XLSB that the model does not hold, such as table references and print records the model cannot state exactly, and any drawing the reader cannot lift into the model, are kept verbatim with their relationships. An AutoFilter loaded from XLSB is read into the model and is visible to the typed API; one the model could not write back whole is kept as stored. PivotTables and their caches loaded from XLSB are read into the model like those of an XLSX file, so they can be inspected, edited and refreshed, and an XLSX save keeps them; one the reader cannot read stays as stored. The table lists the current behavior feature by feature.

| XLSB feature | Current behavior |
| --- | --- |
| Styles (`BrtFmt` / `BrtXF`) and differential formats (`BrtDXF`) | modeled and emitted; loading decodes `BrtDXF`, so conditional-format rules keep a resolvable `dxfIndex` and converting `.xlsb` to `.xlsx` keeps their formatting. An unedited styles table is written byte for byte, and after a style edit such as `addDxf()` the styles part is regenerated from the model. Named cell styles load from `.xlsb` and keep their names through an `.xlsb` or `.xlsx` save |
| Row/column layout, merges | modeled and emitted |
| Workbook properties (`BrtWbProp`, including `date1904`) and calculation settings (`BrtCalcProp`) | modeled and emitted, so manual calculation and iteration survive a save. The settings Excel itself drops from an `.xlsb` save (`workbookPr dateCompatibility` and `allowRefreshQuery`, an attribute of another namespace, a window's extension list, metadata types the workbook does not use) are left out without a report; an unknown attribute without a namespace is reported |
| Sheet views, zoom, frozen and split panes, selections | modeled and emitted: panes as `BrtPane` with the column split first, one `BrtSel` selection per pane, every workbook window (`BrtBookView`) and the sheet views of extra windows. A view's extension list is left out, as Excel leaves it; a view of a window the workbook does not have is read and written with its window id as stored; a second view of the first window beside its main view is left out and reported, and one with an unknown view mode is written as normal and reported and read as normal on load |
| Custom views (View > Custom Views) | kept across an XLSB resave, and across a save from `.xlsx` to `.xlsb` or from `.xlsb` to `.xlsx`, each workbook view written as Excel writes it together with every sheet's view of it; a sheet custom view's margins, print options, header/footer, page breaks and filter stay with the view and are not read as the sheet's own. A view the other format cannot hold is left out together with its sheet views: a view whose AutoFilter the other format cannot state exactly; going from `.xlsb` to `.xlsx`, a view holding an automatic page break. A save to either format reports each view it leaves out in `deferredFeatureCount`, and an `.xlsb` save also reports a workbook view no saved sheet still carries |
| Gradient fills, dxf font outline / shadow / condense / extend | modeled and emitted (`BrtFill`, `BrtDXF`) |
| Dynamic-array metadata and supported tokenized formulas | modeled and emitted |
| Pivot caches and PivotTables | read into the model on load. One the reader cannot read stays as stored: an XLSB save keeps it, and an XLSX save leaves it out and reports it. A save writes an unchanged PivotTable loaded from XLSB as Excel saved it, and one loaded from XLSX, built through the API, edited or refreshed from the model, with Excel's Windows or Mac records for the workbook's profile. A source cell left blank is written as Excel writes it, whether or not its cache field has shared items. A PivotTable with a feature the engine does not write to XLSB yet, such as a PivotChart over it ([list](/compatibility/file-format-support#preservation-rule)), is left out together with its cache and the other PivotTables on that cache, and reported; the rest of the save succeeds. |
| Conditional formatting | modeled and emitted; supported predicates are evaluated and visual payloads, including x14 data bars and custom icon sets (`BrtCFIcon`), are retained. A data bar whose minimum or maximum is a formula fails the save with `StatusCode.IoFeatureNotWritable`. The legacy copy Excel adds beside an x14 rule loads as one rule |
| Data validation | modeled and emitted; explicit proposed-value and stored-cell checks are available, without automatic mutation or enforcement |
| Sheet/workbook protection | modeled and emitted as metadata, including `lockWindows`, `lockRevision` and the revisions password (`BrtBookProtection`, `BrtBookProtectionIso`) and protected ranges (`BrtRangeProtection`); the engine does not enforce cell locks. A security descriptor read from `.xlsb` is written back as read; a range of more than 8,191 rectangles, which only a loaded file can carry, is read from and written to a `BrtRangeProtection14` record as Excel writes it. A range with a text (SDDL) security descriptor, a name outside 1 to 255 UTF-16 units, a range that cannot be parsed, or more than 8,191 rectangles together with a modern password hash, which that record cannot hold, fails the save with `StatusCode.IoFeatureNotWritable`, its context naming `kind=protected_range_descriptor`, `kind=protected_range_title`, `kind=protected_range_sqref` or `kind=protected_range_rects`. A protected-range record that cannot be decoded is skipped on load and counted in `skippedFeatureCount` |
| AutoFilter and sort state | modeled and emitted for each sheet, read into the model on load; the sheet's filter mode follows its criteria. A date-group criterion in the rich-data form Excel gives a date filter it creates, and a top-ten or dynamic criterion without the bounds Excel computed when it last applied the filter, are left out and reported; a colour criterion without a format is left out, as Excel leaves it out. A value filter keeps its values under any calendar type, and a blank custom criterion (`equal ""`) survives a load and a save. A loaded filter that cannot be written back whole is kept as stored |
| Hyperlinks | modeled and emitted from the workbook model |
| Drawing and table references, and relationships | preserved verbatim when unmodeled; compatible retained tails may pass through |
| Classic notes, their drawing, threaded comments and persons | modeled and emitted for each sheet, and read into the model on load; a note's formatted runs keep their fonts. A note without a revision id gets the one Excel assigns, built from the sheet's tab position and the note's place among that sheet's notes. A note created through the API has no revision id; editing a loaded note keeps its id. |
| OOXML drawings: pictures, charts, and shapes | written with a sheet relationship and a drawing record; a drawing that also holds slicer frames, SmartArt, or other non-chart graphic frames is not linked and is reported once per sheet. A drawing loaded from XLSB is editable like an XLSX drawing; one the reader cannot lift is retained verbatim and passes through |
| Print options, page margins, page setup, header/footer, manual page breaks | emitted from the model for a workbook loaded from `.xlsx` or built through the API: page setup keeps paper size, scale, resolution, copies, first page number, page order, orientation, black and white, draft, comments and error printing, and automatic breaks are left out, as Excel leaves them out. The sheet properties record carries fit-to-page and the outline settings. Other `<sheetPr>` settings and a printer-settings part are reported. A page setup and margins loaded from XLSB are read into the model as their XLSX twin carries them, so `getPageSetup()` and `getPageMargins()` report them and an `.xlsx` save keeps them, while the margins and print options of a custom view stay with that view; a page setup that refers to printer settings, or carries a setting Formulon does not read, stays verbatim and reads as the defaults. A header/footer and manual page breaks loaded from XLSB are read into the model the same way, so `getHeaderFooter()` and `listRowBreaks()` report them and an `.xlsx` save keeps them; one whose records the model would not write back exactly stays verbatim. Print options loaded from XLSB are read into the model when the writer writes back exactly the stored record, so `getPrintOptions()` reports them and an `.xlsx` save keeps grid lines and headings as Excel states them; otherwise they stay verbatim. An `.xlsx` save counts in `deferredFeatureCount` each of these record families whose stored records the model cannot state exactly; print options all at their defaults are not counted, and an `.xlsb` save keeps every family |
| Tables and structured references | modeled and emitted (`BrtBeginList` with style, flags, totals, calculated columns, AutoFilter and sort state; `PtgList`); a table setting the records cannot hold is reported |
| What-If data tables | emitted as `BrtTable` ahead of the anchor cell's value record, with the always-calculate flag |
| Sparkline groups | read, listed and edited the same way as from XLSX, and written; a source or date range loaded from `.xlsx` that is a union, a structured reference or an expression fails the save with `StatusCode.IoFeatureNotWritable` |
| Table slicers | kept across an XLSB resave; those from an XLSX source are not written and are reported |
| Custom table and PivotTable styles, default style names | modeled and emitted with the differential formats their elements use, and read on load; a style usable by neither tables nor PivotTables is left out and reported |
| Unrepresentable sheet defaults | a default column width, base width or row height Excel cannot hold is written as the format's default and reported; an outline level of 8 or more is written as 7, as in `.xlsx` |
| Unsupported formulas | may downgrade to cached literals; downgrade count is reported |

A nonzero `deferredFeatureCount` after a save means the XLSB differs from the model. A feature the XLSB writer cannot write at all fails the whole save instead: `save` and `saveWithDiagnostics` (Python `save` and `save_with_diagnostics`, raised as `IoError`) throw `StatusCode.IoFeatureNotWritable`, nothing is written, and the error's `context` names the feature with `kind=` and, for a sheet-scoped one, the sheet with `sheet_index=`. The CLI's `recalc -o` to an `.xlsb` path exits with status 1 in the same case. Both containers keep the source file's sheet ids instead of renumbering them by position.

Print area and print titles are defined names and are emitted to XLSB. Do not infer pivot preservation from the tail-preservation rule. Keep a source workbook and verify the emitted package when those features matter.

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
| AutoFilter | typed in XLSX and XLSB | explicit `evaluateAutoFilter()`; `applyAutoFilter()` updates row visibility and marks dependent `SUBTOTAL` / `AGGREGATE` formulas dirty; the next read returns the updated values | XLSX yes; XLSB yes, except the criteria listed above, which are reported |
| Hyperlinks | modeled | no | modeled hyperlinks are emitted in XLSX and XLSB |
| Print settings / breaks | typed in XLSX; from XLSB, page setup, margins, print options, header/footer and manual breaks are typed, and records the model cannot state exactly are kept as stored | no | XLSX yes; XLSB writes the model's settings and keeps a loaded file's as stored |
| Drawing references | drawing objects can be listed; picture/chart support applies | no | preserved where supported; XLSB follows the picture and chart rules |
| Pivot tables | layout / supported cache | `pivot.getLayout()` / `GETPIVOTDATA` can aggregate or read supported cached records; `cache.refresh()` rebuilds a cache from its worksheet source | XLSX yes; XLSB writes PivotTables from the model, and leaves out and reports one with a feature the engine does not write to XLSB yet |
| Pictures | picture bytes and anchors can be read and edited in XLSX and XLSB | no | XLSX and XLSB yes |
| Notes and threaded comments | modeled in XLSX and XLSB | no | XLSX and XLSB yes |
| Charts | typed structure and data can be read; charts can be created and edited in XLSX and XLSB | resolves series against cell values; no rendering | caches refreshed in XLSX and XLSB |
| Shapes / groups | drawing objects can be listed; parts are preserved where supported | no rendering | parts are preserved where supported; no rendering |
| Form controls | passthrough | no | yes |
| VBA project | passthrough | never | yes |

Saved XLSX and XLSB files carry Excel's rich error values. A `#SPILL!`, a `#CALC!` or a `#VALUE!` with a reason is stored the way Excel stores it, so Excel shows that error, not a plain `#VALUE!`, before it recalculates. Loading reads them back before any recalc: each cell gets its real error, a blocked formula keeps its spill range, and a blocked PivotTable report is blocked again ([When a report is blocked](/workbook/pivots#blocked-report)). Other rich values, such as [pictures in cells](/workbook/comments-images#pictures-in-cells) and linked data types, are read per cell and written back to XLSX and XLSB, and they cross between the two formats in both directions. Writing a value or a formula to such a cell, or clearing it, drops its rich value, inserting and deleting rows and columns moves or drops the values, and an image no remaining value uses is left out of the saved file, as Excel does. A rich-data layout the model cannot carry keeps its parts as they were and is counted as a deferred feature.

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
