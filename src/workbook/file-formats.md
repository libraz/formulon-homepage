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

### Print settings, filters and pictures

Print settings have typed setters (see [Presentation, geometry, and pagination](/workbook/presentation#author-worksheet-print-settings)), with raw XML setters on `ws.ooxml` for fields the model does not cover; a malformed fragment is rejected before it is stored.

Typed AutoFilters, data-validation checks, and picture editing are covered in [Filters and validation](/workbook/filters-validation) and [Comments and notes](/workbook/comments) and [Images and drawings](/workbook/images).

### External links in a saved file

External references entered in formulas create or reuse an external-link record, and both writers keep the link table, the relative location a link records beside its target, and the formula through a save and reload. The values still come only from the cache in the file.

A link to a book on a Windows drive or a UNC share is saved with the targets Excel on Windows writes, chosen by where that book sits relative to the folder the workbook records as its own location: a book on the same drive gets a target without the drive letter, an absolute `file:///` URL and a relative URL; a book in the same folder gets its bare file name; a book on another drive or a UNC share gets the `file:///` form. The workbook's absolute-path record uses backslashes for such paths, and a UNC path reads as `\\server\share\...` in formula text. A link loaded from a file and left unchanged is written back as stored.

A save writes only the links something in the workbook references, as Excel's save does, and numbers them again from 1, so the link parts and every `[n]` in formulas and defined names follow the new numbers. A link that only a defined name references is kept.

Some content cannot be renumbered:

- Content written back as stored (extension lists, VML drawings, passthrough parts, table formulas) and OLE or DDE links: every link up to the highest number they name is kept.
- A workbook with a binary macro or dialog sheet or a formula that does not parse: every link is kept.

The drop is in the file only: `wb.listExternalLinks()` still lists every link, and a later save writes one again once something references it.

### Phonetic runs

Phonetic runs and rendering properties round-trip through XLSX and XLSB.

The per-cell Show Phonetic flag is read and written with `ws.getCellShowPhonetic(row, col)` / `ws.setCellShowPhonetic(row, col, show)` (`get_cell_show_phonetic` / `set_cell_show_phonetic` in Python). It lives on constants and blanks only: Excel does not keep it on formula cells, so a formula cell's flag is neither saved nor read from a file.

Font theme `scheme` values also round-trip, so a theme-linked Normal font remains linked after save.

A sheet's phonetic settings (`<phoneticPr>` font, type and alignment) are written to and read from `.xlsb` too, so they survive a conversion either way; one whose font index lies past the workbook's font table points at font 0 when the file is opened, as Excel reads it.

### Content the model does not interpret

Attributes and children the model does not interpret on comments, conditional formats, styles, pivot caches and tables are kept across a resave.

Smart tags are not: a save leaves out the worksheet `<smartTags>`, the workbook `smartTagPr` and `smartTagTypes`, and the `.xlsb` smart-tag records, as Excel's own save does in both formats.

Sizes read from a file are bounded on load, recalculation and save; a pivot cache above 2^25 record slots fails the load with `StatusCode.SecurityResourceLimit` (see [Load limits](/compatibility/file-format-support#load-limits)).

Every saved worksheet carries `<sheetViews>`, a default view as `<sheetView workbookViewId="0"/>`, as Excel writes it; Mac Excel opens a worksheet without that element with every custom row height scaled by 4/3.

A sheet name that begins or ends with an apostrophe makes the file fail to load with `StatusCode.IoSheetCorrupt`, since Excel refuses such a name too.

### Built-in number format ids

`wb.ooxml.getNumberFormat(numFmtId)` (`wb.ooxml.get_number_format` in Python) also resolves built-in ids that have no ECMA-376 format code, such as the East Asian date ids 31 and 55–58, the Thai-digit ids 59–81 and the currency ids 5–8. It returns the code the workbook's Excel profile renders them with, so a cell saved by a Japanese, Chinese or Korean desktop spreadsheet reports its date format. Ids with an ECMA-376 code return that code.

### Cached values on load

On load, formula cells keep both the formula text and the cached value found in the file. Whether the formulas start dirty depends on the file, as Excel decides it on open: a file that asks for a full calculation, or whose calculation ID differs from the current Excel's, is recomputed by the first read or save; any other file keeps its cached values, and only the formulas it marks for recalculation or leaves without a value start dirty. [Reading the values stored in a file](/workbook/recalculation#reading-the-values-stored-in-a-file) lists the cases and shows how to read a dirty file's stored values.

### Calculation state in a saved file {#calculation-state-in-a-saved-file}

A save records what Excel needs to open the file with its cached values:

- A workbook Formulon creates carries the file version Excel 365 writes on the profile's host, its calculation ID and its calculation-feature list, so Mac and Windows Excel both open it with the values Formulon calculated. A loaded workbook keeps what its file held, absent values included.
- The cells of a circular reference and the cells that read them are marked as always calculated (`ca="1"` in `.xlsx`, the always-calculate flag in `.xlsb`), as are stale formulas when the file would otherwise keep their cached values. Loading lists the [circular references](/workbook/calculation-settings#circular-references) from those marks.
- Defined-name bodies are written without a leading `=`, including bodies loaded with one, since Excel refuses to open a file whose name body starts with `=`.
- A formula that calls a [host function](/tasks/host-functions) is written in the form Excel keeps, with its cached result.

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
The writer drops and folds blanks in the file only. Until the file is reloaded:

- `getRowXfIndex` reports no format for a row saved as a row format.
- `getCellXfIndex` and `listCellXfIndices` still report the blanks that were not written.
- `getEffectiveStyle` names the cell as the source.

Display, `getUsedRange`, pagination and the saved file are unaffected.
:::

### Cell formats in a saved file

A save compacts the cell format table (`<cellXfs>`, and its counterpart in the `.xlsb` styles part) as Excel does:

- formats that would be written identically collapse into the first of them;
- formats that no cell, row or column uses are dropped, except the default format 0;
- the rest keep their order, and cells inside a merged range take entries of their own after the others, as Excel writes them.

Every cell, row and column style index in the file is renumbered to match, so a workbook saved and reopened can report different `getCellXfIndex` values for the same cells. The formats and cell style names they resolve to are unchanged, and the open workbook is not modified.

An `.xlsb` whose styles part is written back unchanged keeps its cell formats as stored, and so does a workbook that holds a macro sheet, a dialog sheet or a shared-workbook revision log.

Differential formats (dxfs) are written the same way: a save keeps only the ones something in the saved file references and renumbers every reference, as Excel does. The references that count are:

- conditional-format rules
- table and column formats
- custom table style elements
- colour filters
- sort conditions
- PivotTable formats

Each user gets its own record, so a reopened file can hold more dxfs than the open workbook, whose dxf indices do not change.

Number formats are written with their stored codes for custom ids from 164 and for the built-in ids Excel's own save declares (5–8, 23–26, 41–44 and 63–66), so a file's currency and accounting formats keep their codes; every other built-in id is written without a code, as Excel writes it.

### Fonts and named styles in a saved file {#fonts-and-styles-in-a-saved-file}

A save writes fonts and named cell styles the way Excel does under the workbook profile's locale.

- A font linked to the theme (`scheme` `Minor` or `Major`) already carries the theme's face for the profile's script, because it takes that name when the workbook is loaded and whenever the theme, the font or the profile changes ([Styles and workbook settings](/workbook/styles)); the save writes the name it holds.
  - A minor font stored as `ＭＳ Ｐゴシック` in a workbook whose theme has a Calibri minor Latin face reads and saves as `Calibri` once loaded under an `en_US` profile.
  - A workbook without a theme part uses the built-in Office theme.
  - Fonts without a scheme are written as stored.
- Under a `ja_JP`, `zh_CN`, `zh_TW` or `ko_KR` profile, each sheet that has no `<phoneticPr>` gets the locale's phonetic font: font 0's face and theme link at the locale's phonetic size (6 pt with charset 128 for `ja_JP`; 9 pt, 9 pt and 8 pt with `type="noConversion"` for the others).
  - An equal font already in the table is reused, and a sheet that states its own `<phoneticPr>` is written as it is.
  - A workbook whose font 0 has no theme link gets no phonetic font, because Excel picks that face from the fonts installed on the machine.
- A built-in cell style is written under its name in the profile's UI language (`Comma` becomes `桁区切り [0.00]` under `ja_JP`). It is dropped unless a cell, row or column format uses it, or it is Normal, hidden or marked `customBuiltin`; custom styles are always kept.
- Styles whose saved names are equal under the profile's collation are written as one: the first keeps its name and flags and takes the last one's format, and the cell formats that pointed at any of them point at it. `<cellStyles>` is sorted by name under the same collation, and `<cellStyleXfs>` lists Normal first, then the outline styles, then the rest.
- A table or table column keeps a cell style name only when it names a style the workbook holds; an English built-in spelling is removed under another language.

A new workbook of any profile saves its fonts and styles unchanged, and so does a workbook whose styles are already in that form. An Excel file saved under a profile of another language has its styles part rewritten, except an `.xlsb` saved without a style edit, which writes its styles part back byte for byte.

### Hyperlinks in a saved file

A save writes a local hyperlink target relative to the folder of `wb.getLocation()` when the two share at least one folder, compared case-sensitively. With the location's folder at `/Users/me/Reports/2026`, the target `/Users/me/Documents/f.xlsx` is written `../../Documents/f.xlsx`, and that relative text is also the saved `display` (followed by ` - <location>` when there is one) unless the link has its own.

A stray `%` in a plain path, relative or absolute (one that does not start a `%XX` escape), is written `%25`, and a load reads `%20` in a plain absolute path as a space, as Excel does.

Other local targets stay absolute, and a space in an external target is written `%20`. The model keeps the absolute target.

The folder of `getLocation` is written as the file's absolute folder path in `.xlsx` and `.xlsb`, and left out when there is none. The folder path in a loaded file is not kept and does not set the location.

### Write both containers and read them back {#container-round-trip}

`wb.save(format)` takes a `WorkbookFormat` to choose XLSB over XLSX (XLSX when omitted; Python `save(format=...)`). Saving is explicit about container format; Python and the CLI also infer it from the file name:

| Call | Result |
| --- | --- |
| Python `save(path)` without `format`, with a `.xlsx` or `.xlsb` extension (any case) | XLSX for `.xlsx`, XLSB for `.xlsb` |
| Python `save(path)` without `format`, with any other extension | Refused with `ValueError` unless `format=` is given |
| Python `format` that contradicts a `.xlsx` or `.xlsb` extension | `InvalidArgumentError` |
| The CLI's `-o`, same rule, with `--format xlsx\|xlsb` for another name | Without `--format`, any other extension exits with status 64 |

`wb.saveWithDiagnostics(format)` / `save_with_diagnostics(format=...)` use the same selector and expose partial loss counters, while `wb.getDiagnostics()` / `get_diagnostics()` expose counters captured during load.

Loading, in contrast, is content-sniffed: `Workbook.load()` opens both formats as ZIP packages and inspect their workbook parts and content types, normally `xl/workbook.xml` for XLSX and `xl/workbook.bin` for XLSB. The file name is not used for detection.

The panel below writes one workbook into both containers and hands each result straight back to `Workbook.load()`, with no file name to go on.

The counters are whatever `saveWithDiagnostics()` reported for that write; an all-zero panel means none of the reported loss categories occurred on it. The counters are partial diagnostics, so verify business-critical structures in the emitted package as well.

All ZIP entries in saved XLSX and XLSB files use the fixed timestamp `1980-01-01 00:00`. Saving the same unchanged workbook model in the same format produces identical bytes, allowing byte-for-byte comparisons in regression tests.

<FormatDemo />

## XLSB {#xlsb}

XLSB has its own page: [XLSB](/workbook/xlsb) lists what the writer emits, keeps as stored, leaves out and reports, or refuses.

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

### Rich error values and rich data

Saved XLSX and XLSB files carry Excel's rich error values. A `#SPILL!`, a `#CALC!` or a `#VALUE!` with a reason is stored the way Excel stores it, so Excel shows that error, not a plain `#VALUE!`, before it recalculates.

Loading reads them back before any recalc: each cell gets its real error, a blocked formula keeps its spill range, and a blocked PivotTable report is blocked again ([When a report is blocked](/workbook/pivots#blocked-report)).

Other rich values, such as [pictures in cells](/workbook/images#pictures-in-cells) and linked data types, are read per cell and written back to XLSX and XLSB, and they cross between the two formats in both directions. Writing a value or a formula to such a cell, or clearing it, drops its rich value, inserting and deleting rows and columns moves or drops the values, and an image no remaining value uses is left out of the saved file, as Excel does.

A rich-data layout the model cannot carry keeps its parts as they were, and each cell keeps its rich value through a save to either format. A save to the other format converts their metadata part:

| Condition | Result |
| --- | --- |
| The metadata part does not convert, while a cell still names it | The save fails with `StatusCode.IoFeatureNotWritable` |
| `setCellPicture` on such a workbook | Fails with `StatusCode.IoFeatureNotWritable` |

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
- [Comments and notes](/workbook/comments) — threaded comments, persons and notes.
- [Images and drawings](/workbook/images) — drawing objects, picture anchors and pictures in cells.
- [Presentation and geometry](/workbook/presentation) — drawing boundaries and workbook presentation metadata.
- [Compatibility / File format support](/compatibility/file-format-support) — read / write / preserve matrix.
