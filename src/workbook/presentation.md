---
description: 'Read the state a renderer needs: display text and number formats, row and column geometry in points, theme colors, effective styles, pagination.'
---

# Presentation, geometry, and pagination

Formulon exposes the workbook state that a renderer needs. It does not draw cells or pages.

<CellFeatureDemo feature="presentation" />

## What you can do

- Freeze rows and columns, or split the view: [Freeze and split](#freeze-and-split).
- Read and change the sheet view, including zoom and whether gridlines are drawn: [Sheet view](#sheet-view).
- Read the text a cell displays, apart from its stored value and number format: [Display text](#display-text).
- Get row and column sizes in points, with hidden rows and columns contributing zero: [Rectangles and sizes](#rectangles-and-sizes).
- Read the effective style of a cell: [Effective styles](#effective-styles).
- Paginate a sheet from its print settings: [Pagination](#pagination).

## Display state {#display-state}

Coordinates are zero-based; physical geometry is returned in points.

The value stored in a cell, its number format, and its displayed text are separate layers. For example, a stored value of `0.25` with the number format `0%` remains the number `0.25`; `ws.getDisplayText(row, col)` returns `25%` for a renderer to draw.

| Layer | Example | Formulon API |
| --- | --- | --- |
| Stored value | `0.25` | `ws.getValue()` (a native value; `getTypedValue()` for the tagged form) |
| Number format | `0%` | `ws.getCellFormat()` reads the format code, and `ws.updateCellFormat()` changes it |
| Display text | `25%` | `ws.getDisplayText()` or `wb.formatValue()` |
| Rendered cell | Text, fill, grid, and selection drawn in a UI | A host renderer such as [formulon-cell](/cell/) |
| Conditional format | A rule that changes how a matching cell should look | Evaluate with the conditional-format API; it is separate from the base effective style |

### Display text

`ws.getDisplayText(row, col)` (or `ws.getDisplayText('A1')`) renders one stored value with its effective number format. The result is `{ text, displayStatus }` (Python `DisplayText` with `text` and `display_status`), and `displayStatus` is `DisplayStatus.Ok`, `Overflow`, or `InvalidFormat`.

| Case | Result |
| --- | --- |
| An overflow, such as a date format applied to a negative number | The text is `########` |
| An invalid format code | Renders as General |

`wb.formatValue(value, numberFormat)` applies a supplied format without reading a cell.

### Sheet view

`ws.getView()` returns the whole `SheetView` record, and `ws.updateView(patch)` writes any subset of its fields. An omitted key keeps its value. Python spells the fields in snake_case (`zoom_pct`, `show_grid_lines`).

| Group | Fields |
| --- | --- |
| Zoom and mode | `zoomPct`, `viewMode`, `rightToLeft` |
| Freeze and split | `freezeRows`, `freezeCols`, `splitXTwips`, `splitYTwips` |
| Scroll origin | `topLeft` |
| Pane origin | `paneTopLeft` |
| What is drawn | `showGridLines`, `showRowColumnHeaders`, `showZeros`, `showFormulas`, `showOutlineSymbols` |
| Tab | `tabSelected` (the tab's visibility is read with `getVisibility()`) |

A new workbook's first sheet is its selected tab, as in a workbook Excel creates: its `getView().tabSelected` reads `true`, and an added sheet's reads `false`. `ws.updateView({ tabSelected: false })` clears it.

### Updating the view

`ws.updateView({ zoomPct: 125, showGridLines: false })` changes those two fields only. `{}` changes nothing, and `null` for a key throws `TypeError`, because no view field has a cleared form. Python writes `ws.update_view(zoom_pct=125, show_grid_lines=False)`.

Sheet protection (`ws.getSheetProtection` / `ws.setSheetProtection`) is metadata; the calculation engine does not enforce locks.

#### Chartsheets and other sheet kinds

| Case | Result |
| --- | --- |
| A chartsheet's `getView()` | Reports the zoom its file stores |
| `getView().zoomToFit` (Python `zoom_to_fit`) on a chartsheet | `true` when its stored view fits the chart to the window |
| `getView().zoomToFit` on a worksheet | Always `false` |
| `zoomToFit` in a patch | Read-only: `updateView` drops it from a record passed back, and Python's `update_view` has no `zoom_to_fit` keyword, so passing one raises `TypeError` |
| `updateView` on a chartsheet changing `zoomPct` | Writes the new zoom and ends zoom-to-fit as Excel does |
| `updateView` on a chartsheet changing `tabSelected` | Allowed |
| `updateView` on a chartsheet changing any other field | Throws `StatusCode.InvalidArgument` |
| `updateView` on a chartsheet with a patch restating the reported view | Changes nothing |
| `getView` and `updateView` on a dialog sheet, macro sheet or other sheet | Throw `StatusCode.InvalidArgument` |

### Scroll origin and panes

`topLeft` sets the scroll origin, and a read returns it as a `CellAddress` (`{ row, col }`). A patch takes a `CellAddress` or an A1 cell such as `'C5'`.

In a frozen or split view, `paneTopLeft` sets the first visible cell of the lower-right pane in the same forms. The cell must lie past the frozen rows and columns, and a patch that sets them on a view without panes is rejected with `StatusCode.InvalidArgument`.

The check runs on the merged state, so `updateView({ freezeRows: 1, paneTopLeft: 'A4' })` is accepted on a view that has no panes yet. Changing the freeze resets the pane origin to the first unfrozen cell.

### Freeze and split

`splitXTwips` and `splitYTwips` divide the view at an offset in twips on either axis without freezing it. `0` leaves that axis unsplit and `0, 0` removes the split.

A split replaces a freeze and a freeze replaces a split. Either change resets the pane origin and the active pane, and keeps the active selection. `splitXTwips` and `splitYTwips` read `0` while the view is frozen.

| Condition | Result |
| --- | --- |
| A patch that sets a non-zero freeze together with a non-zero split | `StatusCode.InvalidArgument` |
| A negative or non-finite offset | `StatusCode.InvalidArgument` |
| Hiding the only visible sheet | `StatusCode.PreconditionFailed` |

The whole patch is checked before anything is written, though a failure the engine reports part-way leaves the fields already applied.

### Selection

`ws.getSelection()` returns the active cell and the selected ranges of the active pane, and `ws.setSelection({ active, ranges })` replaces them.

| Key | Takes |
| --- | --- |
| `active` | A `CellAddress` or an A1 cell |
| `ranges` | A list of `CellRect` or A1 ranges (or one A1 string); omitting `ranges` selects the active cell alone |

The selection `getSelection()` returns passes back as is. In a frozen or split view the other panes keep their own selections, and a save writes one selection per pane. A selection in a pane the view lacks is dropped on save, and an active cell outside every selected range moves to the top-left cell of the first range.

Python uses `get_selection()` and `set_selection(SheetSelectionInput(active=..., ranges=...))`.

### Attributes kept on resave

A resave keeps the view attributes the model does not expose: `windowProtection`, `showRuler`, `showWhiteSpace`, `defaultGridColor`, `colorId`, the three zoom scales for normal, page-layout, and sheet-layout views, `activeCellId`, and the view's extension list.

Additional `<sheetView>` elements, which are extra workbook windows, are written after the modelled view and are read the way the first view is. A `<pivotSelection>` is neither read nor written, as Excel keeps it in neither format. Of two sheet views that name one workbook window the later is kept, and a `view` other than `pageBreakPreview` or `pageLayout` reads as normal.

## Geometry

Geometry uses different units from stored values. The saved column width is expressed in character units with padding; a renderer uses point geometry for physical layout. `ws.getColumnWidthPt()` and `ws.getCellRectPt()` return points.

### Rectangles and sizes

| Member | Returns |
| --- | --- |
| `ws.getCellRectPt(range, mode?)` | The rectangle covering an inclusive `CellRect` (or `'A1:B2'`), measured in points from the top-left corner of A1 |
| `ws.getColumnWidthPt(col, mode?)`, `ws.getRowHeightPt(row)` | Effective dimensions; hidden rows and columns contribute zero |
| `ws.getWidthModel(mode?)` | The Normal-font calibration and the character-to-point conversion |
| `ws.convertColumnCharsToPt(chars, mode?)`, `ws.convertColumnPtToChars(pt, mode?)` | The conversion between the two units |

### Geometry mode

| Mode | Model |
| --- | --- |
| `GeometryMode.Display` | The screen width model |
| `GeometryMode.Print` | The model pagination uses: the DPI-stable print model under a Windows profile, and the screen model under a Mac profile |

The mode is the last argument and defaults to `GeometryMode.Display`. Passing the mode first throws `RangeError`, except that a mode of `0` or `1` in the first position can be misread (Python `convert_column_chars_to_pt(chars, mode=GeometryMode.DISPLAY)`).

### Column width unit

Column widths are Excel's stored width, as `<col width>` holds it: characters with the column padding included. With Calibri 11 as the Normal font, the column Excel displays as 8.43 characters is stored as 9.140625.

`ws.setColumnWidth`, `ws.listColumnOverrides`, `convertColumnCharsToPt`, `convertColumnPtToChars`, and the default column width all use this unit.

On screen, `convertColumnCharsToPt` snaps the width to whole pixels of the Normal font's maximum digit width, and `convertColumnPtToChars` returns the stored width for a given point size. Print layout on a workbook with an empty font table uses the Calibri 11 model.

### Mac profiles

Under a Mac profile, column geometry follows Mac Excel. `getWidthModel`, `convertColumnCharsToPt`, `getCellRectPt`, `CELL("width")` and drawing anchors use the Mac maximum digit width and padding of the Normal font and snap stored widths to whole points. A sheet without `<sheetFormatPr>` derives its default stored width from base width 10.

The width model's `platform` is `WidthPlatform.Mac` under a Mac profile in both modes: Mac Excel paginates with its screen widths, so `Print` is the same model as `Display` there.

| Width model field | Meaning |
| --- | --- |
| `calibrated` | `false` when the Normal font is not a measured font of that platform and its Calibri 11 figure was used instead |
| `normalFontName` | The face the metrics were looked up for; under a Mac profile, a Normal font linked to the theme's minor font reports the face the theme resolves for the profile's locale |

The Mac figures are measured in Mac Excel for the common Normal fonts and sizes; fonts reached through English family aliases are estimates. Values under `win-*` profiles are the Windows model.

### Sheet defaults

Sheet defaults come from `ws.getFormatDefaults()`.

| Field | Meaning |
| --- | --- |
| `effectiveDefaultColumnWidthChars` | The stored width the sheet actually lays out with |
| `effectiveDefaultRowHeightPt` | Points; the declared default row height, or when the sheet declares none, the Normal font's row height on the profile's host (15 for Calibri 11 under a Windows profile); 0 while `zeroHeight` hides rows by default |
| `effectiveVisibleRowHeightPt` | Points a row without its own height takes when it is shown; the same as `effectiveDefaultRowHeightPt` except on a sheet that hides rows by default, where it keeps the figure the row would show at |
| `defaultColumnWidthChars` | When not explicit, the column width is derived from `baseColumnWidthChars` and the Normal font; Calibri 11 with the default base of 8 gives 9.140625 |
| `customHeight` | Marks the default row height as an explicit override that Excel does not recompute from the Normal font |

Setting `defaultRowHeightPt` through `updateFormatDefaults` also sets `customHeight`, and clearing it clears `customHeight`, as Excel stores a default row height the user chooses. A `customHeight` stated in the same call wins, so `{ defaultRowHeightPt: 18, customHeight: false }` keeps the flag clear. A sheet saved after such a call carries `customHeight="1"`.

On a `mac-*` profile, a declared default row height without `customHeight` gives way on screen to the Normal font's row height when that font is one with a measured row height, as Excel for Mac lays such a sheet out. Other Normal fonts and every `win-*` profile keep the declared height. A new workbook is not affected, since its declared default is already the Normal font's row height; the sheets that change are loaded Mac-profile workbooks whose declared default differs from it. Print layout keeps the declared height, and a save writes it unchanged. To keep a declared height on screen, set it through `updateFormatDefaults`, which sets the flag.

The on-screen figure is also what `getRowHeightPt` returns for a row without its own height, and what cell rectangles and drawing anchors use. Print layout keeps `102/7` points (about 14.57) for a sheet that declares no default row height. A save can turn the screen figure into a declared one: the `.xlsb` writer always writes it as the sheet's default row height, and the `.xlsx` writer writes it whenever it writes `<sheetFormatPr>` for another reason, such as a default column width. Once such a file is loaded again, print layout uses that figure too, and page breaks can move. Declare the default row height before saving when pagination must stay the same across a save and reload.

On a sheet whose rows are hidden by default, a row the file lists without `hidden` loads visible, as Excel shows it, and only the rows the file leaves out take the hidden default.

Per-column and per-row overrides come from `ws.listColumnOverrides()` and `ws.listRowOverrides()`, which also report each override's outline `collapsed` flag (see [Names, merges, hyperlinks and outlines](/workbook/names-links)). Use `ws.updateFormatDefaults`, `setColumnWidth`, `resetColumnWidth`, `setRowHeight`, and `resetRowHeight` to edit them.

`resetColumnWidth` removes only the explicit width for an inclusive span and keeps hidden and outline metadata. The columns then follow the sheet's current effective default, including after that default changes.

Display text remains independent of column width: narrow columns never become `####`, and repeated fills do not add width.

#### Limits on defaults

`updateFormatDefaults` (Python `update_format_defaults`) refuses these with `StatusCode.InvalidArgument`, since Excel does not open a workbook holding them:

- a default column width above 255
- a default row height above 409.6 points
- a base column width that is fractional or above 255

Loading follows how Excel opens a file:

| Source | Loaded as |
| --- | --- |
| An `.xlsx` default row height | Truncated to whole twips and capped at 409.6 points |
| A fractional base column width | Its whole part |
| An `.xlsb` default row height above 409.5 points | 409.5 |

## Theme and effective styles

### Theme colors and fonts

`wb.getThemeColors()` returns the 12 theme colours and a `ThemeSource` telling whether the theme part, the default theme, or an unparseable theme supplied them. `wb.getThemeFonts()` returns the major and minor typefaces.

When no theme part is present, the current Office defaults apply:

| Item | Default |
| --- | --- |
| Accent 1 | `#156082` |
| Major Latin | `Aptos Display` |
| Minor Latin | `Aptos Narrow` |
| Major East Asian | `游ゴシック Light` |
| Minor East Asian | `游ゴシック` |

`wb.setThemeColors` and `wb.setThemeFonts` update the workbook theme. `wb.resetTheme()` removes the custom theme part and its relationships so the source falls back to the default on the next read. Excel may add its own theme part when it saves the workbook.

### Applying and saving a theme

`wb.applyTheme(bytes)` applies a theme file (`.thmx`), as Excel's Themes menu does. `wb.saveTheme()` returns the workbook's theme as `.thmx` bytes holding the theme (the default Office theme when the workbook has none), its theme manager part and the theme's images, without a thumbnail. Python spells them `apply_theme(bytes)` and `save_theme()`.

Applying:

- replaces the theme part together with the images it uses and drops the previous theme's images
- applies only the file's default theme; its variants are ignored
- keeps column widths, row heights and charts, and drops the theme's `defaultThemeVersion`

When the theme fonts change, theme-linked fonts take the new theme's face for the profile's script at once (a font keeps its face when the theme has none for that script), and formulas are marked for recalculation.

| Condition | Result |
| --- | --- |
| Empty bytes | `StatusCode.InvalidArgument` |
| Bytes that are not a ZIP package | `StatusCode.IoZipCorrupt` |
| A package that holds no theme | `StatusCode.IoRelationshipBroken` |
| Malformed theme XML | `StatusCode.IoXmlParse` |
| An archive over 64 MiB | `StatusCode.SecurityResourceLimit` |
| `saveTheme()` when the workbook's theme part cannot be parsed | `StatusCode.IoXmlParse` |

A failed apply leaves the workbook unchanged. To undo an apply, keep `saveTheme()` from before and apply it again, or call `resetTheme()` for a workbook that had no theme part. The behaviour is measured on Mac Excel; Windows is not measured.

### Resolving colors

`wb.resolveColor(spec, context)` resolves RGB, theme, indexed, and automatic colours to ARGB. `ColorContext` determines what automatic means for a font, fill, or border.

A colour in a record is a `Color` with `kind`, `argb` (the number `0xAARRGGBB`), `theme`, `tint` and `indexed`. A theme or indexed colour keeps its reference until `resolveColor` renders it. Anywhere a colour is an input, a `'#RRGGBB'` or `'#AARRGGBB'` string is accepted too.

The tab colour has its own pair, `ws.getTabColor()` (a `Color`, or `null`) and `ws.setTabColor(color)` (`null` removes it). Python spells them `get_tab_color()` and `set_tab_color()`.

### Theme script fonts

The theme also carries per-script fallback faces for the major and minor font sets. `wb.getThemeScriptFont({ scheme, script })` reads one (`null` when the set does not list the script), and `wb.setThemeScriptFont({ scheme, script, typeface })` changes one entry while preserving the others; an unknown four-letter script is appended. Python spells them `get_theme_script_font(scheme=..., script=...)` / `set_theme_script_font(ThemeScriptFont(scheme, script, typeface))`.

The reported East Asian face falls back to `Jpan` only when the theme has no explicit East Asian typeface; an explicit face keeps precedence. The first call on a workbook without a theme creates one with the full default set.

| Input | Result |
| --- | --- |
| `scheme` is `FontScheme.Major` (headings) or `Minor` (body) | Accepted |
| `FontScheme.None` | Throws `StatusCode.InvalidArgument` |
| A script that does not contain four ASCII letters | Throws `StatusCode.InvalidArgument` |
| An empty typeface | Throws `StatusCode.InvalidArgument` |

### Font, fill and border records

Font records carry `outline`, `shadow`, `condense`, and `extend` toggles that are `boolean | null`: `null` marks an absent element, which on a differential font leaves the toggle unchanged, while `false` switches it off.

The `FontInput`, `FillInput` and `BorderInput` records that `wb.ooxml.addFont`, `addFill`, `addBorder` and `addDxf` take need only `name` (a font) and otherwise state the keys they set. An omitted or `null` toggle, size, family or charset is absent, and the record a read returns passes back as is.

A fill record may carry a `gradient` (`GradientFill`):

| Key | Meaning |
| --- | --- |
| `type` | `0` for linear or `1` for path |
| `angleDeg` | The linear angle in degrees (Python `angle_deg`) |
| `left`, `right`, `top`, `bottom` | 0 to 1; place a path gradient's focus |
| `stops` | Positions with colours |

When `gradient` is present the pattern fields are ignored. Fill records and differential formats (`wb.ooxml.addFill`, `wb.ooxml.addDxf`) read and write both. Python uses the `Font`, `Fill`, and `GradientFill` records.

### Effective styles

`ws.ooxml.getEffectiveStyle(row, col)` resolves the cell, row, column, or default style and reports `EffectiveStyleSource`, font/fill/border indices, resolved colours, protection flags, and the number-format code. Conditional formatting is not included in this result; evaluate it separately with the conditional-format API.

## Author worksheet print settings

### Setters

The `Sheet` handle has typed setters for page setup, margins, print options, header/footer, print area, print titles, and manual row/column breaks:

- `updatePageSetup()`
- `updatePageMargins()`
- `updatePrintOptions()`
- `updateHeaderFooter()`
- `setPrintArea()`
- `setPrintTitles()`
- `setRowBreak()`
- `setColumnBreak()`

`setRowBreak(row, { first?, last?, manual? })` sets the break before a row and `setRowBreak(row, null)` removes it. `setColumnBreak` works the same way for columns.

The `update*` methods take a patch: an omitted key keeps its value, and a header or footer text field is cleared by `null` or `''`. No other key has a cleared form: `null` for a flag or a number, such as `differentOddEven` or `leftIn`, throws `TypeError`.

Margins are in inches (`leftIn`, `rightIn`, `topIn`, `bottomIn`, `headerIn`, `footerIn`) and the print scale is a percentage (`scalePct`). `getPrintArea()` returns `null` when no print area is set.

Python exposes the corresponding `update_page_setup()`, `update_page_margins()`, `update_print_options()`, `update_header_footer()`, `set_print_area()`, `set_print_titles()`, `set_row_break()`, and `set_column_break()` methods.

Raw XML setters such as `ws.ooxml.setPageSetupXml()` remain available for unmodeled fields, and malformed fragments are rejected. Header/footer section strings use Excel's decoded syntax; write a literal ampersand as `&&`.

### Getters

Each setter has a getter that reads the settings back: `getPageSetup()`, `getPageMargins()`, `getPrintOptions()`, `getHeaderFooter()` and `getPrintTitles()` (`null` when none is set). In Python they are `get_page_setup()`, `get_page_margins()`, `get_print_options()`, `get_header_footer()` and `get_print_titles()`.

`ws.listRowBreaks()` and `ws.listColumnBreaks()` list the breaks as `{ row, first, last, manual }` and `{ col, first, last, manual }`, where `first` and `last` are the span the break covers. `clearBreaks()` removes them all (Python `list_row_breaks()`, `list_column_breaks()`, `clear_breaks()`).

The raw XML of the worksheet elements the typed setters cover has matching readers on `ws.ooxml`: `getPageMarginsXml()`, `getPrintOptionsXml()`, `getHeaderFooterXml()` and `getSheetPrXml()`, each `null` when the element is absent, with `set…Xml()` writers (Python `get_page_margins_xml()` and so on).

## Pagination

`ws.getPagination()` returns the declared print areas, physical page count, paper, margins (in inches, `leftIn` and so on), printable rectangle, scale (`scalePct`, a percentage), page order, print titles, each page layout, and whether each break is manual. If no print area is declared, `printArea` stays empty while pagination falls back to the used range.

Configure the inputs with these members:

| Member | Sets |
| --- | --- |
| `ws.updatePageSetup`, `updatePageMargins` | Page setup and margins |
| `setPrintArea` | The print area; `ws.getPrintArea()` returns `null` when none is declared |
| `setPrintTitles` | Print titles: each axis of `{ rows, columns }` is a span such as `{ first: 0, last: 1 }`, a span string such as `'1:2'` or `'A:B'`, or `null` for no repeat (Python `PrintTitlesInput`) |
| `setRowBreak`, `setColumnBreak` | Breaks; a `null` argument removes a break, and `clearBreaks` removes them all |

`getPageSetup`, `getPageMargins`, `getPrintOptions`, `getHeaderFooter`, `getPrintTitles`, `listRowBreaks` and `listColumnBreaks` read the settings back, as [Author worksheet print settings](#author-worksheet-print-settings) describes.

The C layer exposes the same model through `fm_sheet_paginate` and the `fm_pagination_*` readers. Geometry, view, theme, and style calls are `fm_sheet_*`, `fm_workbook_get_theme_*`, `fm_workbook_reset_theme`, `fm_workbook_resolve_color`, and `fm_sheet_get_effective_style` in `src/c_api/formulon_c.h`.

::: code-group

```js run [JavaScript]
import createFormulon, { GeometryMode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setNumber('A1', 123.45)
const text = ws.getDisplayText('A1')
const rect = ws.getCellRectPt({ firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }, GeometryMode.Display)
const theme = wb.getThemeColors()
const pages = ws.getPagination()
console.log(text.text, rect.widthPt, theme.colors.length, pages.pageCount) // 123.45 48 12 1
```

```python run [Python]
from formulon import CellRect, GeometryMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_number('A1', 123.45)
    text = ws.get_display_text('A1')
    rect = ws.get_cell_rect_pt(CellRect(0, 0, 0, 0), GeometryMode.DISPLAY)
    theme = wb.get_theme_colors()
    pages = ws.get_pagination()
    print(text.text, rect.width_pt, len(theme.colors), pages.page_count)  # 123.45 48.0 12 1
```

:::

The Python `Workbook` context manager closes the handle and raises `FormulonError` for host-side failures. JavaScript releases the handle with `dispose()` or a `using` declaration, and every failed call throws `FormulonError`. Image or chart rendering remains the caller's responsibility.

### Pagination {#pagination-result}

`ws.getPagination()` resolves the print area, automatic and manual page breaks, and the physical page count:

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10]])
ws.setPrintArea('A1:B2')
const result = ws.getPagination()
console.log(result.pageCount, result.printArea.length, result.rowBreaks, result.columnBreaks) // 1 1 [] []
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B2"] = [["Region", "Sales"], ["East", 10]]
    ws.set_print_area("A1:B2")
    result = ws.get_pagination()
    print(result.page_count, len(result.print_area), result.row_breaks, result.column_breaks)  # 1 1 [] []
```

```sh [CLI]
formulon paginate --sheet 0 input.xlsx
```

:::

Coordinates in the result are zero-based, and print-area bounds are inclusive. The result also reports paper, margins, printable area, scale, page order, print titles, per-page layouts, and manual-break flags. See [Geometry](#geometry) for units and layout behavior.
