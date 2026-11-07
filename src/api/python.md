---
description: 'Reference for the formulon Python package: the Workbook and Sheet classes, Value and ValueKind, FormulonError, enums, and every method, running on wasmtime.'
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# Python API

The Python package exposes a Pythonic wrapper over the Formulon C ABI compiled to `formulon_capi.wasm`. The published wheel is `py3-none-any`; `pip` installs `wasmtime` as the platform runtime.

::: info Glossary: py3-none-any wheel
A Python wheel with no Python ABI tag, no platform tag, and no native code. It supports CPython 3.9 and later where a compatible `wasmtime` wheel is available. The platform-specific runtime is supplied by `wasmtime`, not by `formulon`.
:::

## Top-level API

The module functions (`formulon.evaluate_formula`, `formulon.get_version`, `formulon.get_status_name`, `formulon.set_log_min_level`, the profile, function-catalog and `formulon.get_image_info` helpers, and `formulon.merge_function_metadata`) are listed with the workbook and sheet methods under [Functions and methods](#functions-and-methods). `formulon.__version__` is the installed package version. `set_log_min_level()` is process-wide: the default `LogLevel.OFF` is silent, `WARN` or below writes one JSON record per line to stderr, and Python has no log-sink callback. The main types are `Workbook`, `Sheet`, the `Value` record with its `ValueKind` enum, and `FormulonError` for host-side failures.

The package also exports the binding enums and the dataclass records used by workbook and sheet methods (`Cell`, `Comment`, `ConditionalFormat`, `DataValidation`, `Pagination`, `PivotLayout`, `ThemeFonts`, and others; `formulon.__all__` lists them):

| Area | Enums |
| --- | --- |
| Values and status | `ErrorCode` (`NULL = 0`, `DIV0 = 1`, … `UNKNOWN = 16`; `ErrorCode.DIV0.display_name` is `#DIV/0!`), `StatusCode` (the `code` of a `FormulonError`) |
| Geometry and display | `GeometryMode` (`DISPLAY = 0`, `PRINT = 1`), `DisplayStatus` (`OK = 0`, `OVERFLOW = 1`, `INVALID_FORMAT = 2`) |
| AutoFilter | `FilterKind`, `FilterOperator`, `DynamicFilterType`, `SortBy`, `SortMethod`, `DateTimeGrouping` |
| Validation | `ValidationErrorStyle` (`STOP = 0`, `WARNING = 1`, `INFORMATION = 2`) |
| Themes and styles | `ColorContext`, `ColorResolution`, `ThemeSource`, `EffectiveStyleSource` |
| Images and drawings | `ImageFormat`, `DrawingObjectKind`, `AnchorKind`, `AnchorEditAs` |
| PivotTables | `PivotAxis`, `PivotAggregation`, `PivotShowValuesAs`, `PivotFilterType`, `PivotFilterValueKind`, `PivotDatePeriod`, `PivotCalendar`, `PivotSortOrder`, `PivotReportLayout`, `PivotCellKind` |
| Text collation | `CollationStrength` (`COMPARE = 0`, `DYNAMIC = 1`, `CLASSIC_EXACT = 2`) |
| Workbook state | `CalcMode`, `RefMode`, `SheetVisibility`, `WorkbookFormat`, `ExternalLinkKind` |
| Logging | `LogLevel` (`DEBUG = 0`, `INFO = 1`, `WARN = 2`, `ERROR = 3`, `OFF = 4`) |

The function catalog is split by responsibility. `formulon.get_function_metadata(name)` returns structural fields only (canonical name, arity, availability); the human-readable signature and description are `None`. Use the profile-based helpers for Excel display names and formula text, and use `formulon.merge_function_metadata()` with a host-owned BCP-47 UI locale for translated descriptions.

## Workbook

```python
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_formula("A1", "=SUM(1,2,3)")
    wb.recalc()
    print(ws.get_value("A1").to_python())  # 6.0
```

`create_default()` builds the ordinary one-sheet workbook with Calibri 11. `create_for_profile(profile_id)` records the selected profile and applies its new-workbook defaults: body and optional phonetic fonts, the localized `Normal` style and first-sheet names, cell-xf alignment, phonetic settings, page margins, and the Mac row-height and base-column-width values. It writes no theme part, so a fresh workbook reads as using the default Office theme; Windows row and column metrics use the engine defaults. `Workbook.load(source)` takes `bytes`, a file path, or a binary stream and detects the `.xlsx` or `.xlsb` container from the bytes. `Workbook()` itself raises `TypeError`.

## Sheets {#sheets-and-handles}

The workbook-wide operations are on `Workbook`; every operation that targets one sheet is on its `Sheet` handle. Each name in the generated tables below starts with the object it is called on: `formulon.` for module functions, `Workbook.` for the factories, `wb.` for `Workbook` instance methods, `ws.` for `Sheet` instance methods, and `table.`, `pivot.`, `cache.`, `drawing.`, `picture.`, `chart.`, `shape.` and `slicer.` for the handle classes.

| Object | How to get it | Holds |
| --- | --- | --- |
| `formulon` (module) | `import formulon` | Evaluation of one formula, version and logging, the function catalog, profile helpers, text comparison, image info |
| `wb` (`Workbook`) | `Workbook.create_default()`, `create_empty()`, `create_for_profile(id)`, `load(source)` | Save, recalculation and calculation settings, profile, sheet management, defined names, tables, cell styles, themes, people, pivot caches |
| `ws` (`Sheet`) | `wb[key]`, `wb.sheet(key)`, `wb.list_sheets()`, `wb.add_sheet(name)`, `wb.copy_sheet(...)`, `wb.get_active_sheet()`, `for ws in wb` | Cells and formulas, cell formats, evaluation, structural edits, rows and columns, view, print settings, merges, comments, validation, conditional formats, and the lookups and `add_*` / `remove_*` / `list_*` calls for drawings, charts and PivotTables |
| `table`, `pivot`, `cache`, `drawing`, `picture`, `chart`, `shape`, `slicer` | `wb.table(ref)`, `ws.pivot(ref)`, `wb.pivot_cache(id)`, `ws.drawing(id)`, `ws.picture(id)`, `ws.chart(id)`, `ws.shape(id)`, `ws.slicer(id)`, the `list_*` calls, and the object returned by each `add_*` | Everything that acts on one table, pivot, pivot cache or drawing object; see [Handle classes](#handle-classes) |

Sheet operations take no sheet argument, and rows and columns are 0-based. A method with a cell argument takes `(row, col)` or one A1 string:

```python
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]  # by index; wb["Sheet1"] and wb.sheet("Sheet1") also work
    ws.set_value("A1", 2)
    ws.set_value("A2", 3)
    ws.set_formula("A3", "=SUM(A1:A2)")
    wb.recalc()
    print(ws.get_value("A3").to_python(), ws[2, 0], ws.name, ws.index)  # 5.0 5.0 Sheet1 0
```

`wb[key]` and `wb.sheet(key)` take a sheet name (matched case-insensitively), a 0-based index, or a `Sheet`. `len(wb)` is the sheet count, and iterating a workbook yields the handles in sheet order. The workbook keeps one handle per sheet, so `wb[0] is wb["Sheet1"]`. A handle follows its sheet through `add_sheet`, `copy_sheet`, `Sheet.move`, `Sheet.rename`, and `remove_sheet`. After `remove_sheet`, every operation on that handle raises `NotFoundError`; after `close()`, every operation raises `WorkbookClosedError`. `ws["A1"]` and `ws[row, col]` return the cell's native value (`ws.get_value(...).to_python()`), and `ws["A1"] = value` and `ws[row, col] = value` write it with the `set_value` rules. A range key (`ws["A1:B2"]`) raises `InvalidArgumentError`, and an integer or a slice key raises `TypeError`; use `get_values()` for a block.

### A1 addresses and block access {#a1}

Every method with a cell argument takes either `(row, col)` or one A1 string (`ws.set_number("A1", 5)`, `ws.evaluate_cf_formula("B2", "A1", "=TRUE")`). A method with two cell pairs takes both as coordinates or both as A1; mixing the forms raises `TypeError`. The coordinates are positional only: `row=` and `col=` are not accepted, while the arguments after them can be passed by keyword (`ws.set_value("A1", value=1)`). A string with a sheet prefix, a range where one cell is expected, or text that is not an address (`"Sheet1!A1"`, `"A1:B2"`, `""`) raises `InvalidArgumentError`. A rectangle argument takes `"A1:B2"` as well as a `CellRect`.

`ws.get_values(range)` returns the rows of a block as a list of lists of `Value`, with a blank `Value` for an empty cell and spilled values included; a range of more than 4,194,304 cells raises `InvalidArgumentError`. `ws.set_values(a1, values)` (or `set_values(row, col, values)`) writes a rectangular sequence of rows with the `set_value` rules: `None` is a blank, and text that starts with `=` stays text. Every element and the shape are validated before the first cell is written; a write the engine itself refuses part-way leaves the earlier cells in place. `ws.list_cells(range=None)` returns only the cells that hold a value, as `Cell` records.

```python
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [[1, "x"], [True, None]])
    print([[v.kind.name for v in row] for row in ws.get_values("A1:B2")])
    # [['NUMBER', 'TEXT'], ['BOOL', 'BLANK']]
```

### Recalculation and reads {#dirty}

Recalculation stays explicit. A read (`get_value`, `get_values`, `get_display_text`) returns the value as of the last full `recalc()`. `wb.has_dirty_cells()` is `True` while edits have been made since then: a workbook that has formulas reports `True` right after `load()`, and a new or value-only workbook reports `False`. `recalc_viewport` computes the cells in view but does not clear the flag, and a volatile function such as `NOW()` does not set it.

```python
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_value("A1", 1)
    ws.set_formula("B1", "A1+1")
    print(wb.has_dirty_cells())  # True
    wb.recalc()
    print(wb.has_dirty_cells(), ws["B1"])  # False 2.0
```

### Partial updates, lists and names {#patches}

A partial update takes keyword-only arguments that default to `formulon.UNCHANGED`: an omitted argument keeps its value, and `None` clears one that can be cleared. These methods work that way: `ws.set_view`, `pivot.update_field`, `pivot.update_item`, `pivot.set_style_info`, `ws.set_print_options`, `ws.set_header_footer`, `chart.set_legend`, `table.update`, `pivot.set_options`, `ws.set_format_defaults`, `wb.set_iterative`, `cache.set_options`, `ws.update_sparkline_group`, `ws.update_protected_range`, `shape.update`, and `slicer.update`. `chart.set_legend(None)` removes the legend. The rules behind this are on [API conventions](/start/api-rules).

```python
ws.set_view(zoom_scale=125, show_grid_lines=False)  # other view fields keep their values
```

A collection is read with one `list_*` method that returns a fresh list: `list_fonts()`, `list_fills()`, `list_borders()`, `list_cell_xfs()`, `list_cell_style_xfs()`, `list_dxfs()`, `ws.list_pivots()` (handles), `pivot.list_field_items(field)`, `cache.list_fields()`, `cache.list_field_shared_items(field)`, and `ws.list_cells()`. There are no count-and-index pairs; only `cache.get_record_count` remains.

A table, pivot, conditional-format rule, or protected range is addressed by number or by name: `ws.remove_pivot("Pivot1")`, `wb.remove_table("Sales")`. A table matches on `display_name`, a conditional-format rule on its id. A string that looks like a number is still a name, and a `bool` raises `TypeError`. The first match wins; no match raises `NotFoundError`, and a number out of range `IndexOutOfRangeError`.

## Profile helpers

Profile and formula-text helpers are workbook-independent module functions and take the full profile id:

```python
import formulon

profile = "mac-365-de_DE"
shown = formulon.localize_formula("=SUM(1.5,TRUE)", profile)
stored = formulon.canonicalize_formula(shown, profile)
facts = formulon.get_locale_facts(profile)
print(shown, stored, facts.decimal_separator, facts.true_name)
```

`localize_function_name()` / `canonicalize_function_name()` map one function name. `localize_formula()` rewrites function names, list and array separators, decimal points, Boolean names, and error names while preserving strings, quoted sheet names, external qualifiers, and structured-reference brackets. `canonicalize_formula()` reverses that text rewrite. These helpers use the full profile id, not a numeric locale code, and they do not validate or install a formula. The profile catalog has 28 ids; locale facts are measured for every `mac-*` profile and `win-365-ja_JP`, while the other 13 Windows profiles use estimated locale data. `LocaleFacts.collation_measured` is separate and is true only for `mac-*` profiles. A workbook's own profile is set with `wb.set_excel_profile_id()`.

`formulon.compare_text(a, b, strength, profile_id)` returns `-1`, `0`, or `1`. `formulon.get_collation_classes(values, strength, profile_id)` returns `CollationClasses(class_ids, class_count)`: one dense id per `Value`, ascending in SORT order and meaningful only within that call. [Text collation](/compatibility/text-collation) defines each `CollationStrength` fold and the class rules.

```python
import formulon
from formulon import CollationStrength, Value, ValueKind

profile = "mac-365-en_US"
order = formulon.compare_text("a", "b", CollationStrength.COMPARE, profile)
values = [Value(kind=ValueKind.TEXT, text="A"), Value(kind=ValueKind.TEXT, text="a")]
classes = formulon.get_collation_classes(values, CollationStrength.DYNAMIC, profile)
print(order, classes.class_ids, classes.class_count)
```

## Functions and methods

Generated from the Python sources of the package (`formulon/__init__.py`, `workbook.py`, `sheet.py`, `table.py`, `pivot.py`, `pivot_cache.py`, `drawing.py`, `metadata.py`): signatures come from the annotated `def`s and summaries from the docstrings. Names starting with `formulon.` are module functions, names starting with `Workbook.` are class or static methods, names starting with `wb.` are `Workbook` instance methods, names starting with `ws.` are `Sheet` instance methods, and names starting with `table.`, `pivot.`, `cache.`, `drawing.`, `picture.`, `chart.`, `shape.` or `slicer.` are the members of that handle class; `closed`, `workbook`, `index`, and `name` are properties. A function with overloads is listed once per overload. A summary is the first sentence of the docstring. `Workbook` is also a context manager: leaving the `with` block calls `close()`.

::: info Reference source
These tables are generated from the core source for documentation target {{ reference.version }}. The <a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">source commit</a> is pinned so WASM, Python, and C declarations describe the same revision. Demos use published packages and display their runtime version separately.
:::

### Library, diagnostics and logging {#library}

<ApiReferenceTable surface="python" family="library" />

### Workbook lifecycle and I/O {#lifecycle}

<ApiReferenceTable surface="python" family="lifecycle" />

### Sheets and structure {#sheets}

<ApiReferenceTable surface="python" family="sheets" />

### Cells {#cells}

<ApiReferenceTable surface="python" family="cells" />

### Recalculation {#calculation}

<ApiReferenceTable surface="python" family="calculation" />

### Read-only evaluation {#evaluation}

<ApiReferenceTable surface="python" family="evaluation" />

### Profiles, locale and text {#profiles}

<ApiReferenceTable surface="python" family="profiles" />

### Defined names {#names}

<ApiReferenceTable surface="python" family="names" />

### Tables {#tables}

<ApiReferenceTable surface="python" family="tables" />

### Dependencies, spills and external links {#dependencies}

<ApiReferenceTable surface="python" family="dependencies" />

### Sheet view and protection {#view}

<ApiReferenceTable surface="python" family="view" />

### Rows, columns and geometry {#rows-columns}

<ApiReferenceTable surface="python" family="rows-columns" />

### Display text {#display}

<ApiReferenceTable surface="python" family="display" />

### Styles {#styles}

<ApiReferenceTable surface="python" family="styles" />

### Themes and colors {#themes}

<ApiReferenceTable surface="python" family="themes" />

### Merges {#merges}

<ApiReferenceTable surface="python" family="merges" />

### Comments and hyperlinks {#comments-links}

<ApiReferenceTable surface="python" family="comments-links" />

### Threaded comments and persons {#threaded-comments}

<ApiReferenceTable surface="python" family="threaded-comments" />

### AutoFilter {#filters}

<ApiReferenceTable surface="python" family="filters" />

### Data validation {#validation}

<ApiReferenceTable surface="python" family="validation" />

### Conditional formats {#conditional-formats}

<ApiReferenceTable surface="python" family="conditional-formats" />

### Images and drawings {#images}

<ApiReferenceTable surface="python" family="images" />

### Charts {#charts}

<ApiReferenceTable surface="python" family="charts" />

### Print settings and pagination {#print}

<ApiReferenceTable surface="python" family="print" />

### PivotTables {#pivots}

<ApiReferenceTable surface="python" family="pivots" />

### Pivot caches {#pivot-caches}

<ApiReferenceTable surface="python" family="pivot-caches" />

### Handle classes {#handle-classes}

A table, PivotTable, pivot cache or drawing object is a handle that stays on its object while others are added and removed; the parent keeps `add_*`, `remove_*`, `list_*` and the lookup, and every `add_*` returns the handle. Each name below starts with the variable the class is conventionally bound to. `Picture`, `Chart`, `Shape` and `Slicer` also have the members of `Drawing`, which are listed once under `Drawing`.

#### Table {#table-handle}

<ApiReferenceTable surface="python" family="table" />

#### Pivot {#pivot-handle}

<ApiReferenceTable surface="python" family="pivot" />

#### PivotCache {#pivot-cache-handle}

<ApiReferenceTable surface="python" family="pivot-cache" />

#### Drawing {#drawing-handle}

<ApiReferenceTable surface="python" family="drawing" />

#### Picture {#picture-handle}

`Picture` also has the members of `Drawing`.

<ApiReferenceTable surface="python" family="picture" />

#### Chart {#chart-handle}

`Chart` also has the members of `Drawing`.

<ApiReferenceTable surface="python" family="chart" />

#### Shape {#shape-handle}

`Shape` also has the members of `Drawing`.

<ApiReferenceTable surface="python" family="shape" />

#### Slicer {#slicer-handle}

`Slicer` also has the members of `Drawing`.

<ApiReferenceTable surface="python" family="slicer" />

## Method notes

`CellStyle` is the named-style record used by `wb.set_cell_style()` and `wb.get_cell_style()`. Its fields are `name`, `xf_id`, `builtin_id`, `i_level`, `hidden`, and `custom_builtin`; `name` and `xf_id` are required, while the other fields use their dataclass defaults. Leave `builtin_id` at its default for a custom style. The `xf_id` points into the named-style XF table, not the per-cell XF table.

Row and column styles, `ws.clear_cell_xf_index()` versus `ws.set_cell_xf_index(..., 0)`, and the `ws.get_range_style_bases()` → `ws.remap_range_style()` edit with its `ws.snapshot_range_style()` / `ws.restore_range_style()` undo capture follow [Workbook operations](/workbook/operations). `wb.get_theme_fonts()` returns the four theme typefaces, and `wb.get_theme_script_font(major=..., script=...)` / `wb.set_theme_script_font()` read and write one script entry; the script-font rules are in [Presentation and geometry](/workbook/presentation).

`ws.evaluate_formula(row, col, formula)` evaluates a formula read-only and returns one `Value` (an array result is reduced to its top-left element), `ws.evaluate_formula_array(row, col, formula)` returns the whole result as a list of rows of `Value`, and `ws.evaluate_cf_formula(row, col, anchor_row, anchor_col, formula)` evaluates a conditional-format predicate and returns a `bool`. Each also takes A1 strings in place of the coordinates.

`wb.get_iterative()` returns `IterativeSettings(enabled, max_iterations, max_change)`; the engine caps `max_iterations` at `32767` and reports the capped value. `wb.set_iterative(enabled=..., max_iterations=..., max_change=...)` takes keyword arguments, and an argument left out keeps its stored value.

`wb.set_calc_mode(mode)` takes a `CalcMode`, a setting saved in the file; the engine recalculates only when `recalc()` is called, `AUTO` included. With `AUTO_NO_TABLE`, `recalc()` skips data-table results until `wb.recalc_data_tables()` runs. `get_full_precision()`, `get_calc_on_save()`, `get_ref_mode()`, and `get_date1904()` read the corresponding `<calcPr>` and `<workbookPr>` settings, and each has a `set_` counterpart. Other `<calcPr>` attributes are kept across a resave.

`wb.get_active_sheet()` / `wb.set_active_sheet(sheet)` read and write the active tab and return or take `Sheet` handles; setting it makes the sheet the only tab-selected one and rejects a hidden sheet. Hiding or removing the active sheet activates the next visible sheet to the right, otherwise the nearest visible one on the left. `ws.set_view(...)` writes any of the `SheetView` fields by keyword (`top_left_row` / `top_left_col` and `pane_top_left_row` / `pane_top_left_col` for the scroll origins, `split_x` / `split_y` in twips, `freeze_rows` / `freeze_cols`, the `show_*` flags, `zoom_scale`, `view_mode`, `right_to_left`, `tab_selected`, `visibility`), and `ws.get_view()` returns the whole record. A freeze and a split are exclusive: setting both raises `TypeError`, a split replaces a freeze and the other way round, and `0` removes either. The arguments are checked against the merged state before anything is written; a failure the engine reports part-way leaves the fields it already applied. `ws.get_selection()` / `ws.set_selection()` address the selection of the active pane.

`ws.set_row_collapsed()` and `ws.set_column_collapsed()` set the outline `collapsed` flag that `list_row_overrides()` and `list_column_overrides()` report. An outline level above 7 raises `FormulonError`.

`ws.add_data_table(rect, row_input=..., col_input=...)`, `ws.get_data_table(row, col)`, and `ws.remove_data_table(row, col)` manage What-If data tables (`<f t="dataTable">`). `recalc()` fills one-variable (column or row input) and two-variable tables by substituting each value into the input cells, recalculating the cells that read them, and restoring the inputs. Writing into a result cell raises `FormulonError`, as does a row or column insert or delete that cuts through the table or its header row and column (`StatusCode.PRECONDITION_FAILED`). Result cells report `=TABLE(row_input,col_input)` through the formula getters, `FORMULATEXT` returns `{=TABLE(...)}`, and `ISFORMULA` is TRUE.

`ws.list_shapes()`, `ws.add_shape()`, `shape.update()`, and `ws.remove_drawing()` cover the shapes, text boxes, connectors, and groups of a sheet's drawing. An update rewrites only the fields it names and keeps the rest of the shape's XML. A shape the record cannot express is listed with `ShapePaint.OTHER` or empty fields and passes through a save unchanged.

`ws.list_sparkline_groups()`, `ws.add_sparkline_group()`, `ws.update_sparkline_group()`, and `ws.remove_sparkline_group()` manage the `x14:sparklineGroups` of a sheet. An update keeps attributes and children outside the record; the group's `sparklines` replace the stored ones.

`ws.list_slicers()`, `ws.add_slicer(table, column, ...)`, `slicer.update()`, and `ws.remove_drawing()` manage table slicers; `table` is an index or a `display_name` and the table may live on another sheet. Adding one creates the slicer part, its cache, the extension entries, the defined name, and the drawing frame. Removing a slicer also removes its cache once no other slicer uses it. Removing a table or a sheet removes the slicers bound to it. Slicers over a pivot cache pass through untouched and are not listed.

`wb.get_workbook_protection()` / `wb.set_workbook_protection()` read and write `<workbookProtection>`, and `ws.list_protected_ranges()`, `ws.add_protected_range()`, `ws.update_protected_range()`, and `ws.remove_protected_range()` manage a sheet's `<protectedRange>` entries. Password hashes are stored as the host computes them. Neither protection is enforced on cell edits.

`table.update(name=..., display_name=...)` renames a table and rewrites structured references to it in cells, defined names, conditional formats, data validations, calculated-column and totals-row formulas, and chart series; a pivot cache sourced from the table follows. The same call sets the style name and the first-column, last-column, row-stripe, and column-stripe toggles, and `table.set_column_totals()` sets one column's totals function, label, and formula. Turning the totals row on writes each column's totals cell. `wb.get_table_style()`, `wb.set_table_style()`, `wb.remove_table_style()`, `wb.get_table_style_defaults()`, and `wb.set_table_style_defaults()` manage custom `<tableStyles>` and the default table and PivotTable style names; `pivot.get_style_info()` / `pivot.set_style_info(...)` read and write a PivotTable's style. `wb.set_defined_name(DefinedNameInput(...))` adds a name or replaces every attribute of the existing one in the same scope, so an omitted comment or hidden flag returns to its default.

`ws.get_comment_visible()` / `ws.set_comment_visible()` read and write whether a legacy note is shown. `ws.get_cell_show_phonetic()` / `ws.set_cell_show_phonetic()` read and write the per-cell Show Phonetic flag; saved files carry it on constants and blanks only, not on formula cells.

`wb.add_sheet()` and `ws.rename()` raise `FormulonError` with `StatusCode.INVALID_SHEET_NAME` for an empty name, a name over 31 UTF-16 units, one with `: \ / ? * [ ]`, one that begins or ends with an apostrophe, and one that matches another sheet's name under case folding. Under the `win-*` profiles, the default included, `History` in any case is refused as well; `mac-*` profiles accept it. Hiding or removing the only visible sheet raises `FormulonError`, as does a row or column insert or delete that cuts through a data table, a legacy array block, or a PivotTable, or would push one of them or a table past the grid edge.

`ws.set_view(visibility=...)` accepts `SheetVisibility.VISIBLE`, `HIDDEN`, or `VERY_HIDDEN`, and `ws.get_view().visibility` returns the resolved three-state value. `ws.set_range_xf_index()` applies one style XF index over an inclusive rectangle and materializes missing cells as styled blanks.

`wb.add_table(range=..., name=..., columns=[...])` needs `columns` matching the width of the range; the caller still writes the header cells. `table.update()` keeps fields it is not given, and an existing table AutoFilter keeps its criteria and extensions when its range is retargeted. `ws.get_auto_filter_xml()` / `ws.set_auto_filter_xml()` read and write the worksheet AutoFilter as a complete opaque `<autoFilter>` fragment; an empty string removes it. Row and column inserts and deletes move an AutoFilter's `ref` and its modeled criteria and sort offsets with the cells; worksheet XML that stays opaque is preserved byte-for-byte.

`ws.add_hyperlink_range()` adds one hyperlink over an inclusive rectangle; read-back `Hyperlink` values include `last_row` and `last_col`. A `DataValidationInput` with omitted `allow_blank` defaults to `False`; pass `allow_blank=True` to accept empty cells.

Conditional formats carry visual payloads as `ColorScale`, `DataBar`, and `IconSet`. `DataBar` exposes the `x14` controls `gradient`, `axis_position` (`0` automatic, `1` middle, `2` none), `negative_fill`, `border`, `negative_border`, `axis_color`, and `direction` (`0` context, `1` left-to-right, `2` right-to-left); omitted values use the model defaults and survive save and load.

A newly created pivot cache has no worksheet source until one is set, for example `cache.set_worksheet_source(ref="A1:C10", sheet="Data")`. Loaded caches keep their source metadata, which may describe a non-worksheet or external source. `pivot.add_field_shared_item()` addresses a manual-filter item by cache shared-item index, which is the only way to name the blank member; an empty label passed to `pivot.add_field_item()` cannot.

`ws.get_cells_in_range(cell_range, cursor=None, limit=None)` returns a `CellsInRange` with `cells` and `next_cursor`, in row-major order. Each `Cell` has `row`, `col`, `formula`, and `value`. Pass `next_cursor` into the next call until it is `None`; an omitted or zero `limit` uses the 65,536-cell maximum. Formula cells, non-blank values, and spill phantoms are included, while styled blanks are not. `ws.get_invalid_cells()` follows the same paging contract.

Geometry methods accept `GeometryMode.DISPLAY` for the 96-DPI screen model or `GeometryMode.PRINT` for the DPI-stable pagination model. `ws.get_display_text()` and `wb.format_value()` return `DisplayStatus.OVERFLOW` with `########` when a value is outside the format's representable range, and `DisplayStatus.INVALID_FORMAT` when the format code is malformed; malformed formats fall back to General rendering.

`formulon.get_image_info(data)` reads PNG, JPEG, GIF, or BMP dimensions without changing the workbook. `ws.list_drawings()` returns the anchored objects in document order as `Drawing` handles; `picture.get_properties()` copies picture bytes, `ws.add_picture()` preserves existing drawing content, and `ws.remove_drawing()` removes a picture, chart, shape or slicer frame and releases its media when no other object references it. Threaded-comment methods include replies, and `wb.list_people()` and the other person methods keep the person list; removing a person fails while a comment or mention still refers to that person.

AutoFilter criteria are stored separately from row visibility. Use `ws.evaluate_auto_filter()` to inspect matches and `ws.apply_auto_filter()` to update hidden rows; `ws.clear_auto_filter()` removes criteria while retaining the AutoFilter range. `ws.validate_value()` checks a proposed value without storing it, and `ws.get_invalid_cells()` enumerates existing violations.

`ws.get_pagination()` returns a `Pagination` with `page_count`, `print_area`, `row_breaks`, `column_breaks`, `paper`, `margins`, `printable`, `scale`, `page_order`, `print_titles`, `pages`, `row_break_manual`, and `column_break_manual`. `paper` reports point dimensions, orientation, and whether the stored paper code was known. `pages` lists physical pages in print order. A missing declared print area leaves `print_area` empty while pagination falls back to the used range (`ws.get_print_area()` returns `None`); the manual-break lists parallel their break lists.

`ws.set_formula()` rejects malformed formula text with `StatusCode.PARSER_UNEXPECTED_TOKEN` and leaves the previous formula and cached value unchanged. A malformed formula already stored in an XLSX or XLSB file remains loadable; after `recalc()` its cell value is `#NAME?`. The one-shot `formulon.evaluate_formula()` helper follows the ad-hoc path and returns `#NAME?` as a value for malformed input.

`ws.list_cells(range=None)` lists the cells that hold a value in row-major order, as `Cell` records: formula cells, non-blank values, and spill phantoms. Styled blanks are not listed. Unlike `ws.get_cells_in_range()` it has no cursor or limit; see [Inspect a range](/workbook/operations#inspect-a-range).

## Serialization diagnostics

`wb.save_with_diagnostics(format=...)` returns a `SaveDiagnostics` object with the saved `bytes` and counters for losses and deferred features observed by the writer. `wb.get_diagnostics()` returns a `ReadDiagnostics` object with the counters captured when the workbook was loaded. The counters have partial coverage: an all-zero result means that none of the documented losses occurred, not that the package was compared byte-for-byte or that no diagnostic event was logged.

| Result | Fields | Meaning |
| --- | --- | --- |
| `SaveDiagnostics` | `downgraded_formula_count` | Formula cells emitted as cached literals; always zero for XLSX. |
|  | `deferred_feature_count` | Sheet features not lowered to records; always zero for XLSX. |
|  | `dropped_part_count` | Passthrough parts dropped by either writer. |
|  | `dropped_relationship_count` | Relationships dropped because their target part was dropped; this can describe the same loss as `dropped_part_count`. |
|  | `renumbered_part_count` | Tables emitted under a writer-assigned part id; always zero for XLSB. |
| `ReadDiagnostics` | `undecoded_formula_count` | Stored formulas that could not be decoded; XLSB only. |
|  | `undecoded_defined_name_count` | Defined names skipped because they could not be decoded; XLSB only. |
|  | `undecoded_part_count` | XLSB package parts whose content type could not be resolved. |
|  | `skipped_feature_count` | OOXML presentation-overlay entries skipped because their references were unusable. |
|  | `unknown_content_type_count` | OOXML workbook parts with an unrecognised content type. |

```python
from formulon import Workbook, WorkbookFormat

with Workbook.create_default() as wb:
    saved = wb.save_with_diagnostics(format=WorkbookFormat.XLSB)
    print(len(saved.bytes), saved.downgraded_formula_count)
    with Workbook.load(saved.bytes) as loaded:
        print(loaded.get_diagnostics().undecoded_formula_count)
```

`dropped_part_count` and `dropped_relationship_count` can both increase for one dropped part; do not add them as a total number of lost objects.

`wb.save(dest=None, *, format=None)` returns the archive as `bytes` when `dest` is omitted; a path or a binary stream as `dest` receives the bytes instead and the call returns `None`. With `format` omitted, a path ending in `.xlsb` (any case) writes XLSB and every other destination, a stream or no `dest` included, writes XLSX; the extension chooses only the container. An explicit `format` that contradicts a `.xlsx` or `.xlsb` extension raises `InvalidArgumentError`. `wb.save_with_diagnostics(dest=None, *, format=None)` follows the same rule and always returns the written bytes in `SaveDiagnostics.bytes`, even when `dest` is given.

## Pinned clock

`NOW()`, `TODAY()`, and pivot relative-period filters read the host clock when the workbook is unpinned. Pin the workbook to one local civil-time reading when those results must agree within a recalculation or be reproducible across hosts:

```python
import datetime
from formulon import Workbook

with Workbook.create_default() as wb:
    wb.set_pinned_now(datetime.datetime(2026, 8, 19, 12, 0, 0))
    print(wb.get_pinned_now())  # 2026-08-19 12:00:00
    wb.recalc()
    wb.set_pinned_now(None)  # follow the host clock again
```

`get_pinned_now()` returns a naive `datetime.datetime`, or `None` when the workbook follows the host clock. `set_pinned_now()` requires a naive `datetime.datetime`: a `date` raises `TypeError`, and a value with a time zone raises `ValueError`. It validates `year` 1900–9999 and raises `InvalidArgumentError` for a value outside that range; fractions of a second are dropped. The value is a local wall-clock reading, not a timestamp, so it has no timezone interpretation. Setting or clearing the pin does not recalculate cached formula values; call `recalc()` explicitly. The pin is workbook model state, not file state: saving does not record it, and a reloaded workbook is unpinned.

## Values

`Value.to_python()` converts blank, number, boolean, and text values into natural Python types (`None`, `float`, `bool`, `str`). Error, array, ref, and lambda values return the `Value` wrapper so callers can inspect `kind` and payload fields.

```python
import formulon
from formulon import ValueKind

value = ws.get_value("A1")
if value.kind is ValueKind.NUMBER:
    print(value.number)
elif value.kind is ValueKind.ERROR:
    print(value.error_code.display_name)
```

`Value` validates its payload on construction. `kind` is coerced to `ValueKind`; a payload the kind does not take, or a missing one, raises `ValueError`, and a payload of the wrong type raises `TypeError`. `Value(ValueKind.NUMBER)` and `Value(ValueKind.BLANK, text="a")` therefore fail, and a `bool` is not accepted as a number.

Python's `Value` only carries `error_code` — there is no `error_text` field. Read `value.error_code.display_name` to get the Excel literal (`#DIV/0!`, `#VALUE!`, …); `ExcelError.__str__` gives the same text. An `ErrorCode` value outside the table raises `ValueError`.

## Error handling

`FormulonError` is a host-side failure: invalid bytes, an out-of-range index, malformed text passed to `ws.set_formula()`, use after `close()`, or an internal engine failure. It carries `code` (a `StatusCode`, for example `StatusCode.PARSER_UNEXPECTED_TOKEN`), `message`, and `context` (`key=value` pairs, empty when there are none). A failure with a dedicated status raises a subclass, so the builtin exceptions also catch it:

| Subclass | Also a | Raised for |
| --- | --- | --- |
| `InvalidArgumentError` | `ValueError` | `StatusCode.INVALID_ARGUMENT`, such as empty workbook bytes or an unknown profile id |
| `NotFoundError` | `KeyError` | A name or key that matches nothing, including a removed sheet's handle, a table, pivot, rule or protected-range name, and a missing id passed to `ws.chart()`, `ws.drawing()` or `ws.remove_drawing()` |
| `IndexOutOfRangeError` | `IndexError` | An index past the end of a collection, including a sheet index |
| `WorkbookClosedError` | `ValueError` | Any call on a closed workbook or on one of its `Sheet` handles and object handles |

An integer argument that is fractional or does not fit the C ABI's integer width, such as a negative row, raises `ValueError` before the engine is called; packed integer arguments are range-checked the same way. Excel cell errors are values, not exceptions:

```python
import formulon
from formulon import Workbook, ValueKind, FormulonError

try:
    with Workbook.load(blob) as wb:
        wb.recalc()
        v = wb[0].get_value("A1")
        if v.kind is ValueKind.ERROR:
            handle_cell_error(v)
except FormulonError as e:
    handle_host_failure(e)
```

## Read next

- [Workbook lifecycle](/workbook/lifecycle) — open / mutate / recalc / save.
- [Presentation and geometry](/workbook/presentation) — display text, themes, styles, dimensions, and pagination.
- [Filters and validation](/workbook/filters-validation) — AutoFilter state and proposed-value checks.
- [Comments and images](/workbook/comments-images) — threaded comments, persons, drawing objects, and pictures.
- [Python batch recalculation](/scenarios/python-batch) — end-to-end pipeline.
