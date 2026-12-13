---
outline: [2, 3]
description: 'Reference for the formulon Python package: the Workbook and Sheet classes, Value and ValueKind, FormulonError, enums, and every method, running on wasmtime.'
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# Python API

The Python package exposes a Pythonic wrapper over the Formulon C ABI compiled to `formulon_capi.wasm`. The published wheel is `py3-none-any`; `pip` installs `wasmtime` as the platform runtime.

::: info Glossary: py3-none-any wheel
A Python wheel with no Python ABI tag, no platform tag, and no native code. It supports CPython 3.10 and later where a compatible `wasmtime` wheel is available. The platform-specific runtime is supplied by `wasmtime`, not by `formulon`.
:::

## Top-level API

The module functions (`formulon.evaluate_formula`, `formulon.get_version`, `formulon.enum_name`, `formulon.set_log_min_level`, the profile, function-catalog and `formulon.get_image_info` helpers, and `formulon.merge_function_metadata`) are listed with the workbook and sheet methods under [Functions and methods](#functions-and-methods). `formulon.__version__` is the installed package version.

`set_log_min_level()` is process-wide: the default `LogLevel.OFF` is silent, `WARN` or below writes one JSON record per line to stderr, and Python has no log-sink callback.

The main types are:

- `Workbook` and `Sheet`
- `ExcelError` for Excel cell errors
- the `Value` record with its `ValueKind` enum for tagged reads
- `FormulonError` for host-side failures

The process runs one WebAssembly instance. Calls into it are serialized, so threads do not run workbook code in parallel; memory the instance grew is not returned while the process lives; the instance has a 32-bit address space; and a trap makes every open workbook unusable, so start a new process. For parallel work, use `multiprocessing` and give each process its own workbooks.

`formulon.enum_name(table, value)` returns the member name for an ordinal (`enum_name(CfRuleType, 3)` is `'DATA_BAR'`) and `None` when the table has none.

The package also exports the binding enums and the dataclass records used by workbook and sheet methods (`RangeCell`, `Comment`, `ConditionalFormat`, `DataValidation`, `Pagination`, `PivotLayout`, `ThemeFonts`, and others; `formulon.__all__` lists them).

A method that creates or replaces a record takes a dataclass `*Input` (`ws.add_table(TableInput(...))`, `ws.add_chart(ChartInput(...))`, `ws.set_selection(SheetSelectionInput(...))`), and a setter also takes the record its getter returns.

The enums by area:

| Area | Enums |
| --- | --- |
| Values and status | `ColorKind`, `ParseErrorCode` (the `parse_error.code` of a syntax failure), `ErrorCode` (`NULL = 0`, `DIV0 = 1`, … `UNKNOWN = 16`; `ErrorCode.DIV0.display_name` is `#DIV/0!`), `StatusCode` (the `code` of a `FormulonError`) |
| Geometry and display | `GeometryMode` (`DISPLAY = 0`, `PRINT = 1`), `DisplayStatus` (`OK = 0`, `OVERFLOW = 1`, `INVALID_FORMAT = 2`) |
| AutoFilter | `FilterKind`, `ComparisonOperator` (shared with conditional formats and validation), `DynamicFilterType`, `SortBy`, `SortMethod`, `DateTimeGrouping` |
| Validation | `ValidationErrorStyle` (`STOP = 0`, `WARNING = 1`, `INFORMATION = 2`) |
| Conditional formats | `CfRuleType`, `DatePeriod`, `CfValueObjectType`, `IconSetName` |
| Data validation | `ValidationType` |
| Tables, charts and sparklines | `TableTotalsRowFunction`, `TableStyleElementType`, `ChartLegendPosition`, `ChartTickLabelPosition`, `ChartDomain`, `ChartPointState`, `BlanksAs` |
| Page setup and text | `PageOrder`, `PaperSize` (named paper codes; the field stays an `int`), `PhoneticType`, `PhoneticAlignment`, `WidthPlatform`, `FontScheme`, `FunctionAvailability` |
| Themes and styles | `ColorContext`, `ColorResolution`, `ThemeSource`, `EffectiveStyleSource` |
| Images and drawings | `ImageFormat`, `DrawingObjectKind`, `AnchorKind`, `AnchorEditAs` |
| PivotTables | `PivotAxis`, `PivotAggregation`, `PivotShowValuesAs`, `PivotFilterKind`, `PivotDatePeriod`, `PivotCalendar`, `PivotSortOrder`, `PivotReportLayout`, `PivotCellKind`, `PivotCellExpansion` |
| Text collation | `CollationStrength` (`COMPARE = 0`, `DYNAMIC = 1`, `CLASSIC_EXACT = 2`) |
| Workbook state | `CalcMode` (`AUTO` computes dirty cells before a read or save, `MANUAL` only on `recalc()`, `AUTO_NO_TABLE` is `AUTO` without data tables), `CompatibilityVersion`, `RefMode`, `SheetVisibility`, `WorkbookFormat`, `ExternalLinkKind` |
| Logging | `LogLevel` (`DEBUG = 0`, `INFO = 1`, `WARN = 2`, `ERROR = 3`, `OFF = 4`) |

The function catalog is split by responsibility. `formulon.get_function_metadata(name)` returns structural fields only (canonical name, arity, availability); the human-readable signature and description are `None`. Use the profile-based helpers for Excel display names and formula text, and use `formulon.merge_function_metadata()` with a host-owned BCP-47 UI locale for translated descriptions.

## Workbook

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_formula("A1", "=SUM(1,2,3)")
    print(ws["A1"])  # 6.0
```

`create_default()` builds the ordinary one-sheet workbook with Calibri 11.

`create_for_profile(profile_id)` records the selected profile and applies its new-workbook defaults:

- body and optional phonetic fonts
- the localized `Normal` style and first-sheet names
- cell-xf alignment
- phonetic settings
- page margins
- the Mac row-height and base-column-width values

It writes no theme part, so a fresh workbook reads as using the default Office theme. Under a Windows profile the new workbook states the default row height its Normal font takes at 100% display scaling, and the column metrics use the engine defaults.

`Workbook.load(source)` takes `bytes`, `bytearray` or `memoryview`, a file path (`str` or `os.PathLike`), or a binary stream, and detects the `.xlsx` or `.xlsb` container from the bytes. `profile_id=` loads it under a profile without making any formula stale.

| Condition | Result |
| --- | --- |
| Empty input to `Workbook.load` | `InvalidArgumentError` |
| Bytes that are not a workbook package | `InvalidFileError` |
| `Workbook()` itself | `TypeError` |

## Sheets {#sheets-and-handles}

The workbook-wide operations are on `Workbook`; every operation that targets one sheet is on its `Sheet` handle.

Each name in the generated tables below starts with the object it is called on:

| Prefix | Object |
| --- | --- |
| `formulon.` | Module functions |
| `Workbook.` | The factories |
| `wb.` | `Workbook` instance methods |
| `ws.` | `Sheet` instance methods |
| `table.`, `pivot.`, `cache.`, `drawing.`, `picture.`, `chart.`, `shape.` and `slicer.` | The handle classes |

The handle classes (`Sheet`, `Table`, `Pivot`, `PivotCache`, `Chart`, `Picture`, `Shape`, `Slicer`, and the `SheetOoxml` and `WorkbookOoxml` behind `ws.ooxml` and `wb.ooxml`) cannot be constructed directly: they come only from the workbook (`wb.sheet(...)`, `ws.table(...)`, ...), and a direct constructor call raises `TypeError`.

A `Workbook` and every handle class also refuse `copy.copy`, `copy.deepcopy` and pickling with `TypeError: Workbook cannot be copied; use Workbook.load(wb.save())`; that call is how an independent copy is made.

| Object | How to get it | Holds |
| --- | --- | --- |
| `formulon` (module) | `import formulon` | Evaluation of one formula, version and logging, the function catalog, profile helpers, text comparison, image info |
| `wb` (`Workbook`) | `Workbook.create_default()`, `create_empty()`, `create_for_profile(id)`, `load(source)` | Save, recalculation and calculation settings, profile, sheet management, defined names, tables, cell styles, themes, people, pivot caches; `wb.ooxml` holds the [part-level members](#ooxml) |
| `ws` (`Sheet`) | `wb[key]`, `wb.sheet(key)`, `wb.list_sheets()`, `wb.add_sheet(name=None)`, `wb.copy_sheet(...)`, `wb.active_sheet()`, `for ws in wb` | Cells and formulas, cell formats, tab color, evaluation, structural edits, rows and columns, view, print settings, merges, comments, validation, conditional formats, and the lookups and `add_*` / `remove_*` / `list_*` calls for drawings, charts and PivotTables |
| `table`, `pivot`, `cache`, `drawing`, `picture`, `chart`, `shape`, `slicer` | `wb.table(ref)`, `ws.pivot(ref)`, `wb.pivot_cache(id)`, `ws.drawing(id)`, `ws.picture(id)`, `ws.chart(id)`, `ws.shape(id)`, `ws.slicer(id)`, the `list_*` calls, and the object returned by each `add_*` | Everything that acts on one table, pivot, pivot cache or drawing object; see [Handle classes](#handle-classes) |

Sheet operations take no sheet argument, and rows and columns are 0-based. A method with a cell argument takes `(row, col)` or one A1 string:

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]  # by index; wb["Sheet1"] and wb.sheet("Sheet1") also work
    ws.set_value("A1", 2)
    ws.set_value("A2", 3)
    ws.set_formula("A3", "=SUM(A1:A2)")
    print(ws["A3"], ws[2, 0], ws.name, ws.index)  # 5.0 5.0 Sheet1 0
    print(wb["sheet1"] is ws)  # True
```

### Looking up sheets

`wb[key]` and `wb.sheet(key)` take a sheet name (resolved as [names are](/workbook/names-links)), a 0-based index, or a `Sheet`.

| Expression | Result |
| --- | --- |
| `len(wb)` | The sheet count |
| `ref in wb` | Whether a sheet exists |
| iterating a workbook | The handles in sheet order |

The workbook keeps one handle per sheet, so `wb[0] is wb["Sheet1"]`. A handle follows its sheet through `add_sheet`, `copy_sheet`, `Sheet.move`, `Sheet.rename`, and `remove_sheet`. After `remove_sheet`, every operation on that handle raises `NotFoundError`; after `close()`, every operation raises `WorkbookClosedError`.

`ws["A1"]` and `ws[row, col]` return the cell's native value, and `ws["A1"] = value` and `ws[row, col] = value` write it with the `set_value` rules. A range key (`ws["A1:B2"]`) reads and writes a block as a list of rows. An integer or a slice key raises `TypeError`.

### Name comparison

Every named collection compares names by Unicode simple case folding, as sheet names do:

- defined names
- tables and table styles
- cell styles
- protected ranges
- pivots and slicers
- people
- GUID ids

`Budget` and `BUDGET` collide (`AlreadyExistsError`), `=ä` resolves a name `Ä`, and structured references and table column names fold the same way. A GUID id is accepted in either case and stored upper-case.

### A1 addresses and block access {#a1}

Every method with a cell argument takes either `(row, col)` or one A1 string (`ws.set_number("A1", 5)`, `ws.evaluate_cf_formula("B2", "A1", "=TRUE")`). A method with two cell pairs takes both as coordinates or both as A1; mixing the forms raises `TypeError`.

The coordinates are positional only: `row=` and `col=` are not accepted, while the arguments after them can be passed by keyword (`ws.set_value("A1", value=1)`).

A rectangle argument takes `"A1:B2"` as well as a `CellRect`.

Records take A1 strings wherever they hold a cell or a range (`PivotInput.anchor="E1"`, validation and conditional-format ranges, print areas), and a single string stands in where a list of ranges is expected.

| Input | Result |
| --- | --- |
| A string with a sheet prefix, a range where one cell is expected, or text that is not an address (`"Sheet1!A1"`, `"A1:B2"`, `""`) | `InvalidArgumentError` |
| A rectangle argument that is neither a `CellRect` nor an A1 string | `TypeError` (`Sheet.get_values range must be a CellRect or an A1 string`) |
| More positional arguments than the method declares | `TypeError` (`formulon: takes at most 2 positional arguments with cells as A1 strings`) |

Blocks are read and written with these methods:

| Method | Does |
| --- | --- |
| `ws.get_values(range)` | Returns the rows of a block as a list of lists of native values, with `None` for an empty cell and spilled values included. `get_values` on a range of more than 4,194,304 cells raises `SecurityError`. |
| `ws.get_typed_values(range)` | Returns the same block as tagged `Value`s. |
| `ws.set_values(a1, values)` (or `set_values(row, col, values)`) | Writes a rectangular sequence of rows with the `set_value` rules, including the leading-`=` rule in [Formulas and text](#formulas-text). |
| `ws.list_cells(range=None)` | Returns only the cells that hold a value, as `RangeCell` records with `row`, `col`, `formula`, `value` (native) and `kind`. |
| `ws.get_used_range()` | Returns the bounding `CellRect` of the cells that hold a value or a formula, or `None`. |
| `ws.iter_rows(range=None)` | Iterates the rows of a range (default: the used range) as lists of native values. |

`set_values` validates every element and the shape before the first cell is written; a write the engine itself refuses part-way leaves the earlier cells in place.

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [[1, "x"], [True, None]])
    print(ws.get_values("A1:B2"))
    # [[1.0, 'x'], [True, None]]
```

### Formulas and text {#formulas-text}

A string that starts with `=` passed to `set_value`, `set_values` or `ws[...] =` is entered as a formula, on the same path and with the same failures as `set_formula`. A lone `=` is a syntax error, and text that starts with `+`, `-`, `@` or the fullwidth `＝` is plain text. Text from an untrusted source goes through `ws.set_text(cell, text)`, which always stores text.

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = "=1+1"  # formula
    ws.set_text("A2", "=1+1")  # the text "=1+1"
    print(ws["A1"], ws["A2"])  # 2.0 =1+1
```

### Dates {#dates}

`ws.set_value(cell, value)` takes a `datetime.date`, `datetime.datetime` (naive, read as the local wall clock) or `datetime.time` and stores a serial, honoring the workbook's date system. A General-format cell also gets a date format (a date, a date with time, or a time).

`ws.get_date(cell)` reads a number cell back as a naive `datetime.datetime` holding the serial's calendar fields; it returns `None` for an empty cell and raises `InvalidArgumentError` for a cell that holds no number. A cell holding a date reads back as a `float` serial through `ws[...]`.

`wb.set_pinned_now`, `evaluate_cf_range(today=)`, the group bounds of `set_field_date_group` and the pivot-cache value setters take a naive `datetime` or `date` the same way (an aware `datetime` raises `ValueError` in every slot), and reads of a date-time return a naive `datetime`.

```python run [Python]
import datetime
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = datetime.datetime(2026, 1, 2, 12, 30)
    print(ws["A1"])  # 46024.520833333336
    print(ws.get_date("A1"))  # 2026-01-02 12:30:00
```

### Colors {#colors}

A color input is a `ColorInput`: a `"#RRGGBB"` or `"#AARRGGBB"` string, or a `Color`. A read returns a `Color` with `kind` (a `ColorKind`), `argb` (the AARRGGBB integer), `theme`, `tint` and `indexed`; `wb.resolve_color` renders a theme or indexed color. `ws.get_tab_color()` returns the tab `Color` or `None`, and `ws.set_tab_color(color)` takes a `ColorInput`, with `None` removing the color.

```python run [Python]
from formulon import Workbook, ColorKind

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.update_cell_format("A1", fill={"foreground": "#FFF2CC"}, font={"color": "#C00000"})
    ws.set_tab_color("#FF0000")
    print(ws.get_tab_color().kind is ColorKind.RGB)  # True
```

### Recalculation and reads {#dirty}

Under `CalcMode.AUTO`, the default, a value read (`get_value`, `ws[...]`, `get_values`, `get_typed_value`, `list_cells`, `get_display_text`) and a `save` first compute the cells that edits left dirty, so a read after a write sees the new value without a `recalc()` call. Under `CalcMode.MANUAL` nothing is computed until `recalc()`, and a read returns the cached value (`None` when there is none). `wb.recalc()` computes the dirty cells now; `wb.has_dirty_cells()` is `True` while any cell is dirty.

A loaded file has every formula dirty only when Excel would recalculate it on open: it sets `fullCalcOnLoad` or does not carry the current `calcId`, and it is not in Manual mode. The first read or `save` then recomputes them.

Any other file opens with its stored values, apart from the formulas it marks for recalculation and those without a cached value; a file saved in Manual mode stays in Manual mode ([Reading the values stored in a file](/workbook/recalculation#reading-the-values-stored-in-a-file)).

`wb.recalc_full()` recomputes every formula, dirty or not, under any calc mode.

To read the values stored in a file that loads dirty, call `wb.set_calc_mode(CalcMode.MANUAL)` right after `load`, and `wb.set_calc_on_save(False)` to save them unchanged.

A volatile function such as `NOW()` is re-evaluated when a change or `recalc()` recomputes it, not on every read. `recalc_viewport` computes the cells in view but does not clear the dirty flag.

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_value("A1", 1)
    ws.set_formula("B1", "A1+1")
    print(wb.has_dirty_cells())  # True
    print(ws["B1"])  # 2.0
    print(wb.has_dirty_cells())  # False
```

### Partial updates, lists and names {#patches}

A partial update takes keyword-only arguments that default to `UNCHANGED`: an omitted argument keeps its value, and `None` clears one that can be cleared. These methods work that way:

- `ws.update_view`, `ws.update_cell_format`, `ws.update_page_setup`, `ws.update_page_margins`, `ws.update_print_options`, `ws.update_header_footer`, `ws.update_format_defaults`
- `wb.update_iterative`, `wb.update_table_style_defaults`
- `pivot.update_field`, `pivot.update_field_item`, `pivot.update_options`, `pivot.update_style_options`, `cache.update_options`
- `chart.update_legend`, `chart.update_display`, `table.update`
- `ws.update_sparkline_group`, `ws.update_protected_range`, `shape.update`, `slicer.update`

A group argument such as `font` or `fill` is a patch mapping or the record the matching getter returns; an unknown key raises `TypeError`. The rules behind this are on [API conventions](/api/conventions).

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.update_view(zoom_pct=125, show_grid_lines=False, freeze_cols=2)
    ws.update_view(freeze_rows=1)
    view = ws.get_view()
    print(view.zoom_pct, view.show_grid_lines, view.freeze_rows, view.freeze_cols)  # 125 False 1 2
```

A collection is read with one `list_*` method that returns a fresh list: `list_fonts()`, `list_fills()`, `list_borders()`, `list_cell_xfs()`, `list_cell_style_xfs()`, `list_dxfs()`, `ws.list_pivots()` (handles), `pivot.list_field_items(field)`, `cache.list_fields()`, `cache.list_field_shared_items(field)`, and `ws.list_cells()`. There are no count-and-index pairs; only `cache.get_record_count` remains.

A table, pivot, conditional-format rule, or protected range is addressed by number or by name: `ws.remove_pivot("Pivot1")`, `ws.remove_table("Sales")`. A table matches on `display_name`, a conditional-format rule on its id. A string that looks like a number is still a name, and a `bool` raises `TypeError`. The first match wins; no match raises `NotFoundError`, and a number out of range `IndexOutOfRangeError`.

## Profile helpers

Profile and formula-text helpers are workbook-independent module functions and take the full profile id:

```python run [Python]
import formulon

profile = "mac-365-de_DE"
shown = formulon.localize_formula("=SUM(1.5,TRUE)", profile)
stored = formulon.canonicalize_formula(shown, profile)
facts = formulon.get_locale_facts(profile)
print(shown, stored, facts.decimal_separator, facts.true_name)  # =SUMME(1,5;WAHR) =SUM(1.5,TRUE) , WAHR
```

`localize_function_name()` / `canonicalize_function_name()` map one function name.

`localize_formula()` rewrites function names, list and array separators, decimal points, Boolean names, and error names while preserving strings, external qualifiers, and structured-reference brackets, and requotes sheet qualifiers by the profile's display rule. The keyword arguments `r1c1=True`, `base_row=` and `base_col=`, the same ones `wb.parse_reference()` takes, spell references in the profile's R1C1 form ([R1C1 references](/workbook/language#r1c1)).

`canonicalize_formula()` reverses that text rewrite, writing the stored English quoting and, with `r1c1=True`, reading R1C1 back into A1.

These helpers use the full profile id, not a numeric locale code, and they install nothing. They check the grammar first: a formula that does not parse raises `FormulaSyntaxError`, whose `parse_error` offsets (UTF-16) index into the text you passed.

The profile catalog has 28 ids; locale facts are measured for every `mac-*` profile and `win-365-ja_JP`, while the other 13 Windows profiles use estimated locale data. `LocaleFacts.collation_measured` is separate and is true only for `mac-*` profiles.

A workbook's own profile is read and set with `wb.get_profile_id()` and `wb.set_profile_id(id)`; the `ProfileId` type lists the 28 ids.

`formulon.compare_text(a, b, strength, profile_id)` returns `-1`, `0`, or `1`. `formulon.get_collation_classes(values, strength, profile_id)` returns `CollationClasses(class_ids, class_count)`: one dense id per `Value`, ascending in SORT order and meaningful only within that call. [Text collation](/compatibility/text-collation) defines each `CollationStrength` fold and the class rules.

```python run [Python]
import formulon
from formulon import CollationStrength, Value, ValueKind

profile = "mac-365-en_US"
order = formulon.compare_text("a", "b", CollationStrength.COMPARE, profile)
values = [Value(kind=ValueKind.TEXT, text="A"), Value(kind=ValueKind.TEXT, text="a")]
classes = formulon.get_collation_classes(values, CollationStrength.DYNAMIC, profile)
print(order, classes.class_ids, classes.class_count)  # -1 [0, 0] 1
```

## Functions and methods

Generated from the Python sources of the package (`formulon/__init__.py`, `_workbook.py`, `_sheet.py`, `_table.py`, `_pivot.py`, `_pivot_cache.py`, `_drawing.py`, `_metadata.py`): signatures come from the annotated `def`s and summaries from the docstrings.

| Name starts with | Meaning |
| --- | --- |
| `formulon.` | Module functions |
| `Workbook.` | Class or static methods |
| `wb.` | `Workbook` instance methods |
| `ws.` | `Sheet` instance methods |
| `table.`, `pivot.`, `cache.`, `drawing.`, `picture.`, `chart.`, `shape.` or `slicer.` | The members of that handle class |

`closed`, `workbook`, `index`, and `name` are properties.

A function with overloads is listed once per overload. A summary is the first sentence of the docstring; an overload or a setter without its own docstring takes the summary of the overload or the paired getter. Members of `wb.ooxml` and `ws.ooxml` are listed under [Part-level members](#ooxml). `Workbook` is also a context manager: leaving the `with` block calls `close()`.

Below each method table, a second table lists the exported types of that section: dataclasses, `TypedDict`s, enums, exception classes, type aliases and constants. They are read from whichever module of the package defines each name in `__all__`.

Expand a row to see a record's fields, each with its annotation, its default and the `#:` comment above it, or an enum's members with their values. A dataclass built on a private base lists the base's fields first. `Workbook`, `Sheet` and the handle classes have rows of their own, while their members are the methods above. Types that no section claims are under [Common types](#common-types).

::: info Reference source
These tables are generated from the core source for documentation target {{ reference.version }}. The <a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">source commit</a> is pinned so WASM, Python, and C declarations describe the same revision. Demos use published packages and display their runtime version separately.
:::

### Library, diagnostics and logging {#library}

<ApiReferenceTable surface="python" family="library" />

<ApiReferenceTable surface="python" family="library" kind="types" />

### Workbook lifecycle and I/O {#lifecycle}

<ApiReferenceTable surface="python" family="lifecycle" />

<ApiReferenceTable surface="python" family="lifecycle" kind="types" />

### Sheets and structure {#sheets}

<ApiReferenceTable surface="python" family="sheets" />

<ApiReferenceTable surface="python" family="sheets" kind="types" />

### Cells {#cells}

<ApiReferenceTable surface="python" family="cells" />

<ApiReferenceTable surface="python" family="cells" kind="types" />

### Recalculation {#calculation}

<ApiReferenceTable surface="python" family="calculation" />

<ApiReferenceTable surface="python" family="calculation" kind="types" />

### Host functions {#host-functions}

<ApiReferenceTable surface="python" family="host-functions" />

<ApiReferenceTable surface="python" family="host-functions" kind="types" />

### Read-only evaluation {#evaluation}

<ApiReferenceTable surface="python" family="evaluation" />

### Profiles, locale and text {#profiles}

<ApiReferenceTable surface="python" family="profiles" />

<ApiReferenceTable surface="python" family="profiles" kind="types" />

### Defined names {#names}

<ApiReferenceTable surface="python" family="names" />

<ApiReferenceTable surface="python" family="names" kind="types" />

### Tables {#tables}

<ApiReferenceTable surface="python" family="tables" />

<ApiReferenceTable surface="python" family="tables" kind="types" />

### Dependencies, spills and external links {#dependencies}

<ApiReferenceTable surface="python" family="dependencies" />

<ApiReferenceTable surface="python" family="dependencies" kind="types" />

### Sheet view and protection {#view}

<ApiReferenceTable surface="python" family="view" />

<ApiReferenceTable surface="python" family="view" kind="types" />

### Rows, columns and geometry {#rows-columns}

<ApiReferenceTable surface="python" family="rows-columns" />

<ApiReferenceTable surface="python" family="rows-columns" kind="types" />

### Display text {#display}

<ApiReferenceTable surface="python" family="display" />

<ApiReferenceTable surface="python" family="display" kind="types" />

### Styles {#styles}

<ApiReferenceTable surface="python" family="styles" />

<ApiReferenceTable surface="python" family="styles" kind="types" />

### Themes and colors {#themes}

<ApiReferenceTable surface="python" family="themes" />

<ApiReferenceTable surface="python" family="themes" kind="types" />

### Merges {#merges}

<ApiReferenceTable surface="python" family="merges" />

### Comments and hyperlinks {#comments-links}

<ApiReferenceTable surface="python" family="comments-links" />

<ApiReferenceTable surface="python" family="comments-links" kind="types" />

### Threaded comments and persons {#threaded-comments}

<ApiReferenceTable surface="python" family="threaded-comments" />

<ApiReferenceTable surface="python" family="threaded-comments" kind="types" />

### AutoFilter {#filters}

<ApiReferenceTable surface="python" family="filters" />

<ApiReferenceTable surface="python" family="filters" kind="types" />

### Data validation {#validation}

<ApiReferenceTable surface="python" family="validation" />

<ApiReferenceTable surface="python" family="validation" kind="types" />

### Conditional formats {#conditional-formats}

<ApiReferenceTable surface="python" family="conditional-formats" />

<ApiReferenceTable surface="python" family="conditional-formats" kind="types" />

### Images and drawings {#images}

<ApiReferenceTable surface="python" family="images" />

<ApiReferenceTable surface="python" family="images" kind="types" />

### Charts {#charts}

<ApiReferenceTable surface="python" family="charts" />

<ApiReferenceTable surface="python" family="charts" kind="types" />

### Print settings and pagination {#print}

<ApiReferenceTable surface="python" family="print" />

<ApiReferenceTable surface="python" family="print" kind="types" />

### PivotTables {#pivots}

<ApiReferenceTable surface="python" family="pivots" />

<ApiReferenceTable surface="python" family="pivots" kind="types" />

### Pivot caches {#pivot-caches}

<ApiReferenceTable surface="python" family="pivot-caches" />

<ApiReferenceTable surface="python" family="pivot-caches" kind="types" />

### Part-level members {#ooxml}

`wb.ooxml` and `ws.ooxml` hold the members that read and write the parts of the file directly. Everyday formatting does not need them: use `ws.update_cell_format(range, ...)` and `ws.get_cell_format(cell)`, and `update_cell_format("B:B", ...)` for a whole column or row.

- `wb.ooxml` holds the style record tables addressed by index (`list_fonts`, `list_fills`, `list_borders`, `list_cell_xfs`, `list_dxfs`, `get_font`, `add_font`, `add_number_format`, `get_number_format`, `list_cell_style_xfs`, `add_cell_style_xf`, `add_cell_xf`) and the passthrough parts (`list_passthroughs`, `has_passthrough`). The named styles are on `wb` itself (`list_cell_styles`, `get_cell_style`, `set_cell_style`, `remove_cell_style`).
- `ws.ooxml` holds the XF indexes of cells, rows and columns (`get_cell_xf_index`, `list_cell_xf_indices`, `set_cell_xf_index`, `reset_cell_xf_index`, `get_row_xf_index`, `set_row_xf_index`, `get_column_xf_index`, `set_column_xf_index`, `set_range_xf_index`, `get_range_xf_bases`, `remap_range_xfs`), the resolved format of a cell (`get_effective_style(row, col)`) and the stored worksheet XML fragments (`get_auto_filter_xml`, `get_page_setup_xml`, `get_page_margins_xml`, `get_print_options_xml`, `get_header_footer_xml`, `get_sheet_pr_xml`, each with a setter).

<ApiReferenceTable surface="python" family="ooxml" />

<ApiReferenceTable surface="python" family="ooxml" kind="types" />

### Handle classes {#handle-classes}

A table, PivotTable, pivot cache or drawing object is a handle that stays on its object while others are added and removed; the parent keeps `add_*`, `remove_*`, `list_*` and the lookup, and every `add_*` returns the handle. Each name below starts with the variable the class is conventionally bound to. `Picture`, `Chart`, `Shape` and `Slicer` also have the members of `Drawing`, which are listed once under `Drawing`.

#### Table {#table-handle}

<ApiReferenceTable surface="python" family="table" />

<ApiReferenceTable surface="python" family="table" kind="types" />

#### Pivot {#pivot-handle}

<ApiReferenceTable surface="python" family="pivot" />

<ApiReferenceTable surface="python" family="pivot" kind="types" />

#### PivotCache {#pivot-cache-handle}

<ApiReferenceTable surface="python" family="pivot-cache" />

<ApiReferenceTable surface="python" family="pivot-cache" kind="types" />

#### Drawing {#drawing-handle}

<ApiReferenceTable surface="python" family="drawing" />

<ApiReferenceTable surface="python" family="drawing" kind="types" />

#### Picture {#picture-handle}

`Picture` also has the members of `Drawing`.

<ApiReferenceTable surface="python" family="picture" />

<ApiReferenceTable surface="python" family="picture" kind="types" />

#### Chart {#chart-handle}

`Chart` also has the members of `Drawing`.

<ApiReferenceTable surface="python" family="chart" />

<ApiReferenceTable surface="python" family="chart" kind="types" />

#### Shape {#shape-handle}

`Shape` also has the members of `Drawing`.

<ApiReferenceTable surface="python" family="shape" />

<ApiReferenceTable surface="python" family="shape" kind="types" />

#### Slicer {#slicer-handle}

`Slicer` also has the members of `Drawing`.

<ApiReferenceTable surface="python" family="slicer" />

<ApiReferenceTable surface="python" family="slicer" kind="types" />

### Error types {#error-types}

Status codes, error classes, parse-error positions and the cell-error ordinals. What each status means is on [Error model](/compatibility/errors).

<ApiReferenceTable surface="python" family="errors" kind="types" />

### Common types {#common-types}

Types that several sections use: values, cell addresses and rectangles, and sheet references.

<ApiReferenceTable surface="python" family="common-types" kind="types" />

## Method notes

### Named styles and theme fonts

`CellStyle` is the named-style record used by `wb.set_cell_style()` and `wb.get_cell_style()`. Its fields are `name`, `style_xf_index`, `builtin_id`, `outline_level`, `hidden`, and `custom_builtin`; `name` is required, while the other fields use their dataclass defaults. Leave `builtin_id` at its default (`None`) for a custom style. The `style_xf_index` points into the named-style XF table, not the per-cell XF table.

Row and column styles, `ws.ooxml.reset_cell_xf_index()` versus `ws.ooxml.set_cell_xf_index(..., 0)`, and the `ws.ooxml.get_range_xf_bases()` / `ws.ooxml.get_range_xf_bases_excluding(range, excluded)` → `ws.ooxml.remap_range_xfs(range, mapping)` edit with its `ws.ooxml.snapshot_range_xfs()` / `ws.ooxml.restore_range_xfs()` undo capture follow [Styles and workbook settings](/workbook/styles).

`wb.get_theme_fonts()` returns the four theme typefaces, and `wb.get_theme_script_font(scheme=..., script=...)` / `wb.set_theme_script_font()` read and write one script entry; the script-font rules are in [Presentation and geometry](/workbook/presentation).

### Read-only evaluation

`ws.evaluate_formula(row, col, formula)` evaluates a formula read-only and returns a native value (a scalar for a 1x1 result, a list of rows otherwise), `ws.evaluate_formula_array(row, col, formula)` always returns the result as a list of rows, `ws.evaluate_typed_formula(...)` and `ws.evaluate_typed_formula_array(...)` return tagged `Value`s, and `ws.evaluate_cf_formula(row, col, anchor_row, anchor_col, formula)` evaluates a conditional-format predicate and returns a `bool`. Each also takes A1 strings in place of the coordinates.

### Calculation settings

`wb.get_iterative()` returns `IterativeSettings(enabled, max_iterations, max_change)`; `max_iterations` must be in `1..32767`, and anything else raises `InvalidArgumentError`. `wb.update_iterative(enabled=..., max_iterations=..., max_change=...)` takes keyword arguments, and an argument left out keeps its stored value.

`wb.set_calc_mode(mode)` takes a `CalcMode`, a setting saved in the file. `AUTO` computes dirty cells before a read or a save, `MANUAL` only when `recalc()` is called, and `AUTO_NO_TABLE` behaves as `AUTO` but skips data-table results until `wb.recalc_data_tables()` runs. In a workbook that holds a circular reference, an edit made under `AUTO` or `AUTO_NO_TABLE` calculates before it returns, and so does selecting either mode; see [When a workbook with a cycle calculates](/workbook/calculation-settings#cycle-calculation). `get_full_precision()`, `get_calc_on_save()`, `get_ref_mode()`, and `get_date1904()` read the corresponding `<calcPr>` and `<workbookPr>` settings, and each has a `set_` counterpart. Other `<calcPr>` attributes are kept across a resave.

`wb.get_compatibility_version()` and `wb.set_compatibility_version(version)` read and set Excel's Compatibility Version, a `CompatibilityVersion` saved in the file. It decides whether `LEN`, `MID`, `FIND`, `SEARCH` and `REPLACE` count characters (`VERSION_2`, a new workbook) or UTF-16 units (`VERSION_1`, also a loaded file that carries no version); see [Compatibility Version](/workbook/calculation-settings#compatibility-version).

`ws.is_cell_stale(row, col)` (or an A1 address) tells whether a formula cell holds a value its inputs have outdated, under `MANUAL` or `AUTO_NO_TABLE`, without recalculating; it is always `False` under `AUTO`. `ws.list_circular_references()` returns the cells of the sheet that sit in an unresolved circular reference as `CellAddress` records in row-major order; under `AUTO` it calculates first, and it lists nothing while iterative calculation is on. A loaded workbook lists its cycles before any recalculation. See [Recalculation](/workbook/calculation-settings#circular-references).

### Workbook location

`wb.get_location()` returns where the workbook is saved as a `WorkbookLocation(directory, file_name)` (`directory` is `None` when only a name is set), or `None` when it has none; loading from bytes leaves it unset. `wb.set_location(WorkbookLocationInput(file_name=..., directory=...))` sets it, `None` unsets it, and a `directory` that is empty or not absolute raises `InvalidArgumentError`. The folder is stored in a canonical POSIX (`/a/b`), drive (`C:/a`) or UNC (`//server/share/a`) form.

The location is metadata only and never touches a file system. It drives:

- `CELL("filename")` and `CELL("address")` ([Formula language](/workbook/language#workbook-location))
- the `Book.xlsx!Name` spelling of the workbook's own names
- the folder path and relative hyperlink targets written into a saved file

Set it to the destination before saving to a new place, as Excel's Save As does.

### Active sheet, view and selection

`wb.active_sheet()` / `wb.set_active_sheet(sheet)` read and write the active tab and return or take `Sheet` handles; setting it makes the sheet the only tab-selected one and rejects a hidden sheet. Hiding or removing the active sheet activates the next visible sheet to the right, otherwise the nearest visible one on the left.

`ws.update_view(...)` writes any of the `SheetView` fields by keyword, and `ws.get_view()` returns the whole record. The fields are:

- `top_left` and `pane_top_left` for the scroll origins, each a `CellAddress` or an A1 cell
- `split_x_twips` / `split_y_twips`
- `freeze_rows` / `freeze_cols`
- the `show_*` flags
- `zoom_pct`, `view_mode`, `right_to_left`, `tab_selected`, `visibility`

A new workbook's first sheet reads `tab_selected=True`.

A freeze and a split are exclusive: setting both raises `TypeError`, a split replaces a freeze and the other way round, and `0` removes either. The arguments are checked against the merged state before anything is written; a failure the engine reports part-way leaves the fields it already applied.

`ws.get_selection()` / `ws.set_selection(SheetSelectionInput(active=..., ranges=...))` address the selection of the active pane; `active` is a `CellAddress` or an A1 cell, and `ranges` may be empty.

### Outlines and data tables

`ws.set_row_collapsed()` and `ws.set_column_collapsed()` set the outline `collapsed` flag that `list_row_overrides()` and `list_column_overrides()` report. An outline level above 7 raises `FormulonError`.

`ws.add_data_table(DataTableInput(range=rect, row_input=..., column_input=...))`, `ws.get_data_table(row, col)`, and `ws.remove_data_table(row, col)` manage What-If data tables (`<f t="dataTable">`).

`recalc()` fills one-variable (column or row input) and two-variable tables by substituting each value into the input cells, recalculating the cells that read them, and restoring the inputs.

Writing into a result cell raises `FormulonError`, as does a row or column insert or delete that cuts through the table or its header row and column (`StatusCode.PRECONDITION_FAILED`).

Result cells report `=TABLE(row_input,column_input)` through the formula getters, `FORMULATEXT` returns `{=TABLE(...)}`, and `ISFORMULA` is TRUE.

### Shapes, sparklines and slicers

`ws.list_shapes()`, `ws.add_shape()`, `shape.update()`, and `ws.remove_drawing()` cover the shapes, text boxes, connectors, and groups of a sheet's drawing. An update rewrites only the fields it names and keeps the rest of the shape's XML. A shape the record cannot express is listed with `other=True` on its `fill` or `line`, or with empty fields, and passes through a save unchanged.

`ws.list_sparkline_groups()`, `ws.add_sparkline_group()`, `ws.update_sparkline_group()`, and `ws.remove_sparkline_group()` manage the `x14:sparklineGroups` of a sheet; a group is addressed by its `SparklineGroupId` (`add_sparkline_group()` returns it) or by position. An update keeps attributes and children outside the record; the group's `sparklines` replace the stored ones.

`ws.list_slicers()`, `ws.add_slicer(table, column, ...)`, `slicer.update()`, and `ws.remove_drawing()` manage table slicers; `table` is an index or a `display_name` and the table may live on another sheet. Adding one creates the slicer part, its cache, the extension entries, the defined name, and the drawing frame. Removing a slicer also removes its cache once no other slicer uses it. Removing a table or a sheet removes the slicers bound to it. Slicers over a pivot cache pass through untouched and are not listed.

### Protection

`wb.get_workbook_protection()` / `wb.set_workbook_protection()` read and write `<workbookProtection>`, and `ws.list_protected_ranges()`, `ws.add_protected_range()`, `ws.update_protected_range()`, and `ws.remove_protected_range()` manage a sheet's `<protectedRange>` entries. Password hashes are stored as the host computes them. Neither protection is enforced on cell edits.

### Table updates, table styles and defined names

`table.rename(name)` renames a table and rewrites structured references to it in cells, defined names, conditional formats, data validations, calculated-column and totals-row formulas, and chart series; a pivot cache sourced from the table follows.

`table.update_style_options(...)` sets the style name and the first-column, last-column, row-stripe, and column-stripe toggles.

`table.update(columns=[TableColumnPatch(...)])` patches column `i` with element `i`: its totals function, label, and formula, and its calculated-column formula. A refused element names its index and field (`Table.update columns[1].totals_row_function must be an integer`), and a `columns` list longer than the table raises `IndexOutOfRangeError`.

`table.insert_rows(first=None, last=None)` and `insert_columns(...)` raise:

| Condition | Result |
| --- | --- |
| A `first` that is negative or past the count | `IndexOutOfRangeError` |
| A `last` below `first` or outside the grid | `InvalidArgumentError` |
| A `last` without `first` | `TypeError` |

Turning the totals row on writes each column's totals cell.

`wb.get_table_style()`, `wb.set_table_style()`, `wb.remove_table_style()`, `wb.get_table_style_defaults()`, and `wb.update_table_style_defaults()` manage custom `<tableStyles>` and the default table and PivotTable style names. Removing a style moves the tables and PivotTables that used it to the default table or PivotTable style, as the style's `table` / `pivot` flags allow. `pivot.get_style_options()` / `pivot.update_style_options(...)` read and write a PivotTable's style.

`wb.set_defined_name(DefinedNameInput(...))` adds a name or replaces every attribute of the existing one in the same scope, so an omitted comment or hidden flag returns to its default.

### Comments and phonetic flags

`ws.get_comment_visible()` / `ws.set_comment_visible()` read and write whether a legacy note is shown. `ws.get_cell_show_phonetic()` / `ws.set_cell_show_phonetic()` read and write the per-cell Show Phonetic flag; saved files carry it on constants and blanks only, not on formula cells.

`ws.list_show_phonetic_cells(range=None)` lists the stored cells whose flag is on, row-major, as `CellAddress` records, including blanks that carry only the flag:

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_text("A1", "東京")
    ws.set_cell_show_phonetic("A1", True)
    ws.set_cell_show_phonetic("C3", True)
    print(ws.list_show_phonetic_cells())  # [CellAddress(row=0, col=0), CellAddress(row=2, col=2)]
    print(len(ws.list_cells()))  # 1
```

### Sheet names and structural edits

`wb.add_sheet()` and `ws.rename()` raise `FormulonError` with `StatusCode.INVALID_SHEET_NAME` for:

- an empty name
- a name over 31 UTF-16 units
- a name with `: \ / ? * [ ]`
- a name that begins or ends with an apostrophe
- a name that matches another sheet's name under case folding

Under the `win-*` profiles, the default included, `History` in any case is refused as well; `mac-*` profiles accept it.

These also raise `FormulonError`:

- hiding or removing the only visible sheet
- a row or column insert or delete that cuts through a data table, a legacy array block, or a PivotTable
- an insert that would push a data table, a legacy array block, a PivotTable, or a table past the grid edge

### Sheet visibility and cell XF indices

`ws.set_visibility(...)` accepts `SheetVisibility.VISIBLE`, `HIDDEN`, or `VERY_HIDDEN`, and `ws.get_visibility()` returns the resolved three-state value; hiding the only visible sheet raises `FormulonError` with `StatusCode.PRECONDITION_FAILED`.

`ws.ooxml.set_range_xf_index()` applies one style XF index over an inclusive rectangle of up to 134,217,728 cells. A larger rectangle that is not a whole row or column selection raises `SecurityError` and changes nothing; an XF index past the cell-XF table is checked first and raises `IndexOutOfRangeError`. Whole rows or whole columns are written as row or column formats and add no cells, so `get_cell_xf_index` reads `None` there while the effective style follows the row or column.

`ws.ooxml.list_cell_xf_indices(range=None)` lists every stored cell whose cell XF is not 0, row-major, as `XfCell` records. It also finds the format-only cells outside the used range, which `get_used_range()` and `list_cells()` leave out; a blank that carries only the Show Phonetic flag is listed by `ws.list_show_phonetic_cells()` instead. It has no cell ceiling, so read a sheet formatted over a large rectangle range by range:

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_number("A1", 1)
    ws.update_cell_format("C5", font={"bold": True})
    print(ws.get_used_range())  # CellRect(first_row=0, first_col=0, last_row=0, last_col=0)
    print(ws.ooxml.list_cell_xf_indices())  # [XfCell(row=4, col=2, xf_index=1)]
```

### Table creation and AutoFilter

`ws.add_table(TableInput(range=..., name=..., columns=[...]))` creates the table in one call. Omitted `columns` take their names from the header cells; given, `columns` holds one name per column of the range, a non-empty header cell must already hold that name, and an empty one receives it.

`table.update()` keeps fields it is not given, and an existing table AutoFilter keeps its criteria and extensions when its range is retargeted.

`ws.ooxml.get_auto_filter_xml()` / `ws.ooxml.set_auto_filter_xml()` read and write the worksheet AutoFilter as a complete opaque `<autoFilter>` fragment; `None` removes it, and an empty string raises `InvalidArgumentError`.

Row and column inserts and deletes move an AutoFilter's range and its modeled criteria and sort offsets with the cells; worksheet XML that stays opaque is preserved byte-for-byte.

### Hyperlinks

`ws.set_hyperlink(link)` takes a `HyperlinkInput` whose `range` is required: a `CellRect` or an A1 range, `"B2"` for one cell. A link on exactly that range is replaced in place; any other is appended, and overlapping links coexist. A read-back `Hyperlink` carries its `range` and passes back to the setter as is.

`ws.get_hyperlink(cell)` reads the earliest-added link that covers the cell, and `ws.remove_hyperlink(range)` removes every link that intersects the range, each one whole (`NotFoundError` when none does).

Setting applies Excel's Hyperlink cell style to every cell of the range: the font becomes the Normal font underlined in theme colour 10, while fill, number format, border, alignment and protection stay. An empty top-left cell receives `display`, else the stored target, else `location`, as text.

`remove_hyperlink` and `clear_hyperlinks` reset every cell of each removed link's range to format 0, including cells that a remaining link covers. A range to format that exceeds 134,217,728 cells and is not a whole column or row raises `SecurityError` and changes nothing.

A target is stored the way Excel stores it: an http, https or ftp URL gets a lowercase scheme and host and `/` for an empty path, and a local path becomes a `file:///` URL, resolved against the folder of `wb.get_location()` when it is relative.

```python run [Python]
from formulon import Workbook, HyperlinkInput

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_hyperlink(HyperlinkInput(target="https://example.com/a", range="A1"))
    ws.set_hyperlink(HyperlinkInput(target="https://example.com/b", range="A1:B1"))
    ws.set_hyperlink(HyperlinkInput(target="https://example.com/c", range="A1"))
    print([h.target for h in ws.list_hyperlinks()])  # ['https://example.com/c', 'https://example.com/b']
    print(ws.get_hyperlink("B1").target)  # https://example.com/b
    print(ws["A1"])  # https://example.com/a
    ws.remove_hyperlink("B1")
    print([h.target for h in ws.list_hyperlinks()])  # ['https://example.com/c']
    print(ws.ooxml.get_cell_xf_index("A1"))  # 0
```

`ws.remove_hyperlink_at(hyperlink_index)` and `ws.insert_hyperlink_at(hyperlink_index, link)` address one link by its position in `ws.list_hyperlinks()`; a `hyperlink_index` equal to the list length appends. They edit the list only: no cell text or format is written or reset, and an inserted target is stored verbatim. Together they undo a list edit losslessly.

```python run [Python]
from formulon import Workbook, HyperlinkInput

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_hyperlink(HyperlinkInput(target="https://Example.COM", range="A1"))
    ws.insert_hyperlink_at(0, HyperlinkInput(target="https://Example.COM", range="C1"))
    print([h.target for h in ws.list_hyperlinks()])  # ['https://Example.COM', 'https://example.com/']
    print(ws["C1"], ws.ooxml.get_cell_xf_index("C1"))  # None None
    ws.remove_hyperlink_at(1)
    print(len(ws.list_hyperlinks()), ws.ooxml.get_cell_xf_index("A1"))  # 1 1
```

### Validation, conditional formats and pivot caches

A `DataValidationInput` with omitted `allow_blank` defaults to `False`; pass `allow_blank=True` to accept empty cells.

Conditional formats carry visual payloads as `ColorScale`, `DataBar`, and `IconSet`. `DataBar` exposes the `x14` controls `gradient`, `axis_position` (`0` automatic, `1` middle, `2` none), `negative_fill`, `border`, `negative_border`, `axis_color`, and `direction` (`0` context, `1` left-to-right, `2` right-to-left); omitted values use the model defaults and survive save and load.

A newly created pivot cache has no worksheet source until one is set, for example `cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:C10", sheet="Data"))`. Loaded caches keep their source metadata, which may describe a non-worksheet or external source.

`cache.add_field_shared_item(field_index, value)` appends a shared item to a cache field, and `pivot.add_field_item(field_index, cache_index=...)` binds a manual-filter item to a shared-item index the field does not list yet, which is the only way to name the blank member; an empty label passed to `pivot.add_field_item()` cannot.

A field placed on an axis lists its items at once, so `add_field_item` raises `AlreadyExistsError` for an item the field lists, and `pivot.update_field_item(field_index, item_index, visible=False)` hides one of those. `clear_field_items(field_index)` followed by `add_field_item` sets a custom order for a field sorted `MANUAL`.

### Cell ranges and geometry

`ws.get_cells_in_range(range=None, *, cursor=None, limit=None)` returns a `CellsInRange` with `cells` and `next_cursor`, in row-major order. Each `RangeCell` has `row`, `col`, `formula`, `value` (native) and `kind`. Pass `next_cursor` into the next call until it is `None`; an omitted or zero `limit` uses the 65,536-cell maximum. Formula cells, non-blank values, and spill phantoms are included, while styled blanks are not. `ws.get_invalid_cells()` follows the same paging contract.

Geometry methods accept `GeometryMode.DISPLAY` for the 96-DPI screen model or `GeometryMode.PRINT` for the pagination model (DPI-stable under a Windows profile, the screen model under a Mac profile). `ws.get_display_text()` and `wb.format_value()` return `DisplayStatus.OVERFLOW` with `########` when a value is outside the format's representable range, and `DisplayStatus.INVALID_FORMAT` when the format code is malformed; malformed formats fall back to General rendering.

`formulon.get_image_info(data)` reads PNG, JPEG, GIF, or BMP dimensions without changing the workbook.

`ws.list_drawings()` returns the anchored objects in document order as `Drawing` handles; `picture.get_properties()` copies picture bytes, `ws.add_picture()` preserves existing drawing content, and `ws.remove_drawing()` removes a picture, chart, shape or slicer frame and releases its media when no other object references it.

Threaded-comment methods include replies, and `wb.list_people()` and the other person methods keep the person list; removing a person fails while a comment or mention still refers to that person.

### AutoFilter and pagination

AutoFilter criteria are stored separately from row visibility. Use `ws.evaluate_auto_filter()` to inspect matches and `ws.apply_auto_filter()` to update hidden rows; `ws.clear_auto_filter_criteria()` removes criteria while retaining the AutoFilter range. `ws.validate_value()` checks a proposed value without storing it, and `ws.get_invalid_cells()` enumerates existing violations.

`ws.get_pagination()` returns a `Pagination` with `page_count`, `print_area`, `row_breaks`, `column_breaks`, `paper`, `margins`, `printable`, `scale_pct`, `page_order`, `print_titles` (`None` when neither axis is set), and `pages`. Each entry of `row_breaks` and `column_breaks` carries `manual`, `True` for a break a user placed. `paper` reports point dimensions, orientation, and whether the stored paper code was known. `pages` lists physical pages in print order. A missing declared print area leaves `print_area` empty while pagination falls back to the used range (`ws.get_print_area()` returns `None`); the manual-break lists parallel their break lists.

### Formula errors and cell listing

`ws.set_formula()` rejects malformed formula text with `FormulaSyntaxError` (see [Errors](#error-handling)) and leaves the previous formula and cached value unchanged. A malformed formula already stored in an XLSX or XLSB file remains loadable; after `recalc()` its cell value is `#NAME?`. The one-shot `formulon.evaluate_formula()` helper raises the same error for text that does not parse.

`ws.list_cells(range=None)` lists the cells that hold a value in row-major order, as `RangeCell` records: formula cells, non-blank values, and spill phantoms. Styled blanks are not listed: `ws.ooxml.list_cell_xf_indices()` lists the styled cells and `ws.list_show_phonetic_cells()` the cells carrying the Show Phonetic flag, blanks included. Unlike `ws.get_cells_in_range()` it has no cursor or limit; see [Inspect a range](/workbook/operations#inspect-a-range).

## Serialization diagnostics

`wb.save_with_diagnostics(format=...)` returns a `SaveDiagnostics` object with the saved `bytes` and counters for losses and deferred features observed by the writer. `wb.get_diagnostics()` returns a `ReadDiagnostics` object with the counters captured when the workbook was loaded. The counters have partial coverage: an all-zero result means that none of the documented losses occurred, not that the package was compared byte-for-byte or that no diagnostic event was logged.

| Result | Fields | Meaning |
| --- | --- | --- |
| `SaveDiagnostics` | `downgraded_formula_count` | Formula cells emitted as cached literals; always zero for XLSX. |
|  | `deferred_feature_count` | Features the writer left out or kept only verbatim. XLSB: sheet features not lowered to records, workbook settings, custom table styles, and the custom views it leaves out. XLSX: each PivotTable of an XLSB source the reader could not read, each custom view of an XLSB source with no XLSX form (one holding an automatic page break), and each print record family of an XLSB sheet the model cannot state exactly, which is kept for an XLSB save only. Both: rich values kept as stored, once, when a rich error is saved as a plain error or their metadata part is dropped. See [XLSB](/workbook/xlsb). |
|  | `dropped_part_count` | Passthrough parts dropped by either writer, including rich-value metadata kept as stored that does not convert to the other format once no cell names it. Parts a save writes again from the model or leaves out by design are not counted: the styles part, PivotTable parts, the VML drawing of notes, an `.xlsb` sheet's binary index, the calculation chain, volatile dependencies and external-link parts. |
|  | `dropped_relationship_count` | Relationships dropped together with a part counted in `dropped_part_count`, at package, workbook or (XLSB) sheet scope. A relationship to a part the save writes again, leaves out by design or reports in `deferred_feature_count` is not counted. |
|  | `renumbered_part_count` | Tables emitted under a writer-assigned part id; always zero for XLSB. |
| `ReadDiagnostics` | `undecoded_formula_count` | Stored formulas that could not be decoded; XLSB only. |
|  | `undecoded_defined_name_count` | Defined names skipped because they could not be decoded; XLSB only. |
|  | `undecoded_part_count` | XLSB package parts whose content type could not be resolved. |
|  | `skipped_feature_count` | Entries dropped on load: a merge, hyperlink, data validation or conditional-format block with an unusable reference (XLSX), a table column whose header format Excel refuses to open, and XLSB records Excel would not open, such as a sheet view of a missing window or an out-of-range default format. |
|  | `unknown_content_type_count` | OOXML workbook parts with an unrecognised content type. |

```python run [Python]
from formulon import Workbook, WorkbookFormat

with Workbook.create_default() as wb:
    wb[0]["A1"] = "=SUM(1,2)"
    saved = wb.save_with_diagnostics(format=WorkbookFormat.XLSB)
    print(saved.bytes[:2], saved.downgraded_formula_count)  # b'PK' 0
    with Workbook.load(saved.bytes) as loaded:
        print(loaded[0]["A1"], loaded.get_diagnostics().undecoded_formula_count)  # 3.0 0
```

`dropped_part_count` and `dropped_relationship_count` can both increase for one dropped part; do not add them as a total number of lost objects.

`wb.save(dest=None, *, format=None)` returns the archive as `bytes` when `dest` is omitted; a path or a binary stream as `dest` receives the bytes instead and the call returns `None`. The container follows `format` and `dest`:

| Condition | Result |
| --- | --- |
| `format` omitted, a path ending in `.xlsx` or `.xlsb` (any case) | That container |
| `format` omitted, a stream or no `dest` | XLSX |
| `format` omitted, a path with any other extension | `ValueError`, unless `format=` is given |
| An explicit `format` that contradicts a `.xlsx` or `.xlsb` extension | `InvalidArgumentError` |

`wb.save_with_diagnostics(dest=None, *, format=None)` follows the same rule and always returns the written bytes in `SaveDiagnostics.bytes`, even when `dest` is given.

## Pinned clock

`NOW()`, `TODAY()`, and pivot relative-period filters read the host clock when the workbook is unpinned. The Python package reads it in local time, asking the host for the UTC offset at each read, so the `TZ` in effect and a daylight-saving change are followed. Pin the workbook to one local civil-time reading when those results must agree within a recalculation or be reproducible across hosts:

```python run [Python]
import datetime
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_formula("A1", '=TEXT(NOW(),"yyyy-mm-dd hh:mm")')
    wb.set_pinned_now(datetime.datetime(2026, 8, 19, 12, 0, 0))
    print(wb.get_pinned_now())  # 2026-08-19 12:00:00
    wb.recalc()
    print(ws["A1"])  # 2026-08-19 12:00
    wb.set_pinned_now(None)  # follow the host clock again
    print(wb.get_pinned_now())  # None
```

`get_pinned_now()` returns a naive `datetime.datetime`, or `None` when the workbook follows the host clock.

`set_pinned_now()` takes a `datetime.datetime` or a `datetime.date` (midnight). Fractions of a second are dropped.

| Input | Result |
| --- | --- |
| A naive `datetime` | Read as the local wall clock |
| An aware `datetime` | `ValueError` |
| Any other type | `TypeError` |
| A `year` outside 1900-9999 | `InvalidArgumentError` |

The value is a local wall-clock reading, not a timestamp, so it has no timezone interpretation. Setting or clearing the pin does not recalculate cached formula values; call `recalc()` explicitly. The pin is workbook model state, not file state: saving does not record it, and a reloaded workbook is unpinned.

## Values {#values}

Reads return native values: `None` for a blank cell, a `float` (every Excel number is a double, so `6.0`, not `6`), a `bool`, a `str`, an `ExcelError` for an Excel error, and for an array result a list of rows. `ws[...]`, `ws.get_value`, `ws.get_values`, `ws.list_cells`, `ws.get_cells_in_range`, `ws.iter_rows`, `formulon.evaluate_formula` and `ws.evaluate_formula` all return them. `evaluate_formula` gives the scalar for a 1x1 result and a list of rows otherwise, and `evaluate_formula_array` always returns a list of rows.

`ExcelError` has `code` (an `ErrorCode`) and `str()` gives the en-US literal such as `#DIV/0!`; `ws.set_value` and `ws[...] =` store one back as a cell error.

```python run [Python]
import formulon
from formulon import ExcelError

v = formulon.evaluate_formula("=1/0")
if isinstance(v, ExcelError):
    print(v.code.name, str(v))  # DIV0 #DIV/0!
```

The tagged variants keep every distinction a native value loses, such as a text cell versus a number or a range blank versus a zero: `get_typed_value`, `get_typed_values`, `evaluate_typed_formula` and `evaluate_typed_formula_array`. A `Value` carries `kind` (a `ValueKind`) and the one payload that kind takes (`picture_id` for `ValueKind.PICTURE`):

```python run [Python]
import formulon
from formulon import ValueKind

value = formulon.evaluate_typed_formula("=SUM(1,2)")
if value.kind is ValueKind.NUMBER:
    print(value.number)  # 3.0
elif value.kind is ValueKind.ERROR:
    print(value.error_code.display_name)
```

`Value` validates its payload on construction. `kind` is coerced to `ValueKind`; a payload the kind does not take, or a missing one, raises `ValueError`, and a payload of the wrong type raises `TypeError`. `Value(ValueKind.NUMBER)` and `Value(ValueKind.BLANK, text="a")` therefore fail, and a `bool` is not accepted as a number. `formulon.to_native(value)` converts a `Value` you already hold to the native form, for example one built by hand or kept from a typed read; native reads need no conversion. An `ErrorCode` value outside the table raises `ValueError`.

## Error handling {#error-handling}

`FormulonError` is a host-side failure: invalid bytes, an out-of-range index, a formula that does not parse, use after `close()`, or an internal engine failure. It carries `code` (a `StatusCode`), `message`, `context` (`key=value` pairs, empty when there are none) and `parse_error`. A failure with a dedicated status raises a subclass, so the builtin exceptions also catch it:

| Subclass | Also a | Raised for |
| --- | --- | --- |
| `FormulaSyntaxError` | `InvalidArgumentError` | A formula or reference text that does not parse (`StatusCode` 1000-1014) |
| `InvalidFileError` | | Bytes that cannot be opened as a workbook package: a corrupt or hostile archive, unparsable XML, broken relationships or content types, corrupt XLSB records. A damaged part the workbook opens without, and an unsupported variant, do not raise it |
| `InvalidArgumentError` | `ValueError` | `StatusCode.INVALID_ARGUMENT`, such as empty workbook bytes or an unknown profile id |
| `NotFoundError` | `KeyError` | A name or key that matches nothing, including a removed sheet's handle, a table, pivot, rule or protected-range name, and a missing id passed to `ws.chart()`, `ws.drawing()` or `ws.remove_drawing()` |
| `IndexOutOfRangeError` | `IndexError` | An index past the end of a collection, including a sheet index |
| `AlreadyExistsError` | `ValueError` | A name already taken, such as a host function name that is registered or that the evaluator already gives a meaning |
| `RecalcError` | | A failed recalculation (`StatusCode` 4000-4999), including one that follows an applied edit, whose `context` then includes `edit=applied`, and a workbook call made from inside a calculation callback (`StatusCode.GRAPH_RECALC_REENTRANT`) |
| `SecurityError` | | `StatusCode.SECURITY_RESOURCE_LIMIT` (6005): an input or range past one of the engine's own ceilings, not an Excel limit, such as an over-budget file or a styled range above 134,217,728 cells; the error context is `part=<name> requested=<n> limit=<n>` |
| `WorkbookClosedError` | `ValueError` | Any call on a closed workbook or on one of its `Sheet` handles and object handles |

A `FormulaSyntaxError` records where the formula failed: `parse_error` is a `ParseError`, and it is `None` when the engine recorded no position.

| Field | Meaning |
| --- | --- |
| `code` | A `ParseErrorCode`. |
| `start`, `end` | UTF-16 offsets into the text passed in; `end` is exclusive. |
| `line`, `column` | 1-based. |

The same error is raised whichever way the formula enters:

- a cell
- a string starting with `=`
- an ad-hoc evaluation
- a defined name
- a conditional-format or validation formula
- a table column formula
- a pivot calculated field
- `parse_reference`

`#NAME?` is reserved for a well-formed formula that names something unknown.

```python run [Python]
import formulon
from formulon import Workbook, FormulaSyntaxError

with Workbook.create_default() as wb:
    try:
        wb[0].set_formula("A1", "=1+")
    except FormulaSyntaxError as e:
        print(e.code, e.parse_error.column)  # 1000 4
        print(formulon.enum_name(formulon.ParseErrorCode, e.parse_error.code))  # UNEXPECTED_EOF
```

An integer argument is checked before the engine is called: a `float` or a `bool` raises `TypeError`; a negative sheet or collection position raises `IndexOutOfRangeError`; a negative coordinate (row, column) or quantity (count, length) raises `InvalidArgumentError`; an integer wider than the C ABI parameter raises `ValueError`. Packed integer arguments are checked the same way. Excel cell errors are values, not exceptions:

```python run [Python]
from formulon import Workbook, ExcelError, FormulonError

with Workbook.create_default() as source:
    source[0].set_formula("A1", "=1/0")
    saved = source.save()

for blob in (saved, b""):
    try:
        with Workbook.load(blob) as wb:
            v = wb[0]["A1"]
            if isinstance(v, ExcelError):
                print("cell error", v)
    except FormulonError as e:
        print("host failure", e)
# cell error #DIV/0!
# host failure [INVALID_ARGUMENT] Workbook.load bytes must not be empty
```

## Read next

- [Workbook lifecycle](/workbook/lifecycle) — open / mutate / recalc / save.
- [Presentation and geometry](/workbook/presentation) — display text, themes, styles, dimensions, and pagination.
- [Tables and AutoFilter](/workbook/tables-autofilter) — table handles, columns, styles, and AutoFilter ranges.
- [Filters and validation](/workbook/filters-validation) — AutoFilter state and proposed-value checks.
- [Comments and notes](/workbook/comments) — threaded comments, persons and notes.
- [Images and drawings](/workbook/images) — drawing objects, picture anchors and pictures in cells.
- [Shapes](/workbook/shapes) — shapes, text boxes and connectors.
- [Slicers](/workbook/slicers) — table slicers.
- [Sparklines](/workbook/sparklines) — sparkline groups.
- [Python batch recalculation](/scenarios/python-batch) — end-to-end pipeline.
