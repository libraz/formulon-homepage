---
outline: [2, 3]
description: 'Reference for the Formulon C11 ABI: building the library, the fm_workbook_t handle, pointer ownership and lifetime rules, and every function family.'
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# C API

The C11 ABI is the integration surface for a custom language binding or a native host. It is a flat API over an opaque `fm_workbook_t` handle; the shipped Python, CLI, and WASM surfaces use the same model. Records are versioned by size and value types are frozen, as described under [Records and versioning](#records).

The ABI is not shipped as a prebuilt package. Build from source ([Build from source](/development/build-from-source)), include `src/c_api/formulon_c.h`, and link the `formulon_static` archive, or the shared `formulon` library that `-DFM_BUILD_C_API_SHARED=ON` adds. The header is the exhaustive reference; this page covers the ownership and lifetime rules a binding must implement correctly, plus a map of the function families.

Every exported declaration carries the `FM_API` macro. Outside Windows it expands to `__attribute__((visibility("default")))`, because the library is built with hidden visibility. On Windows it is `__declspec(dllexport)` while the library itself is compiled (`FORMULON_BUILDING_DLL`), `__declspec(dllimport)` in a consumer of the shared library (`FORMULON_SHARED`), and empty otherwise. A consumer of the shared library defines `FORMULON_SHARED`; a consumer that links the `formulon_static` archive defines neither macro.

## Minimal workbook round trip

All coordinates are zero-based: the arguments `0, 0, 0` after `wb` are the sheet index, row, and column of `Sheet1!A1`. Check the `fm_status_t` returned by every fallible call. A status of `FM_STATUS_OK` (`0`) means success.

```c
#include "formulon_c.h"
#include <stdint.h>
#include <stdio.h>

static void report_failure(const char *operation, fm_status_t status) {
  fprintf(stderr, "%s: %s: %s\n", operation, fm_get_status_name(status),
          fm_get_last_error_message());
}

int main(void) {
  fm_workbook_t *wb = NULL;
  uint8_t *bytes = NULL;
  size_t len = 0;
  fm_value_t value;

  fm_status_t status = fm_workbook_create_default(&wb);
  if (status != FM_STATUS_OK) { report_failure("create", status); return 1; }

  status = fm_sheet_set_formula(wb, 0, 0, 0, "=SUM(1,2,3)");
  if (status == FM_STATUS_OK) status = fm_sheet_get_value(wb, 0, 0, 0, &value);
  if (status == FM_STATUS_OK && value.kind == FM_VALUE_KIND_NUMBER) printf("%.0f\n", value.u.number);
  if (status == FM_STATUS_OK) status = fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len);
  if (status != FM_STATUS_OK) report_failure("workbook operation", status);

  /* Write `bytes[0..len]` wherever the host stores the .xlsx file. */
  fm_buffer_destroy(bytes);
  fm_workbook_destroy(wb);
  return status == FM_STATUS_OK ? 0 : 1;
}
```

To begin from an existing `.xlsx` or `.xlsb`, call `fm_workbook_load(input_bytes, input_len, NULL, &wb)` in place of `fm_workbook_create_default()`; an `fm_load_options_spec_t` in place of `NULL` sets `profile_id` to load under a profile without making any formula stale. The reader detects the container from its bytes.

`fm_workbook_create_for_profile(profile_id, &wb)` creates one sheet with the selected Excel profile's new-workbook defaults. It records the profile and seeds the locale-specific body and optional phonetic fonts, `Normal` style and first-sheet names, cell-xf alignment, phonetic settings, page margins, and measured Mac row and column defaults. `fm_workbook_create_default()` remains the ordinary Calibri 11 workbook; `fm_workbook_create_empty()` creates a workbook with no sheets; the profile factory writes no theme part, so Excel's default Office theme is used.

A value read recalculates dirty cells first while the workbook is in `FM_CALC_MODE_AUTO` (the default), so the read above needs no `fm_workbook_recalc()` call. `fm_workbook_recalc()` stays as the call that computes dirty cells now, and under `FM_CALC_MODE_MANUAL` a read returns the cached value.

## Records and versioning {#records}

A struct whose first member is `uint32_t struct_size` is a record. The caller sets `struct_size` to `sizeof` the record type it was compiled against, on input and output records alike, with `FM_STRUCT_INIT(T)`: in C it expands to the initializer `{.struct_size = sizeof(T)}`, and in C++ to a call of `fm_struct_init<T>()`. Every other field is zero in both.

```c
fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
name.name = "Rate";
name.formula = "=0.05";
name.local_sheet_id = -1; /* workbook scope */
fm_status_t status = fm_workbook_set_defined_name(wb, &name);
```

A cell rectangle is one value type everywhere, `fm_cell_rect_t` (`first_row`, `first_col`, `last_row`, `last_col`, inclusive and 0-based). Inverted or out-of-grid corners are rejected rather than normalised.

An optional boolean in a `_spec_t` input is an `fm_tristate_t`:

| Value | Number | Meaning |
| --- | --- | --- |
| `FM_TRISTATE_DEFAULT` | 0 | Excel's default |
| `FM_TRISTATE_FALSE` | 1 | false |
| `FM_TRISTATE_TRUE` | 2 | true |

Read records and `_patch_t` booleans stay `int32_t` 0 or 1.

An absent string in a result record reads `NULL`, never `""`. The fields include:

- `fm_comment_t.author`
- `fm_filter_column_t.val_iso` / `max_val_iso`
- `fm_sort_condition_t.custom_list`
- `fm_chart_data_info_t.category_number_format`
- `fm_chart_data_series_info_t.x_number_format`
- `fm_dxf_t.alignment_xml` / `protection_xml`
- `fm_shape_info_t.preset_geometry`

An absent value has one representation per shape:

| Shape | Representation |
| --- | --- |
| A read keyed by a name, id or cell | Takes `int32_t *out_present` before its result and succeeds with `*out_present == 0` when nothing matches. |
| An optional string | Reads `NULL`, with `out_present` beside it when the string is the function's only result. |
| An optional number inside a record | An `int32_t has_<field>` flag before it. |
| An optional enumeration | Reads its `FM_<TYPE>_ABSENT` member (-1). |

No field uses NaN to mean absent.

A patch record carries one `<key>_op` member per key beside the value:

| Op | Effect |
| --- | --- |
| `FM_PATCH_OP_KEEP` (0) | Leaves the key alone. |
| `FM_PATCH_OP_SET` | Writes the value. |
| `FM_PATCH_OP_CLEAR` | Removes it, which only a key that can be cleared accepts (`FM_STATUS_INVALID_ARGUMENT` otherwise). |

A zero-initialized patch changes nothing, and every key is checked before any is applied. Every `_patch_t` record (`fm_iterative_settings_patch_t`, `fm_page_setup_patch_t`, `fm_sheet_view_patch_t`, `fm_sheet_format_defaults_patch_t`, `fm_pivot_field_patch_t`, `fm_pivot_item_patch_t`, `fm_chart_series_patch_t` and the rest) works this way:

```c
fm_iterative_settings_patch_t p = FM_STRUCT_INIT(fm_iterative_settings_patch_t);
p.max_iterations_op = FM_PATCH_OP_SET;
p.max_iterations = 500;               /* the other fields stay FM_PATCH_OP_KEEP (0) */
fm_status_t status = fm_workbook_update_iterative(wb, &p);
```

A `struct_size` below the library's first layout of the record returns `FM_STATUS_INVALID_ARGUMENT`. A larger one is read and written only as far as the library knows the record, and the library never rewrites an output's `struct_size`. A record may gain fields only at its end. Every other struct (coordinates, `fm_value_t`, `fm_color_t`, rectangles, array elements, and structs embedded by value) is a value type and is frozen: it never gains, loses or reorders a field.

`FM_VERSION_MAJOR`, `FM_VERSION_MINOR`, `FM_VERSION_PATCH` and `FM_VERSION_NUMBER` give the header's version at compile time, and `fm_get_version()` and `fm_get_version_number()` give the linked library's at run time. `FM_CHECK_VERSION()` is non-zero when the linked library has the same major and minor version as the header.

The functions 0.19 removed and the ones whose signature it changed are summarized under C ABI in the [upgrading guide](/api/upgrading#c-abi), which links to the full tables.

## Sheet-scoped functions

The C ABI has no sheet handle. A function whose name starts with `fm_sheet_` takes the workbook and a 0-based `sheet_index` before its other arguments: `fm_sheet_set_number(wb, sheet_index, row, col, value)`. The WASM and Python `Sheet` objects wrap exactly these functions and supply the index; their `Table`, `Pivot`, `PivotCache` and `Drawing` handle classes do the same for the table index, pivot index, cache id and object id. Functions named `fm_workbook_*` act on the whole workbook. A `sheet_index` past the last sheet returns `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE`.

## Pointer lifetimes {#lifetimes}

Every pointer a function hands back belongs to one of five lifetime classes, and the function's declaration comment names its class in a `Lifetime:` line using one of three words:

| Lifetime | Meaning |
| --- | --- |
| `static` | Points at process-static storage. Never free it. |
| `transient` | Valid only until the next API call that can invalidate it, which depends on the view class below: a mutation named by the API, the next successful read on the same handle, destruction of the handle, or the next API call on the same thread. Copy the data to keep it. |
| `owned (until <destroy fn>)` | The caller owns the result and releases it with the named function, such as `fm_workbook_destroy`, `fm_buffer_destroy` or `fm_cell_range_destroy`. |

The five classes behind those words:

| Class | Word | Lifetime |
| --- | --- | --- |
| Model-backed view | `transient` | Points into workbook-owned model storage. Valid until the invalidating mutation that the API names, or until `fm_workbook_destroy`. |
| Read-scratch-backed view | `transient` | Points into transient per-handle read storage. The next successful scratch-backed read on the same handle may invalidate it; a call rejected by validation does not refresh the storage. Mutations and handle destruction also invalidate it. |
| Owned snapshot | `owned (until <destroy fn>)` | Returned through a separately owned opaque result handle; valid until that result is destroyed. |
| Static view | `static` | Points at process-static storage and has program lifetime. |
| Thread-local view | `transient` | Points into storage owned by the calling thread; valid until the next API call on that thread. |

Model-backed and scratch-backed views are never allocated for the caller and are never freed. Their exact invalidation boundary is part of each declaration; it is not implied by the C pointer type.

The per-family contracts follow from these words:

| Value | Lifetime |
| --- | --- |
| `fm_workbook_t *` | owned (until `fm_workbook_destroy`); `NULL` is allowed. |
| Byte buffers from `fm_workbook_save`, `fm_workbook_save_with_diagnostics`, `fm_sheet_snapshot_range_xfs`, `fm_sheet_snapshot_drawing` | owned (until `fm_buffer_destroy`), never `free()` or `delete[]`. |
| `fm_value_t.u.text` and text getters | transient: copy before another successful read, any mutation, or handle destruction. |
| Error message and context, `fm_localize_formula` / `fm_canonicalize_formula` results | transient: thread-local, valid until the next API call (or call to either function) on that thread. |
| `fm_get_version()`, `fm_get_status_name()`, `fm_get_error_display_name()`, function names, locale facts | static. |
| `fm_cell_range_t *`, `fm_pagination_t *`, `fm_cf_results_t *`, `fm_cell_nodes_t *`, `fm_pivot_report_t *` | owned (until `fm_cell_range_destroy`, `fm_pagination_destroy`, `fm_cf_results_destroy`, `fm_cell_nodes_destroy`, `fm_pivot_report_destroy`); strings read from a snapshot stay valid until it is destroyed. |

Every call that returns an owned handle or buffer sets the output to `NULL` (and the length to `0`) before validation and leaves it there on failure, and `fm_buffer_destroy(NULL)` is safe. That makes the unconditional cleanup in the example valid.

`fm_sheet_get_cells_in_range()` returns an owned page snapshot through `fm_cell_range_t`. The page contains populated cells and spill phantoms in row-major order; `fm_cell_range_get_cell_count()`, `fm_cell_range_get_cell_at()`, and `fm_cell_range_next_cursor()` read it without touching workbook scratch storage. Later workbook mutations do not change the snapshot. Destroy every successful page with `fm_cell_range_destroy()` and pass its cursor to the next call.

## Errors and threads

Cell-level Excel errors such as `#DIV/0!` are values (`FM_VALUE_KIND_ERROR`), not failed statuses. A non-zero `fm_status_t` reports a host-side failure such as invalid input, an invalid handle, or an I/O error.

A value read recalculates first in Auto mode, so it can also return a recalculation status (`FM_STATUS_GRAPH_*`, 4000-4006). That includes `FM_STATUS_GRAPH_RECALC_REENTRANT` (4005) when the read is called from inside a progress callback. Cells the failed calculation did not finish stay dirty, so the next read tries again.

An entry whose header documentation says `Counted edit` calculates after applying its change when the workbook holds a circular reference and the calculation mode it leaves is `FM_CALC_MODE_AUTO` or `FM_CALC_MODE_AUTO_NO_TABLE` (see [When a workbook with a cycle calculates](/workbook/calculation-settings#cycle-calculation)). Pending cells can be calculated before the change, even when the change is then refused. When the change was applied and the calculation fails, the entry returns the calculation's status, such as an `FM_STATUS_EVAL_*` or `FM_STATUS_GRAPH_*` code or `FM_STATUS_OUT_OF_MEMORY`; the change stays applied and `fm_get_last_error_context()` includes `edit=applied`. A counted edit can run the progress callback and host function callbacks on the calling thread. Called from inside a recalculation or a host function callback, it returns `FM_STATUS_GRAPH_RECALC_REENTRANT` (4005) after its argument checks, in every calculation mode, and applies nothing.

Read `fm_get_last_error_message()` and `fm_get_last_error_context()` before making another API call on the same thread. Both views are thread-local and overwritten by that next call.

### Input and limit failures

Text arguments and struct text fields must be well-formed UTF-8. A binding that holds UTF-16 text passes a lone surrogate through unchanged, so the call is refused the same way. Index, count, and outline-level arguments are range-checked before anything changes.

| Condition | Result |
| --- | --- |
| A surrogate code point, an overlong form, or a truncated sequence in text | `FM_STATUS_BINDING_UTF8ENCODING_ERROR` (7002); the workbook is unchanged |
| An outline level above 7 | `FM_STATUS_INVALID_ARGUMENT` |
| Hiding or removing the only visible sheet | `FM_STATUS_INVALID_ARGUMENT` |
| An `xf_index` outside the cell-XF table | `FM_STATUS_INDEX_OUT_OF_RANGE` |
| An engine ceiling that is not an Excel limit: an oversized or over-budget input, an oversized archive entry, too many archive parts, or a styled range above 134,217,728 cells | `FM_STATUS_SECURITY_RESOURCE_LIMIT` (6005), with `part=<name> requested=<n> limit=<n>` in `fm_get_last_error_context()` |
| The compression-ratio check | `FM_STATUS_IO_ZIP_BOMB` |
| A row or column insert or delete that cuts through a data table, a legacy array block, or a PivotTable, or that would push one of them or a table past the grid edge | `FM_STATUS_PRECONDITION_FAILED` |
| A cell write into a data table's result range | `FM_STATUS_PRECONDITION_FAILED` |

Every binding reports the same statuses. The binding range 7000-7004 holds the invalid-handle, null-pointer, UTF-8, callback and WASM-initialization statuses. The command line reports its own failures through its exit code instead of through statuses.

### Argument checks

An argument is refused by what it addresses, in a fixed order: the handle, then the top-level pointers, then the sheet index, then the remaining arguments.

| Condition | Result |
| --- | --- |
| A sheet index past the last sheet | `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE` (10) |
| An index past the end of any other collection | `FM_STATUS_INDEX_OUT_OF_RANGE` (13) |
| A coordinate or quantity outside its limit | `FM_STATUS_INVALID_ARGUMENT` |
| A NULL top-level pointer | `FM_STATUS_BINDING_NULL_POINTER` |
| A NULL pointer or string inside a record where a value is required | `FM_STATUS_INVALID_ARGUMENT` |

The message of an argument error leads with the C parameter or field (`max_iterations must be in 1..32767`) and names no function. It is for display, not comparison, and a successful call leaves `fm_get_last_error_message()` empty.

A read by natural key (a defined name, a hyperlink, a person) reports a missing key as `out_present = 0`, while removing a record by a key that does not exist returns `FM_STATUS_NOT_FOUND`.

### Threads

A workbook handle belongs to one external caller thread at a time. Do not concurrently read, mutate, or recalculate the same handle.

A value read can calculate, so the owner-thread rule covers reads exactly as it covers mutations: under `FM_CALC_MODE_AUTO` and `FM_CALC_MODE_AUTO_NO_TABLE` a read first recalculates dirty cells and can invoke the progress callback. `fm_workbook_recalc_parallel()` may create internal worker threads for one call, but it does not make independent calls on that handle safe. Separate handles can be driven concurrently.

### Formula syntax failures {#parse-errors}

A formula that does not parse returns a parser status (1000-1014) from every entry point a formula enters through:

- cell formulas
- ad-hoc evaluation
- defined names
- conditional-format and data-validation formulas
- table column formulas
- pivot calculated fields and items
- `fm_workbook_parse_reference`
- `fm_localize_formula`
- `fm_canonicalize_formula`

`fm_get_last_parse_error(int32_t *out_present, fm_parse_error_info_t *out)` then reads the position of the failure on the calling thread; set `out->struct_size` first. It returns `FM_STATUS_OK` in both cases:

| Last call | `*out_present` | `*out` |
| --- | --- | --- |
| Recorded a syntax failure | `1` | Filled. |
| Recorded none | `0` | Every field after `struct_size` is zeroed. |

Every other call clears the record, so read it right after the failing call.

`fm_parse_error_info_t` carries:

| Field | Meaning |
| --- | --- |
| `code` | An `fm_parse_error_code_t`, 0 to 36. |
| `start`, `end` | UTF-16 code units into the text passed in, `end` exclusive. |
| `line`, `column` | 1-based. |

For a record argument, `fm_get_last_error_context()` names the field (`field=formula2`). `#NAME?` is only for a well-formed formula that names something unknown.

The status follows from the parse error code:

| Status | Parse error codes |
| --- | --- |
| `FM_STATUS_PARSER_UNTERMINATED_STRING` (1001) | `LEXER_UNTERMINATED_STRING` |
| `FM_STATUS_PARSER_INVALID_NUMBER` (1003) | `LEXER_INVALID_NUMBER_LITERAL` |
| `FM_STATUS_PARSER_INVALID_REFERENCE` (1004) | `LEXER_INVALID_REFERENCE`, `INVALID_REFERENCE`, `INVALID_RANGE` |
| `FM_STATUS_PARSER_INVALID_SHEET_NAME` (1005) | `LEXER_UNTERMINATED_SHEET_QUOTE` |
| `FM_STATUS_PARSER_MISMATCHED_BRACKETS` (1006) | `UNBALANCED_BRACKETS`, `UNBALANCED_BRACES`, `EXPECTED_CLOSE_PAREN` |
| `FM_STATUS_PARSER_EXCESSIVE_NESTING` (1007) | `NESTED_FORMULA_TOO_DEEP` |
| `FM_STATUS_PARSER_INVALID_ARRAY_LITERAL` (1009) | `ARRAY_ROW_MISMATCH`, `EXPECTED_COMMA_OR_SEMI_IN_ARRAY` |
| `FM_STATUS_PARSER_INVALID_STRUCT_REF` (1010) | `STRUCTURED_REF_INVALID` |
| `FM_STATUS_PARSER_BOM_NOT_SUPPORTED` (1013) | `ENTRY_BOM_NOT_SUPPORTED` |
| `FM_STATUS_PARSER_TOO_MANY_ERRORS` (1014) | `TOO_MANY_ERRORS` |
| `FM_STATUS_PARSER_UNEXPECTED_TOKEN` (1000) | every other code, including the `LEXER_*` codes not listed above, `UNEXPECTED_TOKEN`, `UNEXPECTED_EOF`, the `LET_*` and `LAMBDA_*` codes, and the `ENTRY_*` refusals |

Statuses 1002, 1008, 1011 and 1012 are never returned for a syntax failure.

## Selected contracts

### Verbs and singleton parts

Four verbs have fixed meanings:

| Verb | Meaning |
| --- | --- |
| `remove` | Deletes one element and returns `FM_STATUS_NOT_FOUND` when it is absent. Keyed by a range (`fm_sheet_remove_merge`, `fm_sheet_remove_hyperlink`), it deletes every element that intersects the range. |
| `clear` | Empties a collection and is a no-op when the collection is already empty. |
| `reset` | Returns one property to its default. |
| `set` | Replaces a singleton part (a sheet's protection or AutoFilter, a chart legend, the pinned clock) with a record, or removes it with `NULL`, which is a no-op when the part is absent. |

`update_<x>` merges a `_patch_t` into a singleton part.

A per-key singleton (a page break at a row or column) takes the key beside the record, and `NULL` removes the element at that key, as a no-op when there is none.

### Profiles and colors

`fm_workbook_get_profile_id()` and `fm_workbook_set_profile_id()` read and select the Excel profile by its id string (`{mac,win}-365-<locale>`, 28 ids); the getter's pointer is static.

Every colour field of a record is an `fm_color_t` (`kind`, `argb` as AARRGGBB, `theme`, `tint`, `indexed`). A theme, indexed or auto colour is a selector that `fm_workbook_resolve_color` renders.

The fill and line colour of a chart or shape is an `fm_drawing_color_t`: an `fm_color_t` `base`, its `transforms` and `transform_count`, and the rendered `resolved` and `resolved_transparency_pct` behind their `has_` flags.

### Iterative calculation and the pinned clock

`fm_workbook_get_iterative()` fills an `fm_iterative_settings_info_t` with `enabled`, `max_iterations`, and `max_change`. `fm_workbook_update_iterative()` takes an `fm_iterative_settings_patch_t` in which a field with `FM_PATCH_OP_KEEP` (the zero value) keeps its setting and `FM_PATCH_OP_SET` writes it. `max_iterations` must be 1..32767, and 0 or a larger value returns `FM_STATUS_INVALID_ARGUMENT` instead of being clamped.

`fm_workbook_set_pinned_now()` pins the clock to an `fm_civil_time_t`, and passing `NULL` releases it.

`fm_workbook_set_calc_mode()` and the setters for iterative settings, profile, pinned clock, date system, Compatibility Version and full precision are counted edits: in a workbook that holds a circular reference they calculate while the mode is automatic, and selecting `FM_CALC_MODE_AUTO` or `FM_CALC_MODE_AUTO_NO_TABLE` calculates too. Selecting `FM_CALC_MODE_MANUAL` does not. To apply several edits as one calculation, save the mode, select manual, make the edits and restore the mode:

```c
int32_t mode = 0;
fm_workbook_get_calc_mode(wb, &mode);
fm_workbook_set_calc_mode(wb, FM_CALC_MODE_MANUAL);
/* edits */
fm_status_t rc = fm_workbook_set_calc_mode(wb, mode); /* calculates once */
```

`fm_sheet_get_circular_reference_count()` and `fm_sheet_get_circular_reference_at()` list the cells of a sheet that sit in an unresolved circular reference, in row-major order. A loaded workbook fills the list before any recalculation.

### Workbook location

`fm_workbook_get_location()` reads where the workbook is saved into an `fm_workbook_location_t` (`directory`, `NULL` without a folder, and `file_name`; `out_present` 0 when unset), and `fm_workbook_set_location()` sets it or, with `NULL`, unsets it. The folder is stored in a canonical POSIX, drive (`C:/a`) or UNC (`//server/share/a`) form.

The location is metadata only. It drives:

- `CELL("filename")`
- `CELL("address")` for other sheets
- the `Book.xlsx!Name` spelling
- the folder path and relative hyperlink targets written into a saved file

### Sheet visibility and view

`fm_sheet_set_visibility()` accepts `FM_SHEET_VISIBILITY_VISIBLE`, `FM_SHEET_VISIBILITY_HIDDEN`, or `FM_SHEET_VISIBILITY_VERY_HIDDEN`, and `fm_sheet_get_visibility()` reads the three-state value.

`fm_sheet_get_view()` fills an `fm_sheet_view_info_t`, and `fm_sheet_update_view()` takes an `fm_sheet_view_patch_t`. An unfrozen split is `split_x_twips` / `split_y_twips` (its position in twips, `0` for no split on that axis), and a new workbook's first sheet reads `tab_selected` 1.

### Print setters

Typed worksheet print setters cover page setup, margins, print options, header/footer, print area, print titles, and manual row/column breaks (`fm_sheet_update_page_setup`, which carries the fit-to-page flag, `fm_sheet_update_page_margins`, `fm_sheet_update_print_options`, `fm_sheet_update_header_footer`, `fm_sheet_set_print_area`, `fm_sheet_set_print_titles`, `fm_sheet_set_row_break`, and `fm_sheet_set_column_break`). `fm_sheet_get_print_options` and `fm_sheet_get_header_footer` read the print options and the header and footer back.

The `_xml` setters (`fm_sheet_set_page_setup_xml` and its siblings) validate well-formed, bounded fragments before storing them.

### Range formats and the cell ceiling

`fm_sheet_set_range_xf_index()` applies one style XF index over an inclusive rectangle of up to 134,217,728 cells. A larger rectangle that is not a whole row or column selection returns `FM_STATUS_SECURITY_RESOURCE_LIMIT` and changes nothing, after `xf_index` is checked (`FM_STATUS_INDEX_OUT_OF_RANGE`). Whole rows or whole columns are written as row or column formats and add no cells, and `fm_sheet_remap_range_xfs()` follows the same ceiling.

### Hyperlinks

`fm_sheet_set_hyperlink(wb, sheet_index, hl)` takes the link with the rectangle it covers in `hl->rect`; it has no cell arguments, and `hl` must not be `NULL`. A link on exactly that rectangle is replaced in place, any other is appended, and overlapping links coexist.

Every cell of the rectangle takes Excel's Hyperlink cell style (the Normal font underlined in theme colour 10; fill, number format, border, alignment and protection kept). An empty top-left cell receives `display`, else the stored target, else `location`.

`fm_sheet_remove_hyperlink(wb, sheet_index, range)` removes every link that intersects `range`, each one whole, and resets every cell of each removed link's rectangle to cell format 0, including cells a remaining link covers. It returns `FM_STATUS_NOT_FOUND` when no link intersects. A rectangle to format above 134,217,728 cells that is not a whole column or row returns `FM_STATUS_SECURITY_RESOURCE_LIMIT` and changes nothing.

`fm_sheet_insert_hyperlink_at()` and `fm_sheet_remove_hyperlink_at()` address one link by its position in the sheet's hyperlink list (`fm_sheet_get_hyperlink_at()` order) and edit the list only, with no cell text or format written and the target stored verbatim. An `index` equal to the count appends.

### Pivot items and number formats

`fm_sheet_add_pivot_field_item_by_cache_index()` addresses a manual-filter item by its cache shared-item index. It is the form that can express a blank pivot member; the label-based `fm_sheet_add_pivot_field_item()` cannot identify that member with an empty string.

A pivot `number_format` (`fm_pivot_data_field_t` and `fm_pivot_field_patch_t`) is a number-format code such as `0.00%`. A string of digits is read as a format code too, not as a number-format id.

### Runtime ids

A table or pivot index changes when others are added or removed. `fm_sheet_get_table_runtime_id` and `fm_sheet_get_pivot_runtime_id` return an id that stays with the object for the life of the workbook handle (non-zero, never reused, not saved). `fm_workbook_resolve_table_runtime_id` and `fm_sheet_resolve_pivot_runtime_id` map it back to the current index, returning `FM_STATUS_NOT_FOUND` once the object is gone.

### External workbook references

External workbook references are metadata and cached-value inputs. The XLSX and XLSB readers accept both index-spelled references such as `[1]Sheet1!A1` and named/path-spelled references such as `[Book1.xlsx]Sheet1!A1`; the engine resolves the value already cached in the package and never opens the referenced workbook or performs network I/O. `fm_workbook_get_external_link_count()` and `fm_workbook_get_external_link_at()` expose the link records for a host-side compatibility check.

### Pagination

`fm_sheet_paginate()` returns an owned `fm_pagination_t` snapshot. In addition to page count, declared print-area rectangles, and horizontal / vertical break positions, the getters expose paper size and orientation, margins, printable rectangle, scale, page order, repeated print titles, each physical page layout, and whether each break was manual. A missing declared print area remains empty even when pagination falls back to the used range. Destroy the result with `fm_pagination_destroy()`.

### FFI layouts

A binding that mirrors a record in an FFI layout takes the field order, sizes and padding from `formulon_c.h`, which is authoritative. A record's `struct_size` covers the layout the client was compiled against, so a client built against an older header keeps working with a newer library; a value type's layout never changes. `fm_locale_facts_info_t` carries `collation_measured`, which distinguishes measured text collation from other locale facts.

### Sheet format defaults

`fm_sheet_format_defaults_t` has these fields, in order:

- `default_column_width_chars`
- `default_row_height_pt`
- `base_column_width_chars`
- `has_default_column_width_chars`
- `has_default_row_height_pt`
- `custom_height`
- `zero_height`
- `effective_default_column_width_chars`
- `effective_default_row_height_pt`
- `effective_visible_row_height_pt`

Column widths are stored widths with the column padding included, as `<col width>` holds them, and heights are points.

`fm_sheet_get_format_defaults()` fills the effective fields using either the stored defaults or the values derived from `base_column_width_chars` and the Normal font (Calibri 11 with base width 8 stores `9.140625`, shown as 8.43). Without a declared default row height, `effective_default_row_height_pt` is the Normal font's row height on the profile's host, 15 points for Calibri 11 under a Windows profile; print layout still uses `102/7` points for such a sheet, as [Presentation and geometry](/workbook/presentation#sheet-defaults) describes, along with the Mac-profile rule for a declared default without `custom_height`. `effective_visible_row_height_pt` is the height a row without its own height takes when it is shown, which differs from `effective_default_row_height_pt` only on a sheet that hides rows by default.

`fm_sheet_update_format_defaults()` takes an `fm_sheet_format_defaults_patch_t` (a `_op` member beside each of `default_column_width_chars`, `default_row_height_pt`, `base_column_width_chars`, `custom_height` and `zero_height`) and rejects negative, NaN, or infinite stated values. Setting `default_row_height_pt` also sets `custom_height`, and clearing it clears `custom_height`, unless the same patch states `custom_height`. The effective fields are output only.

### Locale and text

Function metadata is structural and locale-invariant. Use the profile-based helpers when a host needs Excel's display spelling:

```c
/* Status checks omitted. */
const char* localized = NULL;
const char* canonical = NULL;
const char* shown = NULL;
const char* stored = NULL;
char shown_copy[256];
fm_locale_facts_info_t facts = FM_STRUCT_INIT(fm_locale_facts_info_t);

fm_localize_function_name("SUM", "mac-365-de_DE", &localized);        /* "SUMME" */
fm_canonicalize_function_name(localized, "mac-365-de_DE", &canonical); /* "SUM" */
fm_localize_formula("=SUM(1.5,TRUE)", "mac-365-de_DE", NULL, &shown);
/* The next call reuses the thread-local buffer `shown` points into. */
snprintf(shown_copy, sizeof shown_copy, "%s", shown);
fm_canonicalize_formula(shown_copy, "mac-365-de_DE", NULL, &stored);
fm_get_locale_facts("mac-365-de_DE", &facts);
```

All five functions take a profile id, not a numeric locale code. The formula functions take an `fm_reference_notation_spec_t` (`NULL` keeps A1); its `r1c1`, `has_base`, `base_row` and `base_col` spell references in the profile's R1C1 form, and `fm_workbook_parse_reference()` reads reference text with the same record.

`fm_locale_facts_info_t` reports separators, Boolean names, date order, currency, `measured`, and the separate `collation_measured` flag; only `mac-*` profiles have measured text collation.

`fm_compare_text(a, b, strength, profile_id, &order)` writes `-1`, `0`, or `1` for two UTF-8 texts under `FM_COLLATION_STRENGTH_COMPARE`, `FM_COLLATION_STRENGTH_DYNAMIC`, or `FM_COLLATION_STRENGTH_CLASSIC_EXACT`.

`fm_get_collation_classes(values, count, strength, profile_id, class_ids, &class_count)` writes one dense class id per `fm_value_t`, ascending in SORT order and meaningful only within that call. Both take the strength before the profile id, as the JavaScript and Python functions do. [Text collation](/compatibility/text-collation) defines the folds and class rules.

### Setting formulas

`fm_sheet_set_formula()` validates formula text before changing the cell. A malformed formula returns a parser status (see [Formula syntax failures](#parse-errors)) and leaves the previous formula and cached state unchanged. A malformed formula already present in an XLSX or XLSB file is loaded as stored text; recalculation exposes `#NAME?` as a cell error rather than failing the workbook load.

### Named styles

Named styles use `fm_cell_style_t` with `name`, `style_xf_index`, `has_builtin_id`, `builtin_id`, `outline_level`, `hidden`, and `custom_builtin`. Read them with `fm_workbook_get_cell_style_at()` or, by name, `fm_workbook_get_cell_style()`, and write them with `fm_workbook_set_cell_style()`.

| Field | Meaning |
| --- | --- |
| `style_xf_index` | Indexes the named-style `cellStyleXfs` table. |
| `builtin_id` | `0..53`, read only when `has_builtin_id` is set; otherwise the style is custom. |
| `outline_level` | `0..6` for the built-in `RowLevel_n` / `ColLevel_n` styles and `0` otherwise. |
| `name` | The returned `name` is workbook-owned; the setter copies its input. |

### Cell XF indices and snapshots

Row and column styles (`fm_sheet_set_column_xf_index()`, `fm_sheet_set_row_xf_index()` and their `reset` counterparts), `fm_sheet_reset_cell_xf_index()`, and the `fm_sheet_get_range_xf_bases()` / `fm_sheet_get_range_xf_bases_excluding()` → `fm_sheet_remap_range_xfs()` edit with its `fm_sheet_snapshot_range_xfs()` / `fm_sheet_restore_range_xfs()` undo capture follow the rules in [Styles and workbook settings](/workbook/styles).

`fm_sheet_get_cell_xf_indices()` lists every stored cell of `range` whose cell XF is not 0, row-major, as `fm_xf_cell_t`, format-only cells outside the used range included, and a call with `capacity == 0` returns only the count. `range` is required: `NULL` returns `FM_STATUS_BINDING_NULL_POINTER`, so pass the whole grid to list every stored cell. The call has no cell ceiling; read a sheet formatted over a large rectangle range by range.

`fm_sheet_get_show_phonetic_cells()` lists, the same way and with the same required `range`, the cells whose Show Phonetic flag is set (the flag `fm_sheet_get_cell_show_phonetic()` reads), blanks that carry only the flag included.

A blank cell is stored only while it has a format of its own, a non-default one or an explicit default that overrides a row or column format. `fm_sheet_get_cell_count()` counts and `fm_sheet_get_cell_at()` enumerates exactly those cells with the cells that hold content, listing a format-only coordinate as a blank value with a `NULL` formula.

The snapshot is an opaque byte buffer released with `fm_buffer_destroy()`.

`fm_sheet_update_cell_format()` applies an `fm_cell_format_patch_t` to a selection: each value field carries a keep, set or clear op, the font, fill, border, alignment and protection groups have their own patch structs, and the whole patch is checked before any write, so a failure changes nothing. It follows the font rules of `updateCellFormat` in [Styles and workbook settings](/workbook/styles).

Theme script fonts (`fm_workbook_get_theme_script_font_count()` / `_at()`, `fm_workbook_set_theme_script_font()`) follow [Presentation and geometry](/workbook/presentation).

## Function families

Every declaration in `formulon_c.h` that returns a pointer states its `Lifetime:` beside it. The tables below are generated from every `FM_API` declaration in `src/c_api/formulon_c.h`. A summary is the first sentence of the declaration's Doxygen comment; declarations grouped under one comment share its summary.

Below each function table, a second table lists the types of that section: structs, enums, opaque handles, typedefs, callbacks and the public `FM_` macros. Expand a row to see a struct's fields with the comment above or beside each one, or an enum's constants with their values. The `FM_STATUS_*` codes of `formulon_status.h` are listed as the values of `fm_status_t` under [Error types](#error-types). Types that no section claims are under [Common types](#common-types).

::: info Reference source
These tables are generated from the core source for documentation target {{ reference.version }}. The <a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">source commit</a> is pinned so WASM, Python, and C declarations describe the same revision. Demos use published packages and display their runtime version separately.
:::

### Library, diagnostics and logging {#library}

<ApiReferenceTable surface="c" family="library" />

<ApiReferenceTable surface="c" family="library" kind="types" />

### Workbook lifecycle and I/O {#lifecycle}

<ApiReferenceTable surface="c" family="lifecycle" />

<ApiReferenceTable surface="c" family="lifecycle" kind="types" />

### Sheets and structure {#sheets}

<ApiReferenceTable surface="c" family="sheets" />

<ApiReferenceTable surface="c" family="sheets" kind="types" />

### Cells {#cells}

<ApiReferenceTable surface="c" family="cells" />

<ApiReferenceTable surface="c" family="cells" kind="types" />

### Recalculation {#calculation}

<ApiReferenceTable surface="c" family="calculation" />

<ApiReferenceTable surface="c" family="calculation" kind="types" />

### Host functions {#host-functions}

<ApiReferenceTable surface="c" family="host-functions" />

<ApiReferenceTable surface="c" family="host-functions" kind="types" />

### Read-only evaluation {#evaluation}

<ApiReferenceTable surface="c" family="evaluation" />

### Profiles, locale and text {#profiles}

<ApiReferenceTable surface="c" family="profiles" />

<ApiReferenceTable surface="c" family="profiles" kind="types" />

### Defined names {#names}

<ApiReferenceTable surface="c" family="names" />

<ApiReferenceTable surface="c" family="names" kind="types" />

### Tables {#tables}

<ApiReferenceTable surface="c" family="tables" />

<ApiReferenceTable surface="c" family="tables" kind="types" />

### Dependencies, spills and external links {#dependencies}

<ApiReferenceTable surface="c" family="dependencies" />

<ApiReferenceTable surface="c" family="dependencies" kind="types" />

### Sheet view and protection {#view}

<ApiReferenceTable surface="c" family="view" />

<ApiReferenceTable surface="c" family="view" kind="types" />

### Rows, columns and geometry {#rows-columns}

A row or column setter takes an inclusive 0-based span `first, last` after `sheet_index`, as in `fm_sheet_set_column_width(wb, sheet_index, first, last, width_chars)` and `fm_sheet_set_row_outline`. The row and column inserts and deletes take the same span. `last < first`, or a `last` past the last column (16383) or row (1048575), returns `FM_STATUS_INVALID_ARGUMENT`, and a rejected call leaves the layout as it was. `fm_sheet_set_column_width` merges its width into the existing overrides: on overlapping columns the new width takes precedence, and the non-overlapping parts of earlier entries are kept.

<ApiReferenceTable surface="c" family="rows-columns" />

<ApiReferenceTable surface="c" family="rows-columns" kind="types" />

### Display text {#display}

<ApiReferenceTable surface="c" family="display" />

<ApiReferenceTable surface="c" family="display" kind="types" />

### Styles {#styles}

<ApiReferenceTable surface="c" family="styles" />

<ApiReferenceTable surface="c" family="styles" kind="types" />

### Themes and colors {#themes}

<ApiReferenceTable surface="c" family="themes" />

<ApiReferenceTable surface="c" family="themes" kind="types" />

### Merges {#merges}

<ApiReferenceTable surface="c" family="merges" />

### Comments and hyperlinks {#comments-links}

<ApiReferenceTable surface="c" family="comments-links" />

<ApiReferenceTable surface="c" family="comments-links" kind="types" />

### Threaded comments and persons {#threaded-comments}

<ApiReferenceTable surface="c" family="threaded-comments" />

<ApiReferenceTable surface="c" family="threaded-comments" kind="types" />

### AutoFilter {#filters}

<ApiReferenceTable surface="c" family="filters" />

<ApiReferenceTable surface="c" family="filters" kind="types" />

### Data validation {#validation}

<ApiReferenceTable surface="c" family="validation" />

<ApiReferenceTable surface="c" family="validation" kind="types" />

### Conditional formats {#conditional-formats}

<ApiReferenceTable surface="c" family="conditional-formats" />

<ApiReferenceTable surface="c" family="conditional-formats" kind="types" />

### Images and drawings {#images}

<ApiReferenceTable surface="c" family="images" />

<ApiReferenceTable surface="c" family="images" kind="types" />

### Charts {#charts}

<ApiReferenceTable surface="c" family="charts" />

<ApiReferenceTable surface="c" family="charts" kind="types" />

### Print settings and pagination {#print}

<ApiReferenceTable surface="c" family="print" />

<ApiReferenceTable surface="c" family="print" kind="types" />

### PivotTables {#pivots}

<ApiReferenceTable surface="c" family="pivots" />

<ApiReferenceTable surface="c" family="pivots" kind="types" />

### Pivot caches {#pivot-caches}

<ApiReferenceTable surface="c" family="pivot-caches" />

<ApiReferenceTable surface="c" family="pivot-caches" kind="types" />

### Error types {#error-types}

Status codes, error classes, parse-error positions and the cell-error ordinals. What each status means is on [Error model](/compatibility/errors).

<ApiReferenceTable surface="c" family="errors" kind="types" />

### Common types {#common-types}

Types that several sections use: values, cell addresses and rectangles, and sheet references.

<ApiReferenceTable surface="c" family="common-types" kind="types" />

## Where to go next

- [Sheets, cells and structure](/workbook/operations) — coordinate model and edits.
- [Styles and workbook settings](/workbook/styles) — styles, workbook settings and protection.
- [Names, merges, hyperlinks and outlines](/workbook/names-links) — defined names and the other per-sheet structures.
- [Presentation and geometry](/workbook/presentation) — display text, themes, styles, dimensions, and pagination.
- [Tables and AutoFilter](/workbook/tables-autofilter) — table handles, columns, styles, and AutoFilter ranges.
- [Filters and validation](/workbook/filters-validation) — AutoFilter state and proposed-value checks.
- [Comments and notes](/workbook/comments) — threaded comments, persons and notes.
- [Images and drawings](/workbook/images) — drawing objects, picture anchors and pictures in cells.
- [Shapes](/workbook/shapes) — shapes, text boxes and connectors.
- [Slicers](/workbook/slicers) — table slicers.
- [Sparklines](/workbook/sparklines) — sparkline groups.
- [Recalculation](/workbook/recalculation) — dirty cells, iterative calculation, and clock-dependent functions.
- [File formats](/workbook/file-formats) — XLSX/XLSB choice and preservation boundaries.
- [Build from source](/development/build-from-source) — build the native library and tools.
