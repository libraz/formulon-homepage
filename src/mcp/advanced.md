---
description: Look up Excel function names by profile, then find and call engine methods on a session's workbook, sheets and other handles through formulon-mcp.
---

# Advanced Workbook API

The dedicated MCP tools cover common workbook work. The server declares a dependency range on `@libraz/formulon`; confirm the installed engine version in each catalog response.

`formulon_workbook_api` and `formulon_workbook_call` expose a controlled route to the rest of the installed Formulon engine: the `Workbook`, the sheet, table, PivotTable, chart, and other handles reached from it, and the engine's module functions. The API catalog is read from the package that the server actually loaded, including its signatures, documentation, access mode, and referenced TypeScript declarations.

Discover the method first, then call the exact installed signature.

## Function lookup and Excel profiles

Use `formulon_function_lookup` for function names, metadata, and locale conversion. `operation` is one of `names`, `metadata`, `localize`, `canonicalize`, `localizeFormula`, `canonicalizeFormula`, or `localeFacts`. `profile` is an [Excel profile](/mcp/workflow#excel-profile) id such as `win-365-de_DE` and selects the target; it defaults to the session's profile. `metadata` is locale-invariant, and `names` lists the canonical function names. The response is `{session, method, result}`, where `method` names the engine function that ran (`Formulon.localizeFormula`) and `result` is its return value.

| Operation | Input | Result |
| --- | --- | --- |
| `localize`, `canonicalize` | `name` | A single function name translated to or from the profile's spelling. Excel localizes function names for de_DE, fr_FR, es_ES, es_MX, pt_BR, ru_RU, it_IT, and nl_NL; other profiles keep English names. |
| `localizeFormula`, `canonicalizeFormula` | `formula` | A whole formula rewritten between the stored English form and the profile's spelling, including separators and decimal literals. Optional `r1c1`, `baseRow` and `baseCol` switch the profile side to R1C1. |
| `localeFacts` | none | Separators, boolean names, date order, currency layout, localized error names, `measured`, and `collationMeasured`. |

```json
{
  "name": "formulon_function_lookup",
  "arguments": {
    "sessionId": "work",
    "operation": "localizeFormula",
    "formula": "=SUM(A1,1.5)",
    "profile": "win-365-de_DE"
  }
}
```

With `de_DE`, `=SUM(A1,1.5)` becomes `=SUMME(A1;1,5)`, and `canonicalizeFormula` reverses it.

With `r1c1: true`, references on the profile side use the profile's R1C1 letters and brackets, and `canonicalizeFormula` reads them back into A1. A relative reference is measured from the zero-based cell `baseRow`, `baseCol`, which are given together: at base 4, 4 (cell E5), `=SUM(C3,$B$2)` becomes `=SUMME(Z(-2)S(-2);Z2S2)` in `de_DE` and `=SUM(R[-2]C[-2],R2C2)` in `en_US`. An absolute reference needs no base (`=$C$3` becomes `=R3C3`), and a relative reference without one fails. A base without `r1c1` keeps A1. See [R1C1 references](/workbook/language#r1c1).

## Discover, describe, then call

Search the live catalog by method name, target kind, signature text, or source documentation:

```json
{
  "name": "formulon_workbook_api",
  "arguments": {
    "operation": "search",
    "query": "pivotLayout",
    "limit": 20,
    "offset": 0
  }
}
```

Search returns the loaded engine `version`, the operation, the trimmed `query`, `total`, `count`, `truncated`, and a `methods` array. `limit` defaults to 20 and is capped at 100. `offset` is zero-based. The query is a case-insensitive substring match against method names, target kinds, signatures, and documentation; an omitted or empty query pages through the whole catalog. Each method entry names the handle it belongs to:

```json
{
  "name": "getLayout",
  "target": { "kind": "Pivot", "keys": ["sheet", "pivot"] },
  "signature": "getLayout(): PivotLayout",
  "description": "Returns the pivot's layout, computed from its cache records; ...",
  "access": "read"
}
```

Describe one method before constructing positional arguments. `method` is `Kind.method`, or a bare name when only one kind has a method of that name:

```json
{
  "name": "formulon_workbook_api",
  "arguments": {
    "operation": "describe",
    "method": "Sheet.addTable"
  }
}
```

The response has one catalog method plus `declarations`. Declarations include the source description and TypeScript declaration for referenced records and enums; handle kinds are not expanded, because each is a target described by its own methods. The server bounds declarations by count, reference depth, and character totals; `declarationsTruncated` and `truncation` state when the result is incomplete. A bare name that several kinds share fails and lists the qualified names:

```text
InvalidArgument: update exists on several targets; name one of Table.update, Drawing.update, Picture.update, Chart.update, Shape.update, Slicer.update
{"code":"InvalidArgument","message":"update exists on several targets; name one of Table.update, Drawing.update, Picture.update, Chart.update, Shape.update, Slicer.update","context":""}
```

First open a session with `formulon_open_workbook` and `{ "sessionId": "work" }`. Call the method with that session, a `target` built from the catalog entry (its `kind` plus a value for each of its `keys`), and a positional JSON array:

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "target": { "kind": "Sheet", "sheet": 0 },
    "method": "addMerge",
    "args": ["A1:D1"]
  }
}
```

A key takes what the accessor on the way takes: `sheet` is a sheet index or name, `pivot` a PivotTable name or index on that sheet, `pivotCache` a cache id, `table` a table name, and the drawing keys an `objectId`.

An omitted `target` addresses the workbook; `{ "kind": "Formulon" }` addresses the engine's module functions. `args` defaults to an empty array.

The MCP tool does not translate argument order, fill defaults, or convert enum member names; a method that the target kind does not have, or a target without one of its keys, fails before the engine is called:

```text
NotFound: Workbook.addMerge is not a callable method (see formulon_workbook_api)
{"code":"NotFound","message":"Workbook.addMerge is not a callable method (see formulon_workbook_api)","context":""}
```

```text
InvalidArgument: target Sheet needs the key sheet
{"code":"InvalidArgument","message":"target Sheet needs the key sheet","context":""}
```

A practical agent prompt is:

> Find the installed Formulon method for reading the current sheet view. Describe it, call it for sheet index 0, and report the result without changing the workbook.

The agent should search for the sheet view, find `getView` on the `Sheet` kind, describe `Sheet.getView`, then call it with `target: { "kind": "Sheet", "sheet": 0 }` and `args: []`. This keeps a release that changes a TypeScript record or enum from silently receiving stale hand-written arguments.

## What is callable {#what-is-allowlisted}

The callable set is not a hand-written list. The server parses the TypeScript declarations of the installed `@libraz/formulon` package and starts from the `Workbook` interface.

Every interface a reachable kind hands out, through a one-argument accessor named after it (`sheet(key)` returns a `Sheet`) or through a property of that type (`ooxml`), becomes a handle kind, and the keys of the accessors on the way become the target's keys.

The engine module's own functions form the `Formulon` kind. A method enters the catalog unless one of these rules removes it:

- **Owned by another tool.** `dispose` and every `save*` method stay out, because closing and saving go through the session's bookkeeping. Use `formulon_close_workbook`, and `formulon_save_session` with an explicit `outputPath`.
- **Not expressible in JSON.** A signature that carries raw bytes (`Uint8Array`, `BytesInput`), a callback, a `Map`, or an iterator stays out: `applyTheme`, `saveTheme`, `setIterativeProgress`, `Sheet.addPicture`, `Sheet.restoreDrawing`, `Sheet.iterRows`, `Picture.snapshot`, `Chart.snapshot`, `SheetOoxml.snapshotRangeXfs`, `restoreRangeXfs` and `remapRangeXfs`, and `Formulon.getImageInfo` and `setLogSink`. Use [image operations](/mcp/drawings#images) (`formulon_image_operation`) to insert a picture file or retrieve picture bytes.

The catalog lists these kinds:

| Kind | Target keys | Reached through | Covers |
| --- | --- | --- | --- |
| `Workbook` | none (or omit `target`) | the session's workbook | sheets, recalculation and calculation settings, the clock pin, profile, defined names, people, pivot caches, cell and table styles, theme, workbook protection |
| `Sheet` | `sheet` | `Workbook.sheet` | values and formulas, row and column structure, dimensions, view, selection, protection, merges, comments, hyperlinks, validation, conditional formatting, AutoFilter, page setup and pagination, sparklines, data tables, and the lists and constructors of tables, PivotTables, charts, shapes, slicers |
| `Table` | `table` | `Workbook.table` | table properties, style options, columns, AutoFilter |
| `PivotCache` | `pivotCache` | `Workbook.pivotCache` | worksheet source, refresh, fields, calculated fields and items, shared items, records |
| `Pivot` | `sheet`, `pivot` | `Sheet.pivot` | layout and projection, fields and axes, field order, data fields, filters, grouping, totals, style options |
| `Drawing` | `sheet`, `drawing` | `Sheet.drawing` | anchor and properties shared by every drawing |
| `Picture`, `Chart`, `Shape`, `Slicer` | `sheet` plus `picture`, `chart`, `shape`, or `slicer` | `Sheet.picture`, `Sheet.chart`, `Sheet.shape`, `Sheet.slicer` | the drawing's own properties and z-order; `Chart` adds type, title, legend, axes, series, points, plot, filters, source, and chart data |
| `WorkbookOoxml` | none | `Workbook.ooxml` | font, fill, border, number-format, cell XF, cell-style XF, and differential-format records |
| `SheetOoxml` | `sheet` | `Sheet.ooxml` | raw `<pageSetup>`, margins, print options, header/footer, `<sheetPr>` and AutoFilter XML, and row, column, cell, and range XF indexes |
| `Formulon` | none | the engine module | formula evaluation, civil-time conversion, function names and metadata, name and formula localization, locale facts, text collation, profile ids |

`formulon_workbook_api` is the authority for the exact members. A kind or method that a later engine release adds appears there without a server change, and a removed one disappears.

Each catalog entry carries `access`. The server's ledger of engine operations decides it when it names the method; otherwise the name's prefix does (`get`, `list`, `has`, `is`, `evaluate`, `format`, `parse`, `compare`, and similar prefixes read; `set`, `add`, `remove`, `update`, `insert`, `clear`, `recalc`, `refresh`, `project`, and similar prefixes write). When either source says write, the method is a write. An accessor that only returns another handle (`sheet`, `pivot`, `pivotCache`) reads, and every `Formulon` function reads.

A read leaves the session's `dirty` flag unchanged; a write marks the session dirty before invocation, because the native engine can change state before reporting an error. Inspect the session and read the affected range after a failed write.

Prefer the dedicated tools where one exists. `formulon_shape_operation`, `formulon_sparkline_operation`, `formulon_data_table_operation`, `formulon_validation_operation`, and `formulon_conditional_format_operation` validate their input, resolve A1 addresses, and take enum fields by member name, which the raw methods do not.

## Response envelopes

`formulon_workbook_call` returns `{session, target, method, result}`. `target` echoes the request's target with its `kind` filled in, and `result` is the method's return value converted to JSON, with no status wrapper:

```json
{
  "session": { "id": "work", "createdAt": "...", "updatedAt": "...", "dirty": true },
  "target": { "kind": "Sheet", "sheet": 0 },
  "method": "addMerge",
  "result": { "firstRow": 0, "firstCol": 0, "lastRow": 0, "lastCol": 3 }
}
```

A method that returns nothing (`void`) has no `result` field. An engine handle in a result becomes its kind and identifying properties, plus its properties record when the handle has one: `Workbook.listSheets` returns `[{"handle":"Sheet","index":0,"name":"Sheet1"}]`, and `Workbook.addPivotCache` returns `{"handle":"PivotCache","cacheId":1}`. Native cell values become `{kind, value}` records, and other typed arrays (collation class ids) become plain JSON arrays.

Records keep the engine's own shape, so enum fields are the ordinals the declarations list (`PivotAxis = 0 | 1 | 2 | 3`), not member names. A listed record replays unchanged into the matching add or set call: a `Sheet.listValidations` entry passes back into `Sheet.addValidation`, and a `Pivot.listDataFields` entry into `Pivot.setDataField`. The dedicated validation and conditional-format tools list the same records with member names instead.

An engine failure becomes an MCP error in the form `<StatusName>: <message> (<context>)`, followed by a JSON item with `code`, `message`, and `context`:

```text
SheetIndexOutOfRange: Workbook.sheet key 5 is out of range (1 sheet) (sheet_index=5)
{"code":"SheetIndexOutOfRange","message":"Workbook.sheet key 5 is out of range (1 sheet)","context":"sheet_index=5"}
```

## Pin the workbook clock

Time-dependent formulas and relative-period PivotTable filters should use the same instant during a review. `Workbook.setPinnedNow` takes one `DateInput`, a civil-time record whose `hour`, `minute`, and `second` default to 0:

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "method": "setPinnedNow",
    "args": [{ "year": 2026, "month": 10, "day": 1, "hour": 9, "minute": 30 }]
  }
}
```

Evaluations of `NOW()`, `TODAY()`, and PivotTable relative-period filters use the pinned instant. Under automatic calculation the next read of a dependent cell reflects the pin; under manual calculation a read with `recalc: false` returns the old value with `stale: true` until `formulon_recalc_session` runs. `getPinnedNow` reads the pin, and returns `null` when the clock follows the host:

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "method": "getPinnedNow",
    "args": []
  }
}
```

```json
{
  "session": { "id": "work", "createdAt": "...", "updatedAt": "...", "dirty": true },
  "target": { "kind": "Workbook" },
  "method": "getPinnedNow",
  "result": { "year": 2026, "month": 10, "day": 1, "hour": 9, "minute": 30, "second": 0 }
}
```

Passing `null` releases the pin and returns to the host clock:

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "method": "setPinnedNow",
    "args": [null]
  }
}
```

The pin lives in the in-memory workbook model. It is not persisted by a save. Set it again after opening a session when a later process must use the same clock.

## Recalculation and the WASM runtime

The server loads Formulon's default single-threaded WASM module. `Workbook.recalcParallel` is callable for API parity, but this runtime evaluates serially and reports `workerThreadsStarted: 0`. Use the dedicated `formulon_recalc_session` when a normal session recalculation is enough; use `recalcParallel` only when its statistics are required.

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "method": "recalcParallel",
    "args": [0]
  }
}
```

`result` is the statistics record itself: `cellsEvaluated`, `sccsProcessed`, `parallelSteps`, `serialFallbackSteps`, `cycleRecoveries`, `workerThreadsStarted`, and `workerThreadsUsed`. The call marks the session dirty like every recalculation method. A successful result confirms the engine call, not the correctness of the workbook's business rules.

## Low-level pitfalls

### PivotCaches and worksheet sources

`Workbook.addPivotCache` creates an empty cache. `PivotCache.setWorksheetSource` records the source range but does not read it; `PivotCache.refresh` builds the cache fields and records from the source. A cache that was never refreshed has no fields to place. `formulon_create_pivot` performs these steps and validates the source range for you.

### Pivot field ordering

`Pivot.setFieldAxis` appends a field to the end of the row or column order when it moves the field onto that axis, and removes it from the order when it moves the field off. To set the whole order at once, `Pivot.setRowFieldOrder` and `Pivot.setColumnFieldOrder` replace the axis's membership: listed fields move onto the axis and fields left out come off it. Field arguments take a field index or the field's source name.

### Number formats on Pivot fields

`Pivot.addDataField`, `Pivot.setDataField`, and `Pivot.updateField` take `numberFormat` as a format code (`"#,##0.00"`), not a format id. `WorkbookOoxml.addNumberFormat` registers a code and returns its `numFmtId`, which is what cell XF records take; PivotTable fields do not need it.

### Raw print and display APIs

The `SheetOoxml` kind exposes raw `<pageSetup>`, `<pageMargins>`, `<printOptions>`, `<headerFooter>`, `<sheetPr>`, and AutoFilter XML fragments for round trips. The typed counterparts on `Sheet` (`updatePageSetup`, `updatePageMargins`, `updatePrintOptions`, `updateHeaderFooter`, `updateView`) take records. Discover the exact declaration before passing an XML fragment or enum ordinal. `formulon_print_settings`, `formulon_apply_layout`, and `formulon_preview_range` provide safer typed paths for common layout work.

### Saving after an advanced call

The low-level call never writes a file. Check the result and any affected objects, then save through the session API. Create the `out` directory in the server's working directory first; save and preview tools do not create parent directories.

```json
{
  "name": "formulon_save_session",
  "arguments": {
    "sessionId": "work",
    "outputPath": "out/advanced-result.xlsx"
  }
}
```

Inspect `losses` when the response carries it, and the session's `dirty` flag, after the save. An `.xlsb` save writes a PivotTable built in the session; one the binary writer cannot encode is left out and counted in `losses.deferredFeatures`.

Close the session after the artifact has been checked:

```json
{
  "name": "formulon_close_workbook",
  "arguments": { "sessionId": "work" }
}
```

For the complete high-level surface, see [Tools](/mcp/tools). For the session lifecycle and error behavior, see [Workflow](/mcp/workflow).
