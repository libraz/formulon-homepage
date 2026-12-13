---
description: Create and inspect native Excel Tables and PivotTables, with source validation, global indices, and XLSX save guidance.
---

# Tables and PivotTables

`formulon_table_operation` creates native worksheet Tables. `formulon_create_pivot` creates a worksheet-backed PivotCache and native PivotTable. These objects remain workbook metadata that Excel can filter, refresh, and inspect.

Choose the object that matches what the workbook needs:

| Object | What it contains | Use it when |
| --- | --- | --- |
| Worksheet range, written with `formulon_set_range` | Ordinary cells with values and formulas; no table metadata. | The data only needs to be stored or calculated. |
| Document `table` block in [`formulon_build_document`](/mcp/authoring) | A formatted cell grid with headers, formulas, widths, and optional banding; it is still not a native Excel Table. | You are building a printable form or report layout. |
| Native worksheet Table from `formulon_table_operation` | A named table object with filter metadata, a TableStyle, and an optional totals row. | Excel should expose Table behavior for the data. |
| PivotTable from `formulon_create_pivot` | A report object that groups and aggregates a source range through a PivotCache. | The workbook needs a grouped summary by one or more fields. |

All four can appear as a grid on a worksheet, but their workbook behavior differs. A PivotTable's report is returned in `layout.cells` and is also drawn into the worksheet cells from its anchor, where `formulon_get_range`, `formulon_get_cell` and `formulon_preview_range` read it.

## Native worksheet Tables

### Create and list

The create input requires `sessionId`, `operation: "create"`, a `range` (or its `ref` alias), and a non-empty native `name`. The range is an A1 rectangle on one sheet.

| Field | Meaning |
| --- | --- |
| `sheet` | Fallback sheet for an unqualified `range` or `ref`. A qualified range chooses its own sheet. |
| `columns` | Per-column settings, where element `i` is column `i`: `name`, `totalsRowFunction`, `totalsRowLabel`, `totalsRowFormula` and `calculatedFormula`, all optional. See [Column settings](#totals-and-toggles). |
| `headerRow` | Whether the first range row is a header. It defaults to `true` on create. If it is `false`, the columns are named `Column1` to `ColumnN` unless `columns` names them. |
| `totalsRow` | Whether the table has a totals row. It defaults to `false` on create. |
| `showFirstColumn`, `showLastColumn`, `showRowStripes`, `showColumnStripes` | Style toggles. A styled table starts with row stripes on. |
| `style` / `styleName` | Excel TableStyle name. The aliases are equivalent; `styleName` takes precedence when both are supplied. |

Give every column a `name` or none. Given names pass to the engine as written. With none, the engine names the columns the way Excel does: from the header row, a blank header becomes `Column1`, a header that repeats an earlier one case-insensitively is numbered (`Qty`, then `qty2`), and a number keeps its text (`5`); without a header row the columns are `Column1` to `ColumnN`.

A table name that reads as a cell address (`A1`, `Tbl2`) is refused with `InvalidArgument: Sheet.addTable input.name must not be a cell address (name=A1)`, and a range that overlaps another table with `PreconditionFailed: Sheet.addTable table range overlaps another table (ref=A1:B3)`. Both come with the JSON item `{code, message, context}`.

Use `operation: "list"` to return all tables. Pass `sheet` to filter the list by worksheet. Table `index` values are global across the workbook, even when the list is filtered by sheet. Keep the returned index for later update or removal; do not replace it with a per-sheet position.

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "create",
  "range": "Data!A1:C5",
  "name": "Sales",
  "style": "TableStyleMedium2",
  "headerRow": true,
  "totalsRow": false
}
```

The create result contains `session`, `table`, and `status`. The `table` entry includes the global `index`, `name`, `displayName`, A1 `ref`, numeric `sheet`, `sheetName`, and `raw`, the engine's table record: `name`, `range` (`sheet` and a zero-based `rect`), the booleans `headerRow` and `totalsRow`, `columns` (one `{ name, totalsRowFunction, totalsRowLabel, totalsRowFormula, calculatedFormula }` record per column, unset members `null`), `styleName`, and the four `show*` toggles. A typical created table therefore has `index: 0`, `ref: "A1:C5"`, and `sheetName: "Data"` when it is the first table in the workbook.

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "list",
  "sheet": "Data"
}
```

The list result contains `count` and `tables`. An empty list is a successful result with `count: 0`. Each `raw.columns` entry has the keys of the input `columns` records, so a listed array can be passed back as `columns` on create; on update, leave out `name`, which only create accepts.

### Update and remove

Update and remove require the global `index`.

An update must state at least one of `range`/`ref`, `name`, `style`/`styleName`, a style toggle, `headerRow`, `totalsRow`, or `columns`.

- A `name` inside `columns` is rejected on update; rename a column with `Table.renameColumn` through `formulon_workbook_call`.
- An update applies the `headerRow` and `totalsRow` toggles first, in that order, then checks `range` against the toggled shape, then applies `columns`.
- A new range must stay on the existing table's sheet and keep the same number of columns.
- An empty style string clears the TableStyle.

Update and remove return the changed or removed table in the same table representation.

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "update",
  "index": 0,
  "ref": "Data!A1:C6",
  "totalsRow": true
}
```

#### `formulon_table_operation`: rename

```json
{ "sessionId": "sales-report", "operation": "update", "index": 0, "name": "SalesData" }
```

A rename on update rewrites the structured references that point to the table, so a formula such as `=SUM(Sales[Amount])` reads `=SUM(SalesData[Amount])` afterwards.

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "remove",
  "index": 0
}
```

Creating, updating, and removing Tables mark the session dirty before entering the engine. Listing Tables does not change dirty state. Inspect the session after a lower-level failure before deciding whether to save or reopen the source.

## Creating a PivotTable

`formulon_create_pivot` reads a worksheet range, builds a worksheet-backed cache, and attaches a PivotTable at a target cell. Its required fields are `sessionId`, `sourceRange`, `target`, `name`, and at least one `values` entry.

| Field | Meaning |
| --- | --- |
| `sourceRange` | A1 rectangle including the header row. It may include a sheet name. |
| `sourceSheet` | Fallback source sheet when `sourceRange` is unqualified. It defaults to the first sheet. |
| `target` | A1 anchor for the PivotTable. It may include a report sheet name. |
| `targetSheet` | Fallback target sheet for an unqualified target. It defaults to the source sheet. |
| `name` | Native PivotTable name. |
| `rows` | Source headers on the row axis. Defaults to `[]`. |
| `columns` | Source headers on the column axis. Defaults to `[]`. |
| `pages` | Source headers on the filter/page axis. Defaults to `[]`. |
| `values` | One or more value-field objects. Each has `field`, optional `aggregation`, `name`, and `numberFormat`. |
| `layout` | `compact` (default), `tabular`, or `outline`. |
| `grandTotals` | Optional `{ "rows": boolean, "columns": boolean }`. An omitted member defaults to `true`. |
| `sourceLimit` | Source cell cap from `2` through `10_000`; default `10_000`. |

The source must have at least one header row and one data row. Every header must be unique, non-empty text. The source cell count, including the header row, must be no greater than `sourceLimit`.

Assign every source header exactly once to `rows`, `columns`, `pages`, or a value field. Unknown fields, unused headers, duplicate axis assignments, and assigning a field to an axis and values are rejected during preflight. A source value field can appear more than once in `values` with different aggregations and unique displayed `name` values.

The supported aggregations are `sum`, `count`, `average`, `max`, `min`, `product`, `countNumbers`, `stddev`, `stddevp`, `var`, and `varp`. The default is `sum`. If `name` is omitted, it is generated as `<Aggregation> of <field>`, such as `Sum of Amount`. `numberFormat` is an Excel format code and is registered before the data field is attached.

The report starts as Excel's empty frame, 3 columns by 18 rows from `target`. That frame must lie inside the sheet and be free of non-empty cells, spill ranges, merges, legacy array blocks, data tables, Tables and other PivotTables; otherwise the call fails and creates nothing.

The refusal is `PreconditionFailed`, for example `PreconditionFailed: Sheet.addPivot The report would overlap another PivotTable (sheet=Report)`, `... would overwrite non-empty cell Report!B10 (sheet=Report)` or `... would extend past the edge of the sheet (sheet=Report)`, followed by the JSON item `{code, message, context}`.

When the finished report needs occupied or merged cells or runs past the sheet edge, the PivotTable is still created, as in Excel, but blocked: the anchor cell holds `#SPILL!`, `layout` is the report it would draw, and the next recalculation after the range comes free draws it.

The result's `spill` is the record `formulon_trace` with `spillInfo` returns at the anchor: `blocked`, `cause` (`occupied`, `merged` or `beyondEdge`, and `null` for a drawn report), `anchor`, `rows`, `cols` and `range`. The `range` includes the page-field rows above the anchor, and for a blocked report it is the range the report needs, clipped to the sheet.

If the source contains formulas, the server calculates what manual calculation left pending before reading the cache records. On failure, the server attempts to remove the cache and PivotTable created by that call. Cleanup is best effort, and the session remains dirty after the attempted mutation. Inspect remaining objects before saving or retrying.

## End-to-end example: sales table and report PivotTable

This prompt keeps the source list, native Table, and report PivotTable separate:

```text
Create a workbook session named "sales-report". Rename the first sheet to Data and add a sheet named Report. Write the Region, Product, Amount sales list to Data!A1:C5. Create a native Table named Sales with a table style, list it to capture its global index, extend it through row 6 with a North sale, and turn on its totals row. Create SalesByProduct on Report!A1 with Region on rows, Product on columns, and two value fields from Amount: sum named Revenue and average named Average amount. Assign every source header exactly once, use tabular layout, enable both grand-total bands, and set sourceLimit to 50. Read the source and native PivotTable layout, preview the source range to /tmp/sales-report.png, save as /tmp/sales-report.xlsx, inspect losses, and close the session.
```

Open the workbook, then make the source sheet and report sheet. The first sheet created by an empty session is renamed before writing the qualified `Data!` range.

#### `formulon_open_workbook`

```json
{
  "sessionId": "sales-report"
}
```

#### `formulon_sheet_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "rename",
  "index": 0,
  "newName": "Data"
}
```

#### `formulon_sheet_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "add",
  "name": "Report"
}
```

Write four initial data rows. The header row is included in the source range and the fifth data row is added before the Table is extended.

#### `formulon_set_range`

```json
{
  "sessionId": "sales-report",
  "start": "Data!A1",
  "values": [
    ["Region", "Product", "Amount"],
    ["East", "Pen", 20],
    ["East", "Book", 10],
    ["West", "Pen", 5],
    ["South", "Pen", 7]
  ],
  "recalc": true
}
```

Create the native Table. Without `columns`, the engine takes the column names from row 1.

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "create",
  "range": "Data!A1:C5",
  "name": "Sales",
  "style": "TableStyleMedium2"
}
```

The expected meaningful result is `table.index: 0`, `table.ref: "A1:C5"`, and `table.sheetName: "Data"` when no earlier native table exists. Capture this index instead of assuming that every sheet starts at zero.

List the table, append a source row, extend the table over it, and turn on the totals row:

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "list"
}
```

#### `formulon_set_range`

```json
{
  "sessionId": "sales-report",
  "start": "Data!A6",
  "values": [["North", "Book", 12]],
  "recalc": false
}
```

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "update",
  "index": 0,
  "ref": "Data!A1:C6"
}
```

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "update",
  "index": 0,
  "totalsRow": true
}
```

The resize keeps the same three-column width and returns `table.ref: "A1:C6"`; adding a row to the worksheet does not extend a Table until its `ref` is updated. Turning the totals row on adds row 7 and returns `table.ref: "A1:C7"`. Because the table has never shown a totals row, Excel's defaults fill it: the label `Total` in `A7` and `=SUBTOTAL(109,[Amount])` in `C7`, which reads 54 after a recalculation.

Create a PivotTable on the report sheet. `Region` is assigned to `rows`, `Product` to `columns`, and `Amount` is assigned twice to `values`. Every source header is therefore assigned exactly once by role, while the one value field receives two aggregations.

#### `formulon_create_pivot`

```json
{
  "sessionId": "sales-report",
  "sourceRange": "Data!A1:C6",
  "target": "Report!A1",
  "name": "SalesByProduct",
  "rows": ["Region"],
  "columns": ["Product"],
  "pages": [],
  "values": [
    { "field": "Amount", "aggregation": "sum", "name": "Revenue", "numberFormat": "#,##0" },
    { "field": "Amount", "aggregation": "average", "name": "Average amount", "numberFormat": "#,##0.00" }
  ],
  "layout": "tabular",
  "grandTotals": { "rows": true, "columns": true },
  "sourceLimit": 50
}
```

The result includes `source` (`sheet`, `sheetName`, `ref`, `headers`, and data-row `rows`), the resolved `target`, numeric `cacheId`, numeric `pivotIndex`, `spill`, `layout`, and `status`.

`layout` holds `rect`, the drawn region as zero-based `firstRow`, `firstCol`, `lastRow` and `lastCol`, and `cells`, the report's cells.

For this data, `spill.blocked` is `false` and the source reports `rows: 5` because `rows` counts data records and excludes the header. The returned `layout.cells` contains the native PivotTable report, with region rows for East, West, South, and North. Their Revenue values are 30, 5, 7, and 12; the row grand total is 54. The average value field is separate and uses its requested `#,##0.00` format.

Read the source before saving. The engine also writes the report into the cells from `target`, so `formulon_get_range` over `Report!A1` reads the same values as `layout.cells`.

#### `formulon_get_range`

```json
{
  "sessionId": "sales-report",
  "range": "Data!A1:C7",
  "includeFormulas": true,
  "recalc": false,
  "maxCells": 100
}
```

Use the returned `layout.rect`, `layout.cells` and `pivotIndex` rather than assuming a fixed report width. The drawn cells belong to the PivotTable and show its cache. An edit to the source range reaches them only after the cache is refreshed, for example with `formulon_workbook_call` and `{ "target": { "kind": "PivotCache", "pivotCache": <cacheId> }, "method": "refresh", "args": [] }`; a recalculation alone leaves them as they are. Write edits to the source range, not to the report area.

## Column settings and style toggles {#totals-and-toggles}

`columns` sets each column's totals-row cell and calculated-column formula instead of a hand-written formula. Element `i` is column `i`; the array may be shorter than the table, and `{}` leaves a column alone. An omitted key keeps the setting, and `null` clears it. On update, `columns` applies after the toggles and `range`.

- `totalsRowFunction` is one of `sum`, `min`, `max`, `average`, `count`, `countNumbers`, `stdDev`, `var` and `custom`, or `null` for none; Excel writes `SUBTOTAL` over the column. The table entries in the results use the same names.
- `totalsRowLabel` is the label text, and `totalsRowFormula` is the formula of the `custom` function, which needs one.
- `calculatedFormula` is the formula as entered in the first data row (`=[@Qty]*10`). A formula that differs from the column's current one fills every data cell, constants included; the same formula changes nothing; `null` removes the calculated-column mark and leaves the cells.

Totals settings are stored while the totals row is off and written into its cells while it is shown, so they can be given before or with `totalsRow: true`. The first time a table shows its totals row, Excel's defaults fill it: a label in the first column in the workbook's language, and in the last column `sum` when every data cell is a number, otherwise `count`. A column setting given in the same call replaces the default for that column only.

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "update",
  "index": 0,
  "columns": [
    { "totalsRowLabel": "Total" },
    {},
    { "totalsRowFunction": "sum" }
  ],
  "showRowStripes": true,
  "showFirstColumn": true
}
```

This relabels the first column and keeps `sum` in the last. The toggles apply to the table's TableStyle: first or last column emphasis, and row or column banding.

## Preview, save, and close

Under automatic calculation the totals formulas are current when a preview or a save reads them. Under manual calculation `formulon_table_operation` leaves them pending; recalculate before rendering or saving.

#### `formulon_recalc_session`

```json
{
  "sessionId": "sales-report"
}
```

Preview the source list with an explicit range and PNG artifact:

#### `formulon_preview_range`

```json
{
  "sessionId": "sales-report",
  "range": "Data!A1:C6",
  "scale": 1,
  "showGridLines": false,
  "showPageBreaks": true,
  "recalc": false,
  "outputPath": "/tmp/sales-report.png"
}
```

The first MCP content item is PNG image data and the next is preview metadata. This preview shows the source list. A preview of the `Report` sheet range renders the PivotTable's drawn cells.

Save authored Table and PivotTable metadata as XLSX:

#### `formulon_save_session`

```json
{
  "sessionId": "sales-report",
  "outputPath": "/tmp/sales-report.xlsx"
}
```

Inspect `format`, `bytes`, and optional `losses` before distributing the workbook. An `.xlsb` save writes a PivotTable built in the session together with its cache, so the file reads back with the PivotTable in place; a PivotTable the binary writer cannot encode is left out and counted in `losses.deferredFeatures`, one per PivotTable. A lossy save keeps the session dirty because the in-memory workbook is not fully represented by the artifact. Close after checking the save result:

#### `formulon_close_workbook`

```json
{
  "sessionId": "sales-report"
}
```

Save native Tables and PivotTables as XLSX and check the writer losses before treating the file as complete.
