---
description: 'The formulon-mcp session loop: open a workbook, inspect, edit cells, recalculate, preview, save, and close, with Excel profiles, dirty flags, and errors.'
---

# MCP workflow

`formulon-mcp` keeps an opened workbook in a named in-memory session. The usual workflow is:

<DiagramFlow
  :steps="[
    { label: 'formulon_open_workbook', note: 'Returns session.id; keeps cached results' },
    { label: 'Inspect and read', note: 'formulon_inspect_workbook, get_range' },
    { label: 'Mutate', note: 'One calculation per call' },
    { label: 'formulon_recalc_session', note: 'Calculates what is pending, or all with full' },
    { label: 'Preview', note: 'formulon_preview_range renders an image' },
    { label: 'formulon_save_session', note: 'Writes the file' },
    { label: 'formulon_close_workbook', note: 'Ends the session' }
  ]"
  label="Typical MCP session: open a workbook, inspect and read, mutate, recalculate, preview, save, then close the session"
  caption="Under automatic calculation formula results are current after every call and a save writes them as they are; formulon_recalc_session with full re-evaluates the results a loaded file cached."
/>

Open once, use the returned `session.id` for subsequent calls, and save to a new path with an explicit `outputPath`. A session is isolated from every other session. Its workbook, formula cache, dirty state, and dependency graph are not shared.

## Open and inspect

Open an existing workbook with a stable id when the agent will make several calls:

```json
{
  "path": "input.xlsx",
  "sessionId": "monthly-edit"
}
```

`formulon_open_workbook` returns `{ "session": ... }`. The session record contains:

| Field | Meaning |
| --- | --- |
| `id` | The id used in later calls |
| `sourcePath` | The input path, when a file was opened |
| `outputPath` | The most recent save destination, when one exists |
| `createdAt`, `updatedAt` | ISO timestamps maintained by the server |
| `dirty` | The in-memory workbook may differ from its last successful lossless save |
| `loadLosses` | Non-zero reader diagnostics, when part of the input could not be decoded |

### When tools recalculate

One tool call is one calculation, so an iterating circular reference advances once per call. Under automatic calculation the workbook is always current: no tool recalculates after its edits or before a read, and a save serializes the workbook without recalculating. Under manual calculation `recalc` calculates what is pending.

| Tool | Default `recalc` | Effect |
| --- | --- | --- |
| `formulon_set_cells`, `formulon_set_range`, `formulon_replace_cells` | `true` | The writes are one calculation. Under manual calculation `true` then calculates what they leave pending; set `false` to defer it. |
| `formulon_get_cell` | `true` | Calculates what manual calculation left pending, then reads one cell. Set `false` to read the cached value. |
| `formulon_get_range` | `false` | Reads the cached values. Set `true` to calculate what manual calculation left pending first. |
| `formulon_preview_range` | `false` | Renders the cached values. Set `true` to calculate what manual calculation left pending first. |
| `formulon_audit_formulas` | `false` | Audits the formulas and their cached values. Set `true` to calculate what manual calculation left pending first. |
| `formulon_recalc_session` | — | Calculates what is pending, as Excel's F9 does, or every formula with `full: true`. |
| `formulon_save_session` | — | Saves current state without recalculating. Under manual calculation it first computes the formulas left pending, unless the workbook's `calcOnSave` is off. |

`dirty` means that the in-memory workbook may differ from the last successful lossless save. A write marks the session dirty, and so does a calculation: `formulon_recalc_session` always, and a `recalc` read only when manual calculation left something pending.

This flag does not say whether every formula was evaluated in this session. A loaded file keeps the results it cached; call `formulon_recalc_session` with `full: true` before saving when the output needs every formula re-evaluated under the session's profile.

### Opening and new sessions

A loaded file keeps its cached formula results, as Excel does on open. Only the formulas the file marks for calculation are calculated: volatile and always-calculate formulas, or every formula of a file flagged for calculation on load. `formulon_recalc_session` with `full: true` re-evaluates every formula; calls to add-in functions then read `#NAME?`, and an iterating circular reference advances once.

A newly created session has the first-sheet name selected by its Excel profile and no `sourcePath`. Workflows that refer to `Sheet1` should pass `profile: "win-365-en_US"` explicitly. Otherwise use the name returned by inspection for the selected profile.

Inspect structure before addressing cells:

```json
{
  "sessionId": "monthly-edit",
  "includeCells": false,
  "maxCellsPerSheet": 200
}
```

`formulon_inspect_session` returns `session` and a workbook summary containing `sheets`, `definedNames`, and native `tables`.

- Set `includeCells` to `true` to include sparse cell entries. `maxCellsPerSheet` defaults to 200 and is capped at 10,000.
- `cellCount` and `cells` count only cells with content, which includes explicit blanks and spill phantoms. A cell that carries only a format is not in them.
- `formulon_get_range` is a value/formula read and omits formula-free blanks, including styled blanks.

Use `formulon_inspect_layout` when the task depends on used ranges, merges, dimensions, views, protection, formulas, or styles.

- Its default includes cells and allows 10,000 cells per selected sheet.
- Each sheet reports its tab `visibility` (`visible`, `hidden`, or `veryHidden`) next to `view`.
- `usedRange`, `cellCount`, and `cells` count only cells with content.
- Set `includeStyles: true` when the agent needs the resolved style records. The cells that carry a format and no content are then listed in `formattedCells`, with `formattedCellCount`.

Other inspection tools:

| Tool | Returns |
| --- | --- |
| `formulon_detect_regions`, `formulon_analyze_workbook` | Deterministic hints for unfamiliar sheets; they do not replace reading the source data |
| `formulon_list_sessions` | The sessions already open |
| `formulon_session_metadata` | The registered function names or the workbook's external links |

## Excel profile {#excel-profile}

A profile governs number, date, and boolean text, `TEXT` format codes, collation (comparison, lookups, sorting), `CHAR` / `CODE` code pages, and the double-byte functions (`*B`, `ASC`, `DBCS`).

Profile ids are `{mac|win}-365-<locale>`, where the locale is one of `en_US`, `ja_JP`, `de_DE`, `fr_FR`, `es_ES`, `es_MX`, `pt_BR`, `it_IT`, `nl_NL`, `ru_RU`, `zh_CN`, `zh_TW`, `ko_KR`, or `th_TH`. The default is `win-365-en_US`.

- The `mac-*` profiles are measured from Mac Excel.
- The `win-*` profiles are estimated from them plus Windows host rules, except text collation. Text collation uses a locale-aware collator measured on Windows Excel 365 (`ß` equals `ss` except in an exact, strength 2 comparison, as on Mac).

`formulon_open_workbook`, `formulon_inspect_workbook`, and `formulon_update_workbook` accept an optional `profile`.

- For a new workbook it creates the workbook as Excel creates it in that locale: body font, Normal style, sheet names, and margins.
- A loaded file keeps its cached results; the profile governs what calculates after the open.
- When `profile` is omitted, the server environment variable `FORMULON_MCP_PROFILE` applies, then `win-365-en_US`.
- An unknown id is an error, `InvalidArgument: unknown excel profile: <id>`, for a file as for a new workbook. When it comes from the environment variable, the message says so.

```json
{
  "sessionId": "ja-book",
  "profile": "mac-365-ja_JP"
}
```

The profile is a runtime setting and is not stored in the `.xlsx`. For `formulon_open_workbook`, `formulon_inspect_workbook`, and `formulon_update_workbook`, the requested profile wins, followed by `FORMULON_MCP_PROFILE`, then `win-365-en_US`.

A path-mode `formulon_get_cell` read calls `loadWorkbook` directly and does not apply `FORMULON_MCP_PROFILE`. Use a session opened with the required profile for locale-dependent reads.

To switch within a session, call `formulon_workbook_call` with `method` `setProfileId` and `args` of `["mac-365-ja_JP"]` (the target is the workbook, so it can be omitted), then `formulon_recalc_session`. This changes evaluation only, not fonts or sheet names. `getProfileId` reads the current value.

## Read values and formulas

Use a bounded A1 range for a table or a single cell for a spot check:

```json
{
  "sessionId": "monthly-edit",
  "range": "Summary!A1:H24",
  "includeFormulas": true,
  "recalc": false
}
```

### Ranges

`formulon_get_range` returns a sparse list.

- The engine enumerates populated cells in the requested rectangle, including formulas and spill cells, and omits styled blanks.
- The result is capped by `maxCells` (default 10,000, maximum 50,000), with `truncated` only when additional cells exist. The rectangle has no scan-area cap.
- Each returned cell has its A1 address, zero-based coordinates, and a `{kind, ...}` value envelope.
- `includeFormulas` adds a `formula` string, empty for constants.
- Numeric cells with a date, currency, or percent format can also carry `numberFormat`, `formatKind`, and a decoded `formatted` value.
- Non-General numeric formats include engine display `text` when available. `textStatus` identifies `overflow` or `invalidFormat`.

### Single cells

`formulon_get_cell` accepts exactly one of `sessionId` or `path`. Pass `a1`, or pass `row` and `col`. `sheet` defaults to index `0`.

- Its default `recalc: true` calculates what is pending before the read. In a session only manual calculation leaves anything pending, and that calculation marks the session dirty; set `false` for a read that must leave the calculation state untouched.
- With `path`, `recalc: true` calculates what the file marks for calculation and `false` reads the values the file cached. `full: true` evaluates every formula of the file; a session call with `full` fails with `InvalidArgument`, because a session re-evaluates through `formulon_recalc_session`.
- Under manual calculation a formula cell whose value is behind a change to its inputs then carries `stale: true`, in `formulon_get_range` as well. Saving the session computes such formulas and clears the mark, unless the workbook's `calcOnSave` is off.
- A path read is one-shot, does not create a session, and loads without applying `FORMULON_MCP_PROFILE`. Use `sessionId` for a locale-dependent read.

### Evaluating a formula

`formulon_eval_formula` evaluates one formula without writing a cell. A leading `=` is optional.

- In session mode it resolves workbook references and defined names, and uses `row` and `col` (both default `0`) as the anchor for relative references and `ROW()` / `COLUMN()`. It uses that session's profile.
- In global mode it evaluates against the engine's default profile and cannot use `FORMULON_MCP_PROFILE`, so use a profiled session for locale-dependent formulas.

`LEN`, `MID`, `FIND`, `SEARCH` and `REPLACE` count a character outside the Basic Multilingual Plane as one position in a new workbook or a file stamped Compatibility Version 2, and as two in a file without the stamp or stamped version 1.

### Tracing references

`formulon_trace` follows one cell's references.

- `precedents` lists the cells it reads, and `dependents` lists the cells that read it.
- `spillInfo` reports the range a dynamic-array formula spills into, at any cell of it, and a PivotTable report's range at the report's anchor. For a refused spill or a blocked report it reports the range needed and a `cause`. Any other cell reads `spill: null`.
- Results are A1 references with sheet names. `depth` (default 1, maximum 32) follows the chain further.

## Mutate cells and structure

`formulon_set_cells` is useful for a small set of unrelated addresses:

```json
{
  "sessionId": "monthly-edit",
  "mutations": [
    { "type": "text", "a1": "Summary!B2", "value": "2026-10" },
    { "type": "number", "a1": "Summary!B3", "value": 42 },
    { "type": "formula", "a1": "Summary!B4", "formula": "=B3*1.1" }
  ],
  "recalc": true
}
```

Each mutation is `number`, `bool`, `text`, `blank`, or `formula`. Address a cell with `a1`, or with `sheet` plus zero-based `row` and `col`. A batch accepts 1 to 10,000 mutations and defaults to `recalc: true`. The response contains `session`, an `applied` entry for each successful write, and `errorCells` for written formulas whose result is an Excel error.

For a rectangular table, `formulon_set_range` is more compact:

```json
{
  "sessionId": "monthly-edit",
  "start": "Summary!B8",
  "values": [
    ["Item", "Qty", "Amount"],
    ["Design", 2, { "f": "=C9*120000" }],
    ["Build", 1, { "f": "=C10*98000" }]
  ],
  "recalc": true
}
```

The row-major `values` array accepts numbers, booleans, strings, `{"f":"=..."}` formulas, `{"blank":true}` clears, and `null` skips the cell. `start` is an A1 anchor; `sheet` is the fallback when the anchor is unqualified. The response reports the start and end addresses, `cellsWritten`, and `errorCells`.

Cell mutations validate every address before the first write. If the native engine fails after a write has started, earlier writes remain in the session and the session stays dirty. Review `applied` and `errorCells` on a successful response; after an MCP tool error, inspect the affected range before retrying.

Use the structure tools for sheet order, defined names, rows, columns, and sheet view.

`formulon_sheet_operation` supports `add`, `remove`, `rename`, and `move`. The corresponding fields are `name`, `index`, `newName`, `fromIndex`, and `toIndex`.

`formulon_set_defined_name`:

- It uses workbook scope when `sheet` is omitted and sheet-local scope otherwise.
- It removes a name when `formula` is empty.
- A stored name's formula reads back without a leading `=`.
- `comment` and `hidden` set the note and the Name Manager visibility of the name. Replacing a formula keeps both unless they are given.
- `_xlnm.Print_Area` and `_xlnm.Print_Titles` must be sheet-local for Excel to apply them.

`formulon_edit_structure` inserts or deletes rows or columns and lets the engine rewrite affected references.

`formulon_set_sheet_view` accepts zoom from 10 to 400, freeze counts, split positions, the scroll origin, formula and outline-symbol display, the active sheet, and either two-state `hidden` or three-state `visibility` (`visible`, `hidden`, `veryHidden`).

- When changing frozen panes, pass both `freezeRows` and `freezeCols`. An omitted count becomes `0` instead of keeping its previous value.
- The engine refuses to hide the last visible sheet.
- See [Layout and previews](/mcp/layout-preview#sheet-view) for each field.

## Comments, links, validation, and merges {#sheet-objects}

Five tools edit per-sheet objects. Each takes `sessionId`, an optional `sheet` (default: the first sheet), and an `operation`. Unlike the cell tools, comments, links, and merges address cells with zero-based numbers rather than A1 references; validation and conditional-format `ranges` accept A1 text.

| Tool | Operations | Addressing |
| --- | --- | --- |
| `formulon_comment_operation` | `list`, `get`, `set`, `remove`, `visibility` | `row`, `col`; `set` takes `author` and `text`; `visibility` takes `visible` (`true` keeps the comment open on the sheet) |
| `formulon_hyperlink_operation` | `list`, `add`, `remove`, `removeAt`, `clear` | `row`, `col`, optional `lastRow` / `lastCol`; `target` is a URL, or leave it empty and set `location` (such as `Sheet2!A1`) for an in-workbook link |
| `formulon_validation_operation` | `list`, `add`, `removeAt`, `clear` | `validation.ranges` as A1 text (`"C1:C10"`) or a list of ranges; `type` and `operator` by member name (`"Whole"`, `"Between"`) |
| `formulon_conditional_format_operation` | `list`, `add`, `removeAt`, `clear`, `evaluate` | `rule.ranges` as A1 text; `rule.type` by member name (`"Expression"`); `evaluate` takes `firstRow`, `firstCol`, `lastRow`, `lastCol` |
| `formulon_merge_operation` | `list`, `add`, `remove`, `removeAt`, `clear` | `range` as `{firstRow, firstCol, lastRow, lastCol}` |

`removeAt` takes the `index` from the matching `list` result. Each response is `{session, method, result}`: `method` names the engine call that ran (`Sheet.listMerges`, `Sheet.addValidation`) and `result` is its return value. Listings give enum fields by member name (`"Whole"`, `"Between"`, `"Stop"`), so a listed validation or rule can be passed back to `add` unchanged.

```json
{
  "sessionId": "monthly-edit",
  "operation": "removeAt",
  "index": 9
}
```

Called as `formulon_merge_operation` on a sheet with one merge, this fails with `IndexOutOfRange: merge index out of range (index=9 count=1)`; see [Responses and errors](#responses-and-errors). Rule types, styles, evaluation, and worked examples for validation and conditional formatting are in [Conditional formats and data validation](/mcp/conditional-formats-validation). The exact field lists are in the [tool reference](/mcp/tools#rich-workbook-objects).

Three more tools cover drawing shapes, sparklines, and What-If data tables. They take A1 cell references on the selected sheet rather than zero-based numbers, and return the object they changed. Shapes are shown in [Pictures, shapes and themes](/mcp/drawings#shapes). A sparkline group plots one data range into one cell per sparkline, and a data table fills a result range by substituting values into input cells:

#### `formulon_sparkline_operation`

```json
{
  "sessionId": "review",
  "operation": "add",
  "sparklines": [
    { "data": "B2:M2", "location": "N2" },
    { "data": "B3:M3", "location": "N3" }
  ],
  "type": "line",
  "high": true,
  "low": true,
  "colors": { "series": "#336699", "high": "#CC3333" }
}
```

The response is `{session, sheet, group}` with the group's `index`. Pass that `index` to `update` or `remove`; group indexes shift when one is removed. `rightToLeft: true` plots the points from right to left.

#### `formulon_data_table_operation`

```json
{ "sessionId": "review", "operation": "add", "range": "C3:E8", "rowInput": "H1", "colInput": "H2" }
```

This is a two-variable table over `C3:E8`. The formula goes in the corner cell `B2`, the values substituted into `H1` go in `C2:E2`, and the values substituted into `H2` go in `B3:B8`.

With only one input, the formula sits in the row above the range (`colInput`) or the column to its left (`rowInput`).

Result cells refuse writes until the table is removed. `add` fills the table's results without recalculating the workbook, so they can be read at once. `recalc` recomputes every data table, including under the automatic-except-tables calculation mode.

## Recalculate deliberately

Under automatic calculation, formula results are current after every call. Recalculate explicitly under manual calculation, or to re-evaluate the results a loaded file cached:

```json
{
  "sessionId": "monthly-edit"
}
```

This call is `formulon_recalc_session`. Without `full` it calculates what is pending, as Excel's F9 does; `"full": true` evaluates every formula under the session's profile. Each call advances an iterating circular reference once. Without iterative calculation, the cells of a circular reference and the formulas that read them keep their previous values, or 0.

It returns `{ "session": ..., "status": ..., "circularReferences": [...] }` and marks the session dirty because formula caches are workbook state. `circularReferences` lists every cell (`Sheet1!C1`) that sits in an unresolved circular reference; a cell that only reads a cycle is not listed, and the list is empty under iterative calculation. Under manual calculation, these calls also calculate what is pending when `recalc` is true:

- `formulon_set_cells` and `formulon_set_range`: `recalc` defaults to `true`.
- `formulon_replace_cells`: `recalc` defaults to `true`.
- `formulon_get_cell`: `recalc` defaults to `true`.
- `formulon_get_range`, `formulon_preview_range`, and `formulon_audit_formulas`: `recalc` defaults to `false`.

Under manual calculation, `recalc: false` defers the work: apply several changes, call `formulon_recalc_session` once, then read the dependent range.

## Search and replace

Search cell values, formula text, or both:

```json
{
  "sessionId": "monthly-edit",
  "query": "budget",
  "target": "both",
  "matchCase": false,
  "wholeCell": false,
  "regex": false,
  "maxResults": 1000
}
```

`formulon_find_cells` returns `results`, `count`, and `truncated`. Each result includes the sheet, A1 address, target kind (`text` or `formula`), and matched text. `target` defaults to `both`. Each cell is searched by what it holds. A cell that holds a formula (an ordinary formula cell, the anchor of a dynamic array, the top-left cell of a legacy array formula) matches by its formula text under `formulas` or `both`, once, and its result is not searched. Every other cell matches by its value as unformatted text under `texts` or `both`: constants, with numbers and booleans as strings such as `42`, `TRUE`, and `FALSE`, spilled cells, and the other cells of a legacy array formula. For `{=ROW(C1:C2)*10}` in `C1:C2`, `"20"` under `texts` finds `C2` and the formula under `formulas` finds `C1`. `maxResults` defaults to 1,000 and is capped at 10,000. Omit `sheet` to search all sheets.

`formulon_replace_cells` adds `replacement` and uses the same matching options.

- It changes only string cells and formula text. Numeric and boolean constants are not replaced.
- It acts on stored content. Spilled cells and the cells of a legacy array formula other than its top-left are skipped; the anchor's formula is rewritten, and an array formula keeps its block.
- Every match is found before anything is written, and the writes are one calculation.
- `maxReplacements` defaults to the supplied `maxResults` (1,000 if both are omitted). When specified, `maxReplacements` is the replacement cap, and `maxResults` does not impose an additional cap.
- A replacement writes the original text or formula back through the engine, returns `before`, `after`, and a status for each replacement. Under manual calculation its default `recalc: true` calculates what the writes leave pending.
- A regex is compiled as global, with case sensitivity controlled by `matchCase`.
- `wholeCell` applies only when `regex` is `false`. For a full-cell regex match, anchor the expression with `^` and `$`.

## Preview and save

Use a preview before saving when the change affects layout, styles, merges, or print settings:

Create `review` and `out` in the server's working directory before running this example. The save and preview tools do not create parent directories.

```json
{
  "sessionId": "monthly-edit",
  "range": "Summary!A1:H24",
  "scale": 1,
  "showGridLines": false,
  "showPageBreaks": true,
  "recalc": false,
  "outputPath": "review/summary.png"
}
```

`formulon_preview_range` returns an image content item first and a JSON metadata item second. The metadata includes the selected sheet and range, logical and scaled dimensions, fonts, page count, page breaks, bounded cell geometry, and warnings.

| Limit | Value |
| --- | --- |
| `scale` | Defaults to `1`; accepts `0.25` through `2` |
| Cells per preview | At most 10,000 |
| Each image edge | At most 4,096 pixels |
| Image size | At most 8,000,000 pixels |
| SVG artifact | At most 4 MiB |

`outputPath` may end in `.png` or `.svg`. A range that cuts across a merge is rejected.

Save to a new, explicit destination:

```json
{
  "sessionId": "monthly-edit",
  "outputPath": "out/next-month.xlsx"
}
```

`formulon_save_session` returns the updated `session`, `outputPath`, byte count, selected `format`, and optional `losses`. `.xlsx` selects the XML writer, and `.xlsb` selects the binary writer.

The save operation does not recalculate automatically, except that under manual calculation it first computes the formulas left pending (unless `calcOnSave` is off).

An `.xlsb` save:

- Writes PivotTables, including one built in the session, and the custom views of a workbook opened from `.xlsx`.
- Leaves out anything the binary format cannot hold, such as a PivotTable with alternative text or one whose cache is saved without its data, and counts it in `losses.deferredFeatures`.
- Fails with `IoFeatureNotWritable` and writes nothing when the workbook holds something the format cannot store at all, such as a protected range whose security descriptor it cannot keep.

If the writer drops or downgrades content, the session remains dirty. Always inspect `losses` before handing the output to a downstream process.

The server can fall back to a previous output path or the original source path when `outputPath` is omitted, but a workflow that must preserve the source should always pass the destination explicitly. A new session has no fallback and an omitted path fails with `outputPath is required for a new workbook session`.

## Responses and errors

High-level success responses are JSON text in MCP `content`. The common `session` object carries the state needed for the next call. Cell values use these envelopes:

```json
[
  { "kind": "number", "value": 1200 },
  { "kind": "text", "value": "Approved" },
  { "kind": "error", "errorCode": 1, "errorName": "#DIV/0!" }
]
```

Blank, boolean, array, reference, and lambda values retain their `kind`. Tools that report the outcome of an engine call, such as `formulon_table_operation` and `formulon_recalc_session`, carry `"status": { "ok": true, "status": 0, "message": "", "context": "" }` beside their own fields (`table`, `circularReferences`).

When a tool fails, the server returns MCP `isError: true` with two content items: the text `<StatusName>: <message> (<context>)` (no parentheses when there is no context) and a JSON item `{code, message, context}`. Engine failures and errors the server raises use the same form. A formula syntax error adds `parseError` with its position to the JSON item.

```text
NotFound: session not found (session=nope)
{"code":"NotFound","message":"session not found","context":"session=nope"}
```

Typical causes are an unknown session, a missing required operation field, a sheet or range conflict, an unsupported extension, a failed engine status, or a path that cannot be read or written. The server validates before mutating where possible; native failures can still leave a partial mutation, so check the session's `dirty` flag and inspect the next range.

## End-to-end template edit

Prompt an agent with a concrete artifact and destination:

> Edit `input.xlsx` in session `monthly-edit`. Change `Summary!B2` to `2026-10`, keep the source untouched, recalculate `Summary!B4`, render `Summary!A1:H24` to `review/summary.png`, save the workbook to `out/next-month.xlsx`, inspect the save losses, and close the session.

The important MCP calls are:

```json
{
  "name": "formulon_open_workbook",
  "arguments": { "path": "input.xlsx", "sessionId": "monthly-edit" }
}
```

```json
{
  "name": "formulon_set_cells",
  "arguments": {
    "sessionId": "monthly-edit",
    "mutations": [
      { "type": "text", "a1": "Summary!B2", "value": "2026-10" }
    ],
    "recalc": false
  }
}
```

```json
{
  "name": "formulon_recalc_session",
  "arguments": { "sessionId": "monthly-edit" }
}
```

```json
{
  "name": "formulon_get_range",
  "arguments": {
    "sessionId": "monthly-edit",
    "range": "Summary!B2:B4",
    "includeFormulas": true,
    "recalc": false
  }
}
```

```json
{
  "name": "formulon_preview_range",
  "arguments": {
    "sessionId": "monthly-edit",
    "range": "Summary!A1:H24",
    "outputPath": "review/summary.png"
  }
}
```

```json
{
  "name": "formulon_save_session",
  "arguments": {
    "sessionId": "monthly-edit",
    "outputPath": "out/next-month.xlsx"
  }
}
```

```json
{
  "name": "formulon_close_workbook",
  "arguments": { "sessionId": "monthly-edit" }
}
```

If the agent needs only a single write and no follow-up read, `formulon_update_workbook` combines load or create, zero-based mutations applied as one calculation, and save. It still requires an explicit `outputPath`, accepts 1 to 10,000 mutations, and returns a summary plus save diagnostics. `formulon_inspect_workbook` is the corresponding one-shot read and defaults to the values the file cached.
