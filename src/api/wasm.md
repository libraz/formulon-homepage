---
outline: [2, 3]
description: 'Reference for the @libraz/formulon WASM module: createFormulon, FormulonError, Value, the Workbook and Sheet handles, and every method, for browser and Node.'
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# WASM API

The authoritative TypeScript declarations are shipped as `dist/formulon.d.ts`. This page summarizes the public shape. The same API, with the same names, is available from `@libraz/formulon-native` ([Native Node](/runtimes/node-native)). The cross-surface conventions are on [API conventions](/api/conventions), and every symbol has an entry in the [symbol index](/api/index-symbols).

::: tip Use the declaration file
When this page and your installed package differ, the `dist/formulon.d.ts` file in your exact package version is authoritative.
:::

::: info Glossary: FormulonError
The error every failed engine call throws. Its `code` is a `StatusCode`, its `message` is a sentence for a person, and its `context` is a string of `key=value` pairs. A formula that does not parse also carries `parseError`. Cell-level Excel errors such as `#DIV/0!` are *not* thrown: a read returns them as `ExcelError` values.
:::

## Module

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(formulon.evaluateFormula('=SUM(1,2,3)')) // 6
console.log(String(formulon.evaluateFormula('=1/0'))) // #DIV/0!
```

`@libraz/formulon` is the single-threaded entry point. It uses ordinary memory and loads in a browser without cross-origin isolation. Import `@libraz/formulon/threads` when `recalcParallel` must use workers; that entry uses the companion `@libraz/formulon/formulon_threads.wasm` binary and requires cross-origin isolation in browsers. Both entries expose this API and the same declaration file.

`createFormulon(options?)` accepts `locateFile(path, prefix)`, `print(msg)`, and `printErr(msg)`; other keys are ignored. Use `locateFile` when a bundler serves the `.wasm` file from a different URL.

The resolved `Formulon` object is frozen. It holds:

- the `Workbook` class (its static factories create workbooks)
- the `FormulonError` and `ExcelError` classes
- every enum table and the `ErrorDisplayName` table
- the library functions `evaluateFormula`, `evaluateTypedFormula`, `getVersion`, `setLogMinLevel`, `setLogSink`, `enumName`, `toNative`, `convertCivilToSerial`, `convertSerialToCivil`, and `mergeFunctionMetadata`

The functions that read no workbook state live here too, so they need no `Workbook`: `getFunctionMetadata`, `listFunctionNames`, `localizeFunctionName`, `canonicalizeFunctionName`, `localizeFormula`, `canonicalizeFormula`, `getLocaleFacts`, `listProfileIds`, `compareText`, `getCollationClasses`, and `getImageInfo`.

The enum tables, `ErrorDisplayName`, `PIVOT_VALUES_FIELD`, `FormulonError`, `ExcelError`, `enumName`, `toNative`, and `mergeFunctionMetadata` are also named exports of the package.

Each `createFormulon()` call yields its own `Workbook` and `Sheet` classes, so `instanceof` holds only within one result. Across results, compare `constructor.name` (or `e.name === 'FormulonError'` for errors).

`formulon.evaluateFormula(formula)` evaluates read-only at `Sheet1!A1` of a fresh workbook and returns a native value: a scalar for a 1×1 result, the rows of the array for any other shape. `formulon.evaluateTypedFormula(formula)` returns the tagged `Value` instead, with an array result as an `ArrayValue`. A formula that does not parse throws [`FormulonError` with `parseError`](#parse-errors). `setLogMinLevel(level)` and `setLogSink(sink)` change process-wide state: the default `LogLevel.Off` writes nothing, `sink(record: Uint8Array)` receives one JSON record that is valid only during the call, and `null` restores the stderr fallback.

`formulon.toNative(value)`, `formulon.enumName(table, value)` and `formulon.mergeFunctionMetadata(base, entry, locale)` are pure JavaScript helpers that touch no WASM state. `toNative` converts a `Value` you already hold (see [Values](#value-kinds)); `enumName` names an enum ordinal (see [Enum tables](#enums)); `mergeFunctionMetadata` is described under [Profiles and formula text](#profiles-and-formula-text).

## Workbook and Sheet handles {#handles}

The API has these levels. Each name in the generated tables below starts with the object it is called on.

| Object | How to get it | Holds |
| --- | --- | --- |
| `formulon` | `await createFormulon()` | Library functions, the state-free helpers (function catalog, locale and formula text, collation, image info), enum tables, and the `Workbook` class |
| `wb` (`Workbook`) | `formulon.Workbook.createDefault()`, `createEmpty()`, `createForProfile(id)`, `load(bytes)` (a `Uint8Array`, `ArrayBuffer` or other typed array) | Whole-workbook operations: save, recalculation and calculation settings, profile, sheet management, defined names, tables, cell styles, themes, people, pivot caches; `wb.ooxml` holds the [part-level members](#ooxml). Iterating a workbook yields its sheets |
| `ws` (`Sheet`) | `wb.sheet(key)`, `wb.listSheets()`, `wb.addSheet(name?)`, `wb.copySheet(...)`, `wb.activeSheet()` | Everything that targets one sheet: cells and formulas, cell formats, tab color, read-only evaluation, structural edits, rows and columns, view, print settings, merges, comments, validation, conditional formats, and the lookups and `add*` / `remove*` / `list*` calls for drawings, charts and PivotTables |
| `table`, `pivot`, `cache`, `drawing`, `picture`, `chart`, `shape`, `slicer` | `wb.table(ref)`, `ws.pivot(ref)`, `wb.pivotCache(id)`, `ws.drawing(id)`, `ws.picture(id)`, `ws.chart(id)`, `ws.shape(id)`, `ws.slicer(id)`, the `list*` calls, and the object returned by each `add*` | Everything that acts on one table, pivot, pivot cache or drawing object; see [Handle classes](#handle-classes) |

Cell and sheet operations take no sheet argument. They are called on the `Sheet` handle, and rows, columns, and every index are 0-based. A method with a cell argument takes either `(row, col)` or an A1 string:

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0) // Sheet1; a name also works: wb.sheet('Sheet1')
ws.setValue('A1', 2)
ws.setValue('A2', 3)
ws.setFormula('A3', '=SUM(A1:A2)')
console.log(ws.getValue('A3')) // 5
console.log(ws.getValue(2, 0), ws.name, ws.index) // 5 Sheet1 0
console.log(wb.sheet('sheet1') === ws) // true
```

`wb.sheet(key)` takes a `SheetRef`: a `Sheet`, a 0-based index, or a name (matched case-insensitively). The workbook keeps one handle per sheet, so `wb.sheet(0) === wb.sheet('Sheet1')`, and `for (const ws of wb)` visits the handles in sheet order.

A handle follows its sheet through `addSheet`, `copySheet`, `ws.move`, `ws.rename`, and `removeSheet`. After `removeSheet`, every member of that handle except `workbook` throws `FormulonError` with `StatusCode.NotFound`. After `wb.dispose()`, every handle throws `StatusCode.BindingInvalidHandle`.

The sheet-management methods on `Workbook` (`removeSheet`, `setActiveSheet`) accept any `SheetRef`. Renaming and moving a sheet are methods of the `Sheet` handle: `wb.sheet('Data').rename('Model')`, `wb.sheet(1).move(0)`.

Tables, PivotTables, pivot caches and drawing objects follow the same rule. `wb.table(ref)`, `ws.pivot(ref)`, `wb.pivotCache(id)`, `ws.chart(id)` and the other lookups return a handle, the parent's `add*` call returns one, and an operation on the object is a method of the handle (`ws.pivot('Sales').addDataField(spec)`, `ws.chart(1).setTitle('Revenue')`). The parent keeps `add*`, `remove*` and `list*`.

The parent hands out one handle per object, so repeated lookups return the same object, and a handle follows its object while others are added or removed. Once the object is removed, every member of its handle except its identity members (`workbook` or `sheet`, and `objectId`, `kind` or `cacheId` where the class has them) throws `StatusCode.NotFound`.

A `list*` result is an array of handles. To serialize one, map each element through `getProperties()` (`getDrawingProperties()` on a `Drawing`) first.

Every named collection compares names by Unicode simple case folding, as sheet names do: defined names, tables, table styles, cell styles, protected ranges, pivots, slicers, people and GUID ids. `Budget` and `BUDGET` collide (`StatusCode.AlreadyExists`), `=ä` resolves a name `Ä`, and structured references and table column names fold the same way. A GUID id is accepted in either case and stored upper-case.

### A1 addresses and block access {#a1}

Every method with a cell argument takes either `(row, col)` or one A1 string in place of the pair (`ws.setNumber('A1', 5)`, `ws.evaluateCfFormula('B2', 'A1', '=TRUE')`). A method with two cell pairs takes both as coordinates or both as A1; mixing the forms throws `TypeError`.

A string that carries a sheet prefix, names a range where one cell is expected, or is not an address (`'Sheet1!A1'`, `'A1:B2'`, `''`, `'R1C1'`) throws `FormulonError` with `StatusCode.InvalidArgument`. `$A$1`, lowercase, and a leading zero (`'A01'`) are accepted.

A rectangle argument takes `'A1:B2'` as well as a `CellRect`, and a single cell such as `'A1'` is read as a 1×1 rectangle. Any other value throws `TypeError` (`Sheet.listShowPhoneticCells range must be a CellRect or an A1 string`).

A string argument or field takes a JavaScript string only, and an `ArrayBuffer` or a typed array there throws `TypeError` (`must be a string`).

Records take A1 strings wherever they hold a cell or a range: `PivotInput.anchor` is `'E1'`, a validation or conditional-format range is `'A1:B10'`, a print area is a string, and a single string stands in where an array of ranges is expected. Any other positional argument beyond a method's declared count throws `TypeError("Sheet.setNumber takes at most 2 arguments")`.

`ws.getValues(range?)` reads a block as rows of native values, with `null` for an empty cell and spilled values included; a range of more than 4,194,304 cells throws `SecurityResourceLimit`. `ws.getTypedValues(range)` returns the same block as tagged `Value`s.

An omitted or `null` `range` selects `ws.getUsedRange()` for `getValues`, `getTypedValues`, `getCellsInRange`, `iterRows` and `listCells`. A sheet with no used range yields no rows, no cells and an empty page.

`ws.setValues(a1, values)` (or `setValues(row, col, values)`) writes a rectangular array of `number | string | boolean | null | Date | ExcelError | Value` with the `setValue` rules, including the leading-`=` rule in [Formulas and text](#formulas-text). Every element and the shape are validated before the first cell is written. A write the engine itself refuses part-way, such as one that overlaps a data table, leaves the earlier cells in place.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1, 'x'], [true, null]])
console.log(ws.getValues('A1:B2'))
// [ [ 1, 'x' ], [ true, null ] ]
```

`ws.listCells(range?)` returns only the cells that hold a value, as `RangeCell[]` over the whole sheet or the given range; each element has `row`, `col`, `formula`, `value` (native) and `kind`. `ws.getUsedRange()` returns the bounding `CellRect` of the cells that hold a value or a formula, or `null` for an empty sheet, and `ws.iterRows(range?)` iterates the rows of a range (default: the used range) as arrays of native values.

### Formulas and text {#formulas-text}

A string that starts with `=` passed to `setValue` or `setValues` is entered as a formula, on the same path and with the same failures as `setFormula`. A lone `=` is a syntax error, and text that starts with `+`, `-`, `@` or the fullwidth `＝` is plain text. Text from an untrusted source goes through `ws.setText(cell, text)`, which always stores text and never reads it as a formula.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', '=1+1') // formula
ws.setText('A2', '=1+1') // the text "=1+1"
console.log(ws.getValue('A1'), ws.getValue('A2')) // 2 =1+1
```

### Dates {#dates}

`ws.setValue(cell, date)` takes a JavaScript `Date` and stores its local components (`getFullYear()` to `getSeconds()`, milliseconds dropped) as a serial, honoring the workbook's date system. A General-format cell also gets the built-in short-date format, id 14 for a whole day and id 22 when the time of day is not midnight, written in the profile's own pattern (`m/d/yy` and `m/d/yy h:mm` under en-US, `yyyy/m/d` and `yyyy/m/d h:mm` under ja-JP).

`ws.getDate(cell)` reads a number cell back as the `Date` whose local wall-clock fields equal the serial's calendar fields, so `ws.setValue(cell, ws.getDate(cell))` round-trips. A local time that does not exist, inside a daylight-saving gap, resolves as `new Date(y, m, d, h, mi, s)` does, and a time that exists is never shifted. It returns `null` for an empty cell and throws `InvalidArgument` for a cell that holds no number.

`wb.setPinnedNow` also accepts a `Date`, and `formulon.convertCivilToSerial` takes optional `hour`, `minute` and `second`.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', new Date(2026, 0, 2, 12, 30))
console.log(ws.getValue('A1')) // 46024.520833333336
console.log(ws.getDate('A1').getHours()) // 12
```

### Colors {#colors}

A color input is a `ColorInput`: a `'#RRGGBB'` or `'#AARRGGBB'` string, or a `Color` record. A read returns a `Color` with `kind` (a `ColorKind`), `argb` (the AARRGGBB number), `theme`, `tint` and `indexed`; `wb.resolveColor` renders a theme or indexed color. The same type is used in fonts, fills, borders, conditional formats, data bars, sparklines, and chart axes, titles and labels. A chart or shape fill or line colour reads as a `DrawingColor` whose `base` is a `Color`, with its DrawingML transforms and the colour Excel renders ([Charts](/workbook/charts#paint)).

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.updateCellFormat('A1', { fill: { foreground: '#FFF2CC' }, font: { color: '#C00000' } })
ws.setTabColor('#FF0000')
console.log(ws.getTabColor().kind === formulon.ColorKind.Rgb) // true
```

`ws.getTabColor()` returns the tab `Color` or `null`; `ws.setTabColor(color)` takes a `ColorInput`, and `null` removes the color.

### Recalculation and reads {#dirty}

Under `CalcMode.Auto`, the default, a value read (`getValue`, `getValues`, `getTypedValue`, `listCells`, `getDisplayText`) and a `save` first compute the cells that edits left dirty, so a read after a write sees the new value without a `recalc()` call. Such a read can run the iterative-progress callback and can fail with a recalculation status (`StatusCode` 4000-4006). Under `CalcMode.Manual` nothing is computed until `recalc()`, and a read returns the cached value (`null` when there is none). `wb.recalc()` computes the dirty cells now; `wb.hasDirtyCells()` is `true` while any cell is dirty.

A loaded file has every formula dirty only when Excel would recalculate it on open: it sets `fullCalcOnLoad` or does not carry the current `calcId`, and it is not in Manual mode. The first read or `save` then recomputes them.

Any other file opens with its stored values, apart from the formulas it marks for recalculation and those without a cached value. A file saved in Manual mode stays in Manual mode ([Reading the values stored in a file](/workbook/recalculation#reading-the-values-stored-in-a-file)).

`wb.recalcFull()` recomputes every formula, dirty or not, under any calc mode. To read the values stored in a file that loads dirty, call `wb.setCalcMode(formulon.CalcMode.Manual)` right after `load`, and `wb.setCalcOnSave(false)` to save them unchanged.

A volatile function such as `NOW()` is re-evaluated when a change or `recalc()` recomputes it, not on every read. `recalcViewport` computes the cells in view but does not clear the dirty flag.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', 1)
ws.setFormula('B1', 'A1+1')
console.log(wb.hasDirtyCells()) // true
console.log(ws.getValue('B1')) // 2
console.log(wb.hasDirtyCells()) // false
```

### Partial updates and collection lists {#patches}

A partial update is one patch record: an omitted key keeps its value, an empty patch changes nothing, and `null` clears only a key the patch type names as clearable. These calls take a patch:

- `ws.updateView`, `ws.updateCellFormat`, `ws.updatePageSetup`, `ws.updatePageMargins`, `ws.updatePrintOptions`, `ws.updateHeaderFooter`, `ws.updateFormatDefaults`
- `wb.updateIterative`, `wb.updateTableStyleDefaults`
- `pivot.updateField`, `pivot.updateFieldItem`, `pivot.updateOptions`, `pivot.updateStyleOptions`
- `cache.updateOptions`
- `chart.updateLegend`, `chart.updateDisplay`

A setter also accepts the record its getter returns and ignores the fields it cannot set. A key that is not in the patch type throws `TypeError`, and so does `null` for a key that has no cleared state.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.updateView({ zoomPct: 125, showGridLines: false, freezeCols: 2 })
ws.updateView({ freezeRows: 1 })
const view = ws.getView()
console.log(view.zoomPct, view.showGridLines, view.freezeRows, view.freezeCols) // 125 false 1 2
```

A collection is read with one `list*` method that returns a fresh array: `listFonts()`, `listFills()`, `listBorders()`, `listCellXfs()`, `listCellStyleXfs()`, `listDxfs()`, `ws.listPivots()` (handles), `pivot.listFieldItems(field)`, `cache.listFields()`, `cache.listFieldSharedItems(field)`, and `ws.listCells()`. `cache.getRecordCount` is the only count getter left. An element getter such as `getFont(index)` stays.

A table, pivot, conditional-format rule, or protected range is addressed by number or by name (`TableRef`, `PivotRef`, `CfRuleRef`, `ProtectedRangeRef`): `ws.removePivot('Pivot1')`, `ws.removeTable('Sales')`. A table matches on `displayName`, a conditional-format rule on its id. A string that looks like a number is still a name, and a boolean throws `TypeError`. The first match wins, and no match throws `FormulonError` with `StatusCode.NotFound`; a number out of range is `IndexOutOfRange`. Resolving a name walks the list, so removing many items by name in a loop is quadratic.

## Errors

A method that cannot complete throws `FormulonError`. Branch on `code`, a `StatusCode`; `formulon.enumName(formulon.StatusCode, code)` gives its name. There are no subclasses.

```js run [JavaScript]
import createFormulon, { FormulonError } from '@libraz/formulon'

const formulon = await createFormulon()
try {
  formulon.Workbook.load(new Uint8Array(0))
} catch (e) {
  if (e instanceof FormulonError) {
    console.log(e.code === formulon.StatusCode.InvalidArgument) // true
    console.log(formulon.enumName(formulon.StatusCode, e.code)) // InvalidArgument
    console.log(e.message) // Workbook.load bytes must not be empty
  }
}
```

| Failure | What is thrown |
| --- | --- |
| The engine rejects the call (empty or damaged bytes, an unknown profile id) | `FormulonError` with the matching `StatusCode` |
| A formula that does not parse, wherever it is entered | `FormulonError` with a parser `code` (1000-1014) and `parseError` |
| Use after `dispose()`, or of a removed sheet's handle | `FormulonError` with `StatusCode.BindingInvalidHandle` or `StatusCode.NotFound` |
| A missing argument, a value of the wrong type, or a primitive or `null` where an object is declared | `TypeError`, before any engine work |
| A non-finite, fractional, or out-of-range integer | `RangeError`, before any engine work |
| A negative or past-the-end position | `FormulonError` with `StatusCode.IndexOutOfRange` (`SheetIndexOutOfRange` for a sheet) |
| A negative coordinate (row, column) or quantity (count, length) | `FormulonError` with `StatusCode.InvalidArgument` |
| A lookup by natural key that finds nothing (`getDefinedName`, `getComment`, `getDataTable`) | `null`, not an exception |
| `parseReference` with text that is not a reference | `FormulonError` with a parser `code` and `parseError` |
| A name or id that resolves to nothing (`removeTable('Missing')`, `ws.removeDrawing`, `ws.chart` with an unknown id) | `FormulonError` with `StatusCode.NotFound` |
| An input or range past one of the engine's own ceilings, not an Excel limit (an over-budget file, a styled range above 134,217,728 cells) | `FormulonError` with `StatusCode.SecurityResourceLimit` (6005), whose context is `part=<name> requested=<n> limit=<n>` |
| An edit whose calculation fails after the change was applied, in a workbook that holds a circular reference under `Auto` | `FormulonError` with the calculation's code; its `context` includes `edit=applied` |
| A `Workbook` method called from the iterative progress callback or a host function callback | `FormulonError` with `StatusCode.GraphRecalcReentrant` (4005); nothing changes |

Neither package substitutes `0`, `""`, `false`, or an empty object for a missing argument, so `ws.setNumber(0, 0)` throws `TypeError`. Excel cell errors are values: `ws.getValue('A1')` returns an `ExcelError` with `code` (an `ErrorCode`) and `toString()` such as `'#DIV/0!'`, and `ErrorDisplayName[formulon.ErrorCode.Div0]` gives the same literal without a workbook. An unknown code has no entry and reads `undefined`. `getTypedValue` reports the same cell as `{ kind: ValueKind.Error, errorCode }`.

### Formula syntax errors {#parse-errors}

A formula that does not parse throws `FormulonError` whose `code` is one of the parser statuses 1000-1014 and whose `parseError` is `{ code, start, end, line, column }`:

| Field | Meaning |
| --- | --- |
| `code` | A `ParseErrorCode`. |
| `start`, `end` | UTF-16 offsets into the text passed in (`end` exclusive). |
| `line`, `column` | 1-based. |

The same error is thrown whichever way the formula enters:

- a cell
- a string starting with `=`
- an ad-hoc evaluation
- a defined name
- a conditional-format or validation formula
- a table column formula
- a pivot calculated field
- `parseReference`

For a record argument, `context` names the field (`field=formula2`). `#NAME?` is reserved for a well-formed formula that names something unknown.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
try {
  ws.setFormula('A1', '=1+')
} catch (e) {
  console.log(e.code, e.parseError.column) // 1000 4
  console.log(formulon.enumName(formulon.ParseErrorCode, e.parseError.code)) // UnexpectedEof
}
```

## Values {#value-kinds}

Reads return native values (`NativeValue`): `null` for a blank cell, a `number`, a `boolean`, a `string`, an `ExcelError` for an Excel error, and for an array result the rows as a 2-D array. `ws.getValue`, `ws.getValues`, `ws.listCells` and `ws.getCellsInRange` (the element's `value`, with its `kind`), `ws.iterRows`, `formulon.evaluateFormula` and `ws.evaluateFormula` all return them. `ws.evaluateFormula` and `formulon.evaluateFormula` give the scalar for a 1×1 result and a 2-D array otherwise, and `evaluateFormulaArray` always returns a 2-D array. `ws.setValue` accepts the same types back, `ExcelError` included (it stores a cell error), and a `Date`.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setFormula('A1', '=1/0')
ws.setNumber('A2', 42)
for (const cell of ['A1', 'A2', 'A3']) {
  const v = ws.getValue(cell)
  if (v instanceof formulon.ExcelError) console.log(cell, v.code, String(v))
  else console.log(cell, v)
}
// A1 1 #DIV/0!
// A2 42
// A3 null
```

The tagged variants keep every distinction a native value loses, such as a text cell versus a number or a range blank versus a zero: `getTypedValue`, `getTypedValues`, `evaluateTypedFormula` and `evaluateTypedFormulaArray`. A `Value` is a union discriminated by `kind` (`ValueKind`):

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(JSON.stringify(formulon.ValueKind))
// {"Blank":0,"Number":1,"Bool":2,"Text":3,"Error":4,"Array":5,"Ref":6,"Lambda":7,"Picture":8}
```

`kind` selects the payload: number values use `value.number`, Booleans use `value.boolean` (a `boolean`, not `0` / `1`), text uses `value.text`, errors use `value.errorCode` (an `ErrorCode` ordinal), a picture uses `value.pictureId`, and an array carries its rows. `Ref` and `Lambda` values carry no payload; `ws.getLambdaText(row, col)` reads a lambda's formula text. A method that takes a `Value` reads `kind` and the field that kind needs, and throws `TypeError` when the field is missing or mistyped. See [Error model](/compatibility/errors) for what each error code means.

`formulon.toNative(value)` converts a `Value` you already hold, such as one built by hand or kept from a typed read, to the native form: a blank is `null`, a number a `number`, a Boolean a `boolean`, text a `string`, an error an `ExcelError`, and an array its rows. A reference or lambda value is returned unchanged, and anything that is not a `Value` throws `TypeError`. Native reads need no conversion.

### Enum tables {#enums}

The declarations also export these enum groups. `formulon.enumName(table, value)` returns the key that has an ordinal (`enumName(formulon.CfRuleType, 3)` is `'DataBar'`) and `null` when no key has it.

| Area | Enums |
| --- | --- |
| Values and status | `ValueKind`, `ColorKind`, `ParseErrorCode` (the `parseError.code` of a syntax failure), `ErrorCode` (`Null = 0`, `Div0 = 1`, … `Python = 15`, `Unknown = 16`; the ordinal in `Value.errorCode` and the argument of `setError`), `StatusCode` (the `code` of a `FormulonError`) |
| Geometry and display | `GeometryMode` (`Display = 0`, `Print = 1`), `DisplayStatus` (`Ok = 0`, `Overflow = 1`, `InvalidFormat = 2`) |
| AutoFilter | `FilterKind`, `ComparisonOperator` (shared with conditional formats and validation), `DynamicFilterType`, `SortBy`, `SortMethod`, `DateTimeGrouping` |
| Validation | `ValidationErrorStyle` (`Stop = 0`, `Warning = 1`, `Information = 2`) |
| Conditional formats | `CfRuleType`, `DatePeriod`, `CfValueObjectType`, `IconSetName`, `CfMatchKind` (`DifferentialFormat = 0`, `ColorScale = 1`, `DataBar = 2`, `IconSet = 3`) |
| Data validation | `ValidationType` |
| Tables, charts and sparklines | `TableTotalsRowFunction`, `TableStyleElementType`, `ChartLegendPosition`, `ChartTickLabelPosition`, `ChartDomain`, `BlanksAs` |
| Page setup and text | `PageOrder`, `PaperSize` (named paper codes; the field stays a number), `PhoneticType`, `PhoneticAlignment`, `WidthPlatform`, `FontScheme` |
| Themes and styles | `ColorContext`, `ColorResolution`, `ThemeSource`, `EffectiveStyleSource` |
| Images and drawings | `ImageFormat`, `DrawingObjectKind`, `AnchorKind`, `AnchorEditAs` |
| PivotTables | `PivotAxis`, `PivotAggregation`, `PivotShowValuesAs`, `PivotFilterKind`, `PivotDatePeriod`, `PivotCalendar`, `PivotSortOrder`, `PivotReportLayout`, `PivotCellKind`, `PivotCellExpansion`, `PivotShowAsBase` (`Previous`, `Next`), plus the constant `PIVOT_VALUES_FIELD` |
| Text collation | `CollationStrength` (`Compare = 0`, `Dynamic = 1`, `ClassicExact = 2`) |
| Workbook state | `CalcMode` (saved in the file: `Auto` computes dirty cells before a read or save, `Manual` only on `recalc()`, and `AutoNoTable` is `Auto` without data tables), `CompatibilityVersion`, `RefMode`, `SheetVisibility`, `WorkbookFormat`, `ExternalLinkKind` |
| Logging | `LogLevel` (`Debug = 0`, `Info = 1`, `Warn = 2`, `Error = 3`, `Off = 4`) |

The filter enums follow the corresponding OOXML ordinals, and `ImageFormat` identifies `Png`, `Jpeg`, `Gif`, and `Bmp` in addition to `Unknown`. See the declaration file for the complete enum members.

## Workbook lifecycle

```js run [JavaScript]
import { readFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const bytes = await readFile('input.xlsx')
const wb = formulon.Workbook.load(bytes)
try {
  console.log(wb.sheet(0).getValues()) // [ [ 10, 20, 30 ] ]
  const saved = wb.save()
  console.log(saved instanceof Uint8Array) // true
} finally {
  wb.dispose()
}
console.log(wb.disposed) // true
```

Release a workbook with `dispose()` when finished. It is idempotent, and `wb.disposed` reports whether it has run. A `using` declaration does the same on runtimes that support explicit resource management:

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
let kept
{
  using wb = formulon.Workbook.createDefault()
  wb.sheet(0).setText('A1', 'hello')
  kept = wb
} // wb.dispose() runs here
console.log(kept.disposed) // true
```

`wb.getMemoryUsage()` returns an estimate in bytes of the heap the workbook occupies (cell store, shared strings, passthrough parts and metadata). `dispose()` throws `FormulonError` with `StatusCode.GraphRecalcReentrant`, and leaves the handle intact, when it is called from inside the workbook's own iterative-progress callback or another active method call of the same workbook.

## Container format

`save(format?)` returns a `Uint8Array`; `format` defaults to `WorkbookFormat.Xlsx`.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(JSON.stringify(formulon.WorkbookFormat)) // {"Xlsx":0,"Xlsb":1}

using wb = formulon.Workbook.createDefault()
wb.sheet(0).setNumber('A1', 42)
const xlsb = wb.save(formulon.WorkbookFormat.Xlsb)
using reloaded = formulon.Workbook.load(xlsb)
console.log(reloaded.sheet(0).getValue('A1')) // 42
```

`Workbook.load(bytes)` takes a `Uint8Array`, an `ArrayBuffer` or any other typed array or `DataView`; read a `Blob` with `await blob.arrayBuffer()`. It accepts either container without a separate flag: the loader detects `.xlsb` vs. `.xlsx` from the package bytes themselves, not from a file name, so the same call handles both.

| Input | Result |
| --- | --- |
| Empty input | Fails with `StatusCode.InvalidArgument`. |
| A damaged archive | Fails with one of the `StatusCode.Io*` codes. |
| Any other kind of value | Throws `TypeError`. |

`Workbook.load(bytes, { profileId })` loads under a profile without making any formula stale; see [Workbook lifecycle](/workbook/lifecycle). `save(formulon.WorkbookFormat.Xlsb)` is how JavaScript writes XLSB. See [File format support](/compatibility/file-format-support) for what round-trips through each container.

`saveWithDiagnostics(format?)` returns the saved `bytes` together with counters for losses and deferred features observed by the writer. `getDiagnostics()` returns the counters captured when the workbook was loaded. The counters have partial coverage: an all-zero result means that none of the documented losses occurred, not that the package was compared byte-for-byte or that no diagnostic event was logged.

| Result | Fields | Meaning |
| --- | --- | --- |
| `saveWithDiagnostics` | `downgradedFormulaCount` | Formula cells emitted as cached literals; always zero for XLSX. |
|  | `deferredFeatureCount` | Features the writer left out or kept only verbatim. XLSB: sheet features not lowered to records, workbook settings, custom table styles, and the custom views it leaves out. XLSX: each PivotTable of an XLSB source the reader could not read, each custom view of an XLSB source with no XLSX form (one holding an automatic page break), and each print record family of an XLSB sheet the model cannot state exactly, which is kept for an XLSB save only. Both: rich values kept as stored, once, when a rich error is saved as a plain error or their metadata part is dropped, and each drawing adjust guide left out because its preset does not define it or it repeats one. See [XLSB](/workbook/xlsb). |
|  | `droppedPartCount` | Passthrough parts dropped by either writer, including rich-value metadata kept as stored that does not convert to the other format once no cell names it. Parts a save writes again from the model or leaves out by design are not counted: the styles part, PivotTable parts, the VML drawing of notes, an `.xlsb` sheet's binary index, the calculation chain, volatile dependencies and external-link parts. |
|  | `droppedRelationshipCount` | Relationships dropped together with a part counted in `droppedPartCount`, at package, workbook or (XLSB) sheet scope. A relationship to a part the save writes again, leaves out by design or reports in `deferredFeatureCount` is not counted. |
|  | `renumberedPartCount` | Tables emitted under a writer-assigned part id; always zero for XLSB. |
| `getDiagnostics` | `undecodedFormulaCount` | Stored formulas that could not be decoded; XLSB only. |
|  | `undecodedDefinedNameCount` | Defined names skipped because they could not be decoded; XLSB only. |
|  | `undecodedPartCount` | XLSB package parts whose content type could not be resolved. |
|  | `skippedFeatureCount` | Entries dropped on load: a merge, hyperlink, data validation or conditional-format block with an unusable reference (XLSX), a table column whose header format Excel refuses to open, and XLSB records Excel would not open, such as a sheet view of a missing window or an out-of-range default format. |
|  | `unknownContentTypeCount` | OOXML workbook parts with an unrecognised content type. |

## Pinned clock

`NOW()`, `TODAY()`, and pivot relative-period filters read the host clock when the workbook is unpinned. Pin the workbook to one local civil-time reading when those results must agree within a recalculation or be reproducible across hosts. `setPinnedNow` takes a `CivilTime` object or a `Date` (read through its local getters):

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setFormula('A1', '=TEXT(NOW(),"yyyy-mm-dd hh:mm")')
wb.setPinnedNow({ year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 })
wb.recalc()
console.log(ws.getValue('A1')) // 2026-08-19 12:00
console.log(wb.getPinnedNow()) // { year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 }
wb.setPinnedNow(null) // follow the host clock again
console.log(wb.getPinnedNow()) // null
```

`getPinnedNow()` returns a `CivilTime` object when the workbook is pinned, or `null` when it follows the host clock. `setPinnedNow()` validates `year` 1900–9999, the real day range for `month` 1–12, `hour` 0–23, and `minute` / `second` 0–59; invalid fields throw `FormulonError` with `StatusCode.InvalidArgument` rather than being normalised. The values are local civil fields, not a timestamp, so they have no timezone interpretation. Setting or clearing the pin does not recalculate cached formula values; call `recalc()` explicitly. The pin is workbook model state, not file state: saving does not record it, and a reloaded workbook is unpinned.

## Profiles and formula text

New workbooks use the `win-365-en_US` profile; the `ProfileId` type lists the 28 ids, and `wb.getProfileId()` / `wb.setProfileId(id)` read and select one. A profile is workbook state: it controls locale-sensitive evaluation, number and date rendering, text comparison, and localized Excel names.

Formula input remains the English canonical spelling; use the text helpers to convert a displayed formula before storing it. The profile id is not written into the file, so apply it again after loading.

The catalog contains 28 ids, `{mac,win}-365-{ja_JP,en_US,de_DE,fr_FR,zh_CN,ko_KR,th_TH,es_ES,es_MX,pt_BR,ru_RU,zh_TW,it_IT,nl_NL}`. Locale facts for every `mac-*` profile and `win-365-ja_JP` are measured against Excel; the other 13 Windows profiles use estimated locale data.

`Workbook.createDefault()` keeps the ordinary one-sheet defaults, including Calibri 11. `Workbook.createForProfile(profileId)` also records the selected profile and applies its new-workbook defaults: body and optional phonetic fonts, the `Normal` style and first-sheet names, cell-xf alignment, phonetic settings, page margins, and the Mac row-height and base-column-width values.

It writes no theme part, so a fresh workbook reads as using the default Office theme. A `win-*` profile means Windows Excel at 100% display scaling: the new workbook states the default row height its Normal font takes (18.75 pt for 游ゴシック 11 under `win-365-ja_JP`), and the column metrics use the engine defaults. An unknown id fails with `StatusCode.InvalidArgument`.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'
using wb = formulon.Workbook.createForProfile(profile)
// Formula storage stays canonical; these helpers format text for a UI.
const shown = formulon.localizeFormula('=SUM(1.5,TRUE)', profile)
const stored = formulon.canonicalizeFormula(shown, profile)
const facts = formulon.getLocaleFacts(profile)
console.log(shown, stored, facts.decimalSeparator) // =SUMME(1,5;WAHR) =SUM(1.5,TRUE) ,
console.log(wb.getProfileId()) // mac-365-de_DE
```

`localizeFormula()` rewrites function names, list and array separators, decimal points, Boolean names, and error names. It preserves strings, external qualifiers, and structured-reference brackets, and requotes sheet qualifiers by the profile's display rule. A third argument, `ReferenceNotationOptions` `{ r1c1, baseRow, baseCol }` (the options `wb.parseReference` takes), spells references in the profile's R1C1 form ([R1C1 references](/workbook/language#r1c1)).

`canonicalizeFormula()` performs the inverse rewrite, writing the stored English quoting and, with `r1c1`, reading R1C1 back into A1.

Both are pure text transforms that install nothing, and both check the grammar first: a formula that does not parse throws `FormulonError` with a parser status and `parseError`, whose UTF-16 offsets index into the text you passed (the canonical text for `localizeFormula`, the localized text for `canonicalizeFormula`).

Use `wb.setProfileId()` for evaluation behavior and pass stored, en-invariant text to `ws.setFormula()`.

`formulon.getLocaleFacts()` returns separators, Boolean names, date order, currency, and localized error names for the selected profile. Its `collationMeasured` is true for `mac-*` profiles and false for every Windows profile, including `win-365-ja_JP`.

`formulon.compareText(a, b, strength, profileId)` returns `-1`, `0`, or `1`. `formulon.getCollationClasses(values, strength, profileId)` returns `{ classIds, classCount }`: one dense id per input `Value`, ascending in SORT order and meaningful only within that call. [Text collation](/compatibility/text-collation) defines each `CollationStrength` fold and the class rules.

`formulon.getFunctionMetadata(name)` returns only locale-invariant structure: the canonical name, arity, and availability; the human-readable `signature` and `description` are `null` until a host merges them in. `formulon.listFunctionNames()` lists the catalog, and `localizeFunctionName` and `canonicalizeFunctionName` convert one function name. A host merges its own display catalog with `formulon.mergeFunctionMetadata(base, entry, locale)`, whose BCP-47 UI locale is independent of the engine profile id.

## Functions and methods {#main-workbook-methods}

Generated from `src/wasm/formulon.d.ts` at the reference source revision. Members of `wb.ooxml` and `ws.ooxml` are listed under [Part-level members](#ooxml).

The name prefixes tell what a member is called on:

| Prefix | Members of |
| --- | --- |
| `formulon.` | The object `createFormulon()` resolves to. |
| `Workbook.` | The static factories on `formulon.Workbook`. |
| `wb.` | `Workbook` instance methods. |
| `ws.` | `Sheet` instance methods. |
| `table.`, `pivot.`, `cache.`, `drawing.`, `picture.`, `chart.`, `shape.`, `slicer.` | That handle class. |

`createFormulon` is the package export. A summary is the first sentence of the declaration's doc comment; an overload or a setter without its own comment takes the summary of the overload or the paired getter.

Below each method table, a second table lists the exported types of that section: interfaces, classes, enum tables, type aliases and constants. Expand a row to see an interface's fields or an enum's members with their values; a field's description is the first sentence of its doc comment. An enum table and the union of its ordinals share a name and are one row. `Formulon`, `Workbook`, `Sheet` and the handle interfaces have rows of their own, while their members are the methods above. Types that no section claims are under [Common types](#common-types).

::: info Reference source
These tables are generated from the core source for documentation target {{ reference.version }}. The <a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">source commit</a> is pinned so WASM, Python, and C declarations describe the same revision. Demos use published packages and display their runtime version separately.
:::

### Library, diagnostics and logging {#library}

<ApiReferenceTable surface="wasm" family="library" />

<ApiReferenceTable surface="wasm" family="library" kind="types" />

### Workbook lifecycle and I/O {#lifecycle}

<ApiReferenceTable surface="wasm" family="lifecycle" />

<ApiReferenceTable surface="wasm" family="lifecycle" kind="types" />

### Sheets and structure {#sheets}

<ApiReferenceTable surface="wasm" family="sheets" />

<ApiReferenceTable surface="wasm" family="sheets" kind="types" />

### Cells {#cells}

<ApiReferenceTable surface="wasm" family="cells" />

<ApiReferenceTable surface="wasm" family="cells" kind="types" />

### Recalculation {#calculation}

<ApiReferenceTable surface="wasm" family="calculation" />

<ApiReferenceTable surface="wasm" family="calculation" kind="types" />

### Host functions {#host-functions}

<ApiReferenceTable surface="wasm" family="host-functions" />

<ApiReferenceTable surface="wasm" family="host-functions" kind="types" />

### Read-only evaluation {#evaluation}

<ApiReferenceTable surface="wasm" family="evaluation" />

### Profiles, locale and text {#profiles}

<ApiReferenceTable surface="wasm" family="profiles" />

<ApiReferenceTable surface="wasm" family="profiles" kind="types" />

### Defined names {#names}

<ApiReferenceTable surface="wasm" family="names" />

<ApiReferenceTable surface="wasm" family="names" kind="types" />

### Tables {#tables}

<ApiReferenceTable surface="wasm" family="tables" />

<ApiReferenceTable surface="wasm" family="tables" kind="types" />

### Dependencies, spills and external links {#dependencies}

<ApiReferenceTable surface="wasm" family="dependencies" />

<ApiReferenceTable surface="wasm" family="dependencies" kind="types" />

### Sheet view and protection {#view}

<ApiReferenceTable surface="wasm" family="view" />

<ApiReferenceTable surface="wasm" family="view" kind="types" />

### Rows, columns and geometry {#rows-columns}

<ApiReferenceTable surface="wasm" family="rows-columns" />

<ApiReferenceTable surface="wasm" family="rows-columns" kind="types" />

### Display text {#display}

<ApiReferenceTable surface="wasm" family="display" />

<ApiReferenceTable surface="wasm" family="display" kind="types" />

### Styles {#styles}

<ApiReferenceTable surface="wasm" family="styles" />

<ApiReferenceTable surface="wasm" family="styles" kind="types" />

### Themes and colors {#themes}

<ApiReferenceTable surface="wasm" family="themes" />

<ApiReferenceTable surface="wasm" family="themes" kind="types" />

### Merges {#merges}

<ApiReferenceTable surface="wasm" family="merges" />

### Comments and hyperlinks {#comments-links}

<ApiReferenceTable surface="wasm" family="comments-links" />

<ApiReferenceTable surface="wasm" family="comments-links" kind="types" />

### Threaded comments and persons {#threaded-comments}

<ApiReferenceTable surface="wasm" family="threaded-comments" />

<ApiReferenceTable surface="wasm" family="threaded-comments" kind="types" />

### AutoFilter {#filters}

<ApiReferenceTable surface="wasm" family="filters" />

<ApiReferenceTable surface="wasm" family="filters" kind="types" />

### Data validation {#validation}

<ApiReferenceTable surface="wasm" family="validation" />

<ApiReferenceTable surface="wasm" family="validation" kind="types" />

### Conditional formats {#conditional-formats}

<ApiReferenceTable surface="wasm" family="conditional-formats" />

<ApiReferenceTable surface="wasm" family="conditional-formats" kind="types" />

### Images and drawings {#images}

<ApiReferenceTable surface="wasm" family="images" />

<ApiReferenceTable surface="wasm" family="images" kind="types" />

### Charts {#charts}

<ApiReferenceTable surface="wasm" family="charts" />

<ApiReferenceTable surface="wasm" family="charts" kind="types" />

### Print settings and pagination {#print}

<ApiReferenceTable surface="wasm" family="print" />

<ApiReferenceTable surface="wasm" family="print" kind="types" />

### PivotTables {#pivots}

<ApiReferenceTable surface="wasm" family="pivots" />

<ApiReferenceTable surface="wasm" family="pivots" kind="types" />

### Pivot caches {#pivot-caches}

<ApiReferenceTable surface="wasm" family="pivot-caches" />

<ApiReferenceTable surface="wasm" family="pivot-caches" kind="types" />

### Part-level members {#ooxml}

`wb.ooxml` and `ws.ooxml` hold the members that read and write the parts of the file directly. Everyday formatting does not need them: use `ws.updateCellFormat(range, patch)` and `ws.getCellFormat(cell)`, and `updateCellFormat('B:B', ...)` for a whole column or row.

- `wb.ooxml` holds the style record tables addressed by index (`listFonts`, `listFills`, `listBorders`, `listCellXfs`, `listDxfs`, `getFont`, `addFont`, `addNumberFormat`, `getNumberFormat`, `listCellStyleXfs`, `addCellStyleXf`, `addCellXf`) and the passthrough parts (`listPassthroughs`, `hasPassthrough`). The named styles are on `wb` itself (`listCellStyles`, `getCellStyle`, `setCellStyle`, `removeCellStyle`).
- `ws.ooxml` holds the XF indexes of cells, rows and columns (`getCellXfIndex`, `listCellXfIndices`, `setCellXfIndex`, `getRowXfIndex`, `setRowXfIndex`, `getColumnXfIndex`, `setColumnXfIndex`, `setRangeXfIndex`, `getRangeXfBases`, `remapRangeXfs`), the resolved format of a cell (`getEffectiveStyle(row, col)`) and the stored worksheet XML fragments (`getAutoFilterXml`, `getPageSetupXml`, `getPageMarginsXml`, `getPrintOptionsXml`, `getHeaderFooterXml`, `getSheetPrXml`, each with a setter).

<ApiReferenceTable surface="wasm" family="ooxml" />

<ApiReferenceTable surface="wasm" family="ooxml" kind="types" />

### Handle classes {#handle-classes}

A table, PivotTable, pivot cache or drawing object is a handle that stays on its object while others are added and removed; the parent keeps `add*`, `remove*`, `list*` and the lookup, and every `add*` returns the handle. Each name below starts with the variable the class is conventionally bound to. `Picture`, `Chart`, `Shape` and `Slicer` extend `Drawing` and also have its members, which are listed once under `Drawing`.

#### Table {#table-handle}

<ApiReferenceTable surface="wasm" family="table" />

<ApiReferenceTable surface="wasm" family="table" kind="types" />

#### Pivot {#pivot-handle}

<ApiReferenceTable surface="wasm" family="pivot" />

<ApiReferenceTable surface="wasm" family="pivot" kind="types" />

#### PivotCache {#pivot-cache-handle}

<ApiReferenceTable surface="wasm" family="pivot-cache" />

<ApiReferenceTable surface="wasm" family="pivot-cache" kind="types" />

#### Drawing {#drawing-handle}

<ApiReferenceTable surface="wasm" family="drawing" />

<ApiReferenceTable surface="wasm" family="drawing" kind="types" />

#### Picture {#picture-handle}

`Picture` also has the members of `Drawing`.

<ApiReferenceTable surface="wasm" family="picture" />

<ApiReferenceTable surface="wasm" family="picture" kind="types" />

#### Chart {#chart-handle}

`Chart` also has the members of `Drawing`.

<ApiReferenceTable surface="wasm" family="chart" />

<ApiReferenceTable surface="wasm" family="chart" kind="types" />

#### Shape {#shape-handle}

`Shape` also has the members of `Drawing`.

<ApiReferenceTable surface="wasm" family="shape" />

<ApiReferenceTable surface="wasm" family="shape" kind="types" />

#### Slicer {#slicer-handle}

`Slicer` also has the members of `Drawing`.

<ApiReferenceTable surface="wasm" family="slicer" />

<ApiReferenceTable surface="wasm" family="slicer" kind="types" />

### Error types {#error-types}

Status codes, error classes, parse-error positions and the cell-error ordinals. What each status means is on [Error model](/compatibility/errors).

<ApiReferenceTable surface="wasm" family="errors" kind="types" />

### Common types {#common-types}

Types that several sections use: values, cell addresses and rectangles, and sheet references.

<ApiReferenceTable surface="wasm" family="common-types" kind="types" />

## Method notes

`ws.listCells(range?)` enumerates the cells that hold a value, in row-major order, as `RangeCell[]`: formula cells, non-blank values, and spill phantoms. Styled blanks are not listed: `ws.ooxml.listCellXfIndices()` lists the styled cells and `ws.listShowPhoneticCells()` the cells carrying the Show Phonetic flag, blanks included. It differs from the paged `ws.getCellsInRange()`, which has a cursor and a limit; see [Inspect a range](/workbook/operations#inspect-a-range).

`ws.setCellPhoneticRuns()` accepts an ordered, non-overlapping UTF-16 partition of the annotated cell text. `ws.setCellPhoneticProperties()` changes its font, kana form, and alignment independently of those readings; every value setter clears both the runs and their properties, so call it after the cell's text.

`wb.recalcParallel(threadCount)` is synchronous and returns `ParallelRecalcStats`. The default `@libraz/formulon` entry evaluates this call serially and reports `workerThreadsStarted === 0`. The `@libraz/formulon/threads` entry starts workers:

| `threadCount` | Effect |
| --- | --- |
| `0` | Automatic detection, capped at 8 workers. |
| `1` | Stays on the caller thread. |
| `2..8` | Sets the worker upper bound. |

`threadCount` is optional (0 = automatic, capped at 8). A non-number is `TypeError`, a fractional or non-finite number `RangeError`, a negative number `InvalidArgument`, and one above 8 `SecurityResourceLimit`.

`wb.recalcFullParallel(threadCount)` runs `recalcFull()` the same way, takes the same `threadCount`, and marks nothing dirty when it refuses the count.

`wb.updateIterative({ enabled, maxIterations, maxChange })` stores iterative-calculation settings; an omitted key keeps its value. `wb.getIterative()` reads them back as an `IterativeSettings` object; `maxIterations` must be in `1..32767`, and anything else throws `InvalidArgument`.

`wb.setIterativeProgress(callback)` and `formulon.setLogSink(sink)` accept a function or `null`; any other value throws `TypeError` and keeps the installed callback. `setLogSink` is process-wide state.

The sink receives one `LogEvent` per event, `{ level, event, ...fields }`, where `level` is a `LogLevel` ordinal and the other keys are the event's own fields; the object is fresh and the sink owns it. An exception thrown by the sink is dropped. Delivery is synchronous in the WASM package; in Native Node a record raised on an engine thread reaches the sink after the native call that produced it returns.

A `Workbook` method called from the iterative progress callback or from a host function callback throws `FormulonError` with `code === StatusCode.GraphRecalcReentrant` (4005) and changes nothing; `hasPendingHostCalls()` is the one method a host function callback may call.

`wb.setCalcMode(mode)` takes a `CalcMode`, a setting saved in the file. `Auto` computes dirty cells before a read or a save, `Manual` only when `recalc()` is called, and `AutoNoTable` behaves as `Auto` but skips data-table results until `wb.recalcDataTables()` runs. In a workbook that holds a circular reference, an edit made under `Auto` or `AutoNoTable` calculates before it returns, and so does selecting either mode; see [When a workbook with a cycle calculates](/workbook/calculation-settings#cycle-calculation). `getFullPrecision()`, `getCalcOnSave()`, `getRefMode()`, and `getDate1904()` read the corresponding `<calcPr>` and `<workbookPr>` settings, and each has a setter. Other `<calcPr>` attributes are kept across a resave.

`wb.getCompatibilityVersion()` and `wb.setCompatibilityVersion(version)` read and set Excel's Compatibility Version, a `CompatibilityVersion` saved in the file. It decides whether `LEN`, `MID`, `FIND`, `SEARCH` and `REPLACE` count characters (`Version2`, a new workbook) or UTF-16 units (`Version1`, also a loaded file that carries no version); see [Compatibility Version](/workbook/calculation-settings#compatibility-version).

`ws.isCellStale(row, col)` (or an A1 address) tells whether a formula cell holds a value its inputs have outdated, under `Manual` or `AutoNoTable`, without recalculating; it is always `false` under `Auto`. `ws.listCircularReferences()` returns the cells of the sheet that sit in an unresolved circular reference as `CellAddress` records in row-major order; under `Auto` it calculates first, and it lists nothing while iterative calculation is on. A loaded workbook lists its cycles before any recalculation. See [Recalculation](/workbook/calculation-settings#circular-references).

`wb.getLocation()` returns where the workbook is saved as a `WorkbookLocation` `{ directory, fileName }` (`directory` is `null` when only a name is set), or `null` when it has none; loading from bytes leaves it unset. `wb.setLocation({ directory, fileName })` sets it, `null` unsets it, and a `directory` that is empty or not absolute fails with `InvalidArgument`. The folder is stored in a canonical POSIX (`/a/b`), drive (`C:/a`) or UNC (`//server/share/a`) form.

The location is metadata only and never touches a file system. It drives:

- `CELL("filename")` and `CELL("address")` ([Formula language](/workbook/language#workbook-location))
- the `Book.xlsx!Name` spelling of the workbook's own names
- the folder path and relative hyperlink targets written into a saved file

Set it to the destination before saving to a new place, as Excel's Save As does.

`wb.activeSheet()` / `wb.setActiveSheet(sheet)` read and write the active tab and return or take `Sheet` handles; setting it makes the sheet the only tab-selected one and rejects a hidden sheet. Hiding or removing the active sheet activates the next visible sheet to the right, otherwise the nearest visible one on the left.

`ws.updateView(patch)` writes any of the `SheetView` fields, and `ws.getView()` returns the whole record:

| Fields | Meaning |
| --- | --- |
| `topLeft`, `paneTopLeft` | The scroll origins, each a `CellAddress` or an A1 cell. |
| `splitXTwips`, `splitYTwips` | The split position in twips. |
| `freezeRows`, `freezeCols` | The freeze. |
| `show*` flags, `zoomPct`, `viewMode`, `rightToLeft`, `tabSelected`, `visibility` | The other view fields. |

A new workbook's first sheet reads `tabSelected: true`. A freeze and a split are exclusive: a patch that sets both throws `TypeError`, a split replaces a freeze and the other way round, and `0` removes either. The patch is checked against the merged state before anything is written; a failure the engine reports part-way leaves the fields it already applied.

`ws.getSelection()` / `ws.setSelection({ active, ranges? })` address the selection of the active pane; `active` is a `CellAddress` or an A1 cell, and `ranges` may be empty or omitted.

`ws.setRowCollapsed()` and `ws.setColumnCollapsed()` set the outline `collapsed` flag that `listRowOverrides()` and `listColumnOverrides()` report. An outline level above 7 fails with `StatusCode.InvalidArgument`.

`ws.addDataTable(input)`, `ws.getDataTable(row, col)`, and `ws.removeDataTable(row, col)` (each also takes an A1 string) manage What-If data tables (`<f t="dataTable">`). `recalc()` fills one-variable (column or row input) and two-variable tables by substituting each value into the input cells, recalculating the cells that read them, and restoring the inputs.

Writing into a result cell fails, as does a row or column insert or delete that cuts through the table or its header row and column (`StatusCode.PreconditionFailed` for the edit).

`addDataTable` fails with `StatusCode.DataTableInvalid` (8005) when:

- no input cell is given
- an input lies inside the result range
- the range overlaps another table

`ws.listShapes()`, `ws.addShape()`, `shape.update()`, and `ws.removeDrawing()` cover the shapes, text boxes, connectors, and groups of a sheet's drawing. An update rewrites only the fields it names and keeps the rest of the shape's XML. A shape the record cannot express is listed with `other: true` on its `fill` or `line`, or with empty fields, and passes through a save unchanged.

`ws.listSparklineGroups()`, `ws.addSparklineGroup()`, `ws.updateSparklineGroup()`, and `ws.removeSparklineGroup()` manage the `x14:sparklineGroups` of a sheet; a group is addressed by its `SparklineGroupId` (`addSparklineGroup()` returns it) or by position. An update keeps attributes and children outside the record; a `sparklines` array in the spec replaces the stored sparklines, and leaving it out keeps them.

`ws.listSlicers()`, `ws.addSlicer(table, column, spec)`, `slicer.update()`, and `ws.removeDrawing()` manage table slicers; `table` is a `TableRef` (an index or a `displayName`) and the table may live on another sheet. Adding one creates the slicer part, its cache, the extension entries, the defined name, and the drawing frame. Removing a slicer also removes its cache once no other slicer uses it. Removing a table or a sheet removes the slicers bound to it. Slicers over a pivot cache pass through untouched and are not listed.

`wb.getWorkbookProtection()` / `wb.setWorkbookProtection()` read and write `<workbookProtection>`, and `ws.listProtectedRanges()`, `ws.addProtectedRange()`, `ws.updateProtectedRange()`, and `ws.removeProtectedRange()` manage a sheet's `<protectedRange>` entries. Password hashes are stored as the host computes them. Neither protection is enforced on cell edits.

`ws.listTables()` returns the sheet's `Table` handles, and `table.getProperties()` reads a table's name, range, `headerRow` and `totalsRow` flags, and its columns; `table.getStyleOptions()` reads its style name and stripe toggles. A table's position in the array is its sheet-local index, and `ws.table` and `ws.removeTable` take that index, the table's name or its handle; `wb.table(name)` finds a table on any sheet. `table.update`, `rename`, `renameColumn`, and the table AutoFilter methods are members of the handle.

`table.update({ columns })` patches column `i` with element `i` through the keys `totalsRowFunction`, `totalsRowLabel`, `totalsRowFormula` and `calculatedFormula`; while the totals row is shown, its cell is written to match. A refused element names its index and field (`Table.update patch.columns[1].totalsRowFunction must be a number`), and a `columns` array longer than the table is `IndexOutOfRange`.

`table.insertRows(first?, last?)` and `insertColumns(first?, last?)` refuse these arguments:

| Argument | Result |
| --- | --- |
| A `first` that is negative or past the count | `IndexOutOfRange` |
| A `last` below `first` or outside the grid | `InvalidArgument` |
| A `last` without `first` | `TypeError` |

`wb.getTableStyle()`, `setTableStyle()`, `removeTableStyle()`, `getTableStyleDefaults()`, and `updateTableStyleDefaults()` manage custom `<tableStyles>` and the default table and PivotTable style names. Removing a style moves the tables and PivotTables that used it to the default table or PivotTable style, as the style's `table` / `pivot` flags allow. `pivot.getStyleOptions()` / `pivot.updateStyleOptions(patch)` read and write a PivotTable's style.

`wb.setDefinedName({ name, formula, scope?, comment?, hidden? })` (`scope` is a `SheetRef`; omitted or `null` is workbook scope) adds a name or replaces every attribute of the existing one in the same scope, so an omitted `comment` or `hidden` returns to its default.

`ws.setHyperlink(link)` takes a `HyperlinkInput` whose `range` is required: a `CellRect` or an A1 range, `'B2'` for one cell. A link on exactly that range is replaced in place; any other is appended, and overlapping links coexist. `ws.getHyperlink(cell)` reads the earliest-added link that covers the cell, and `ws.removeHyperlink(range)` removes every link that intersects the range, each one whole (`StatusCode.NotFound` when none does).

Setting applies Excel's Hyperlink cell style to every cell of the range: the font becomes the Normal font underlined in theme colour 10, while fill, number format, border, alignment and protection stay. An empty top-left cell receives `display`, else the stored target, else `location`, as text.

`removeHyperlink` and `clearHyperlinks` reset every cell of each removed link's range to format 0, including cells that a remaining link covers. A range to format that exceeds 134,217,728 cells and is not a whole column or row fails with `StatusCode.SecurityResourceLimit` and changes nothing.

A target is stored the way Excel stores it: an http, https or ftp URL gets a lowercase scheme and host and `/` for an empty path, and a local path becomes a `file:///` URL, resolved against the folder of `wb.getLocation()` when it is relative.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setHyperlink({ target: 'https://example.com/a', range: 'A1' })
ws.setHyperlink({ target: 'https://example.com/b', range: 'A1:B1' })
ws.setHyperlink({ target: 'https://example.com/c', range: 'A1' })
console.log(ws.listHyperlinks().map((h) => h.target)) // [ 'https://example.com/c', 'https://example.com/b' ]
console.log(ws.getHyperlink('B1').target) // https://example.com/b
console.log(ws.getValue('A1')) // https://example.com/a
ws.removeHyperlink('B1')
console.log(ws.listHyperlinks().map((h) => h.target)) // [ 'https://example.com/c' ]
console.log(ws.ooxml.getCellXfIndex('A1')) // 0
```

`ws.removeHyperlinkAt(hyperlinkIndex)` and `ws.insertHyperlinkAt(hyperlinkIndex, link)` address one link by its position in `ws.listHyperlinks()`; a `hyperlinkIndex` equal to the list length appends. They edit the list only: no cell text or format is written or reset, and an inserted target is stored verbatim. Together they undo a list edit losslessly.

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setHyperlink({ target: 'https://Example.COM', range: 'A1' })
ws.insertHyperlinkAt(0, { target: 'https://Example.COM', range: 'C1' })
console.log(ws.listHyperlinks().map((h) => h.target)) // [ 'https://Example.COM', 'https://example.com/' ]
console.log(ws.getValue('C1'), ws.ooxml.getCellXfIndex('C1')) // null null
ws.removeHyperlinkAt(1)
console.log(ws.listHyperlinks().length, ws.ooxml.getCellXfIndex('A1')) // 1 1
```

`ws.getCommentVisible()` / `ws.setCommentVisible()` read and write whether a legacy note is shown. `ws.getCellShowPhonetic()` / `ws.setCellShowPhonetic()` read and write the per-cell Show Phonetic flag; saved files carry it on constants and blanks only, not on formula cells.

`ws.listShowPhoneticCells(range?)` lists the stored cells whose flag is on, row-major, as `CellAddress` records, including blanks that carry only the flag:

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setText('A1', '東京')
ws.setCellShowPhonetic('A1', true)
ws.setCellShowPhonetic('C3', true)
console.log(ws.listShowPhoneticCells()) // [ { row: 0, col: 0 }, { row: 2, col: 2 } ]
console.log(ws.listCells().length) // 1
```

`SheetVisibility` has `Visible = 0`, `Hidden = 1`, and `VeryHidden = 2`. `ws.setVisibility(visibility)` writes the whole tab state, and `ws.getVisibility()` distinguishes the two hidden states. Hiding the only visible sheet fails with `StatusCode.PreconditionFailed`.

`wb.addSheet()` and `ws.rename()` fail with `StatusCode.InvalidSheetName` for an empty name, a name over 31 UTF-16 units, one with `: \ / ? * [ ]` and one that begins or ends with an apostrophe, and with `StatusCode.AlreadyExists` for one that matches another sheet's name under case folding. Under the `win-*` profiles, the default included, `History` in any case is refused as well; `mac-*` profiles accept it. `ws.insertRows()`, `ws.deleteRows()`, `ws.insertColumns()`, and `ws.deleteColumns()` fail with `StatusCode.PreconditionFailed` when they cut through a data table, a legacy array block, or a PivotTable, or would push one of them or a table past the grid edge.

Worksheet print settings are authored with `ws.updatePageSetup()`, `ws.updatePageMargins()`, `ws.updatePrintOptions()`, `ws.updateHeaderFooter()`, `ws.setPrintArea()`, `ws.setPrintTitles()`, `ws.setRowBreak()`, and `ws.setColumnBreak()`; `setPrintTitles({ rows, columns })` takes a `Span` or an A1 string such as `'1:2'` for each axis, and `null` removes the titles; `setRowBreak(row, input)` and `setColumnBreak(col, input)` replace the break at that position, and `null` removes it; the `*Xml` getters and setters read and replace unmodeled fragments, and `null` removes one. Header/footer inputs use decoded Excel section strings, so a literal ampersand is written as `&&`.

`ws.ooxml.setRangeXfIndex(range, xfIndex)` applies one cell-style XF index across an inclusive rectangle of up to 134,217,728 cells. A larger rectangle that is not a whole row or column selection fails with `StatusCode.SecurityResourceLimit` and changes nothing; an `xfIndex` past the cell-XF table is checked first and fails with `StatusCode.IndexOutOfRange`. Whole rows or whole columns are written as row or column formats and add no cells, so `getCellXfIndex` reads `null` there while the effective style follows the row or column.

`ws.ooxml.listCellXfIndices(range?)` lists every stored cell whose cell XF is not 0, row-major, as `XfCell` records. It also finds the format-only cells outside the used range, which `getUsedRange()` and `listCells()` leave out; a blank that carries only the Show Phonetic flag is listed by `ws.listShowPhoneticCells()` instead. It has no cell ceiling, so read a sheet formatted over a large rectangle range by range:

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setNumber('A1', 1)
ws.updateCellFormat('C5', { font: { bold: true } })
console.log(ws.getUsedRange()) // { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }
console.log(ws.ooxml.listCellXfIndices()) // [ { row: 4, col: 2, xfIndex: 1 } ]
```

Row and column styles, `ws.ooxml.resetCellXfIndex()` versus `ws.ooxml.setCellXfIndex(..., 0)`, and the `ws.ooxml.getRangeXfBases()` / `ws.ooxml.getRangeXfBasesExcluding(range, excluded)` → `ws.ooxml.remapRangeXfs(range, mapping)` attribute-only edit with its `ws.ooxml.snapshotRangeXfs()` / `ws.ooxml.restoreRangeXfs()` undo capture are described in [Styles and workbook settings](/workbook/styles). `ws.ooxml.getEffectiveStyle().source` reports whether a style came from the `Cell`, `Row`, `Column`, or `Default`.

`ws.setFormula()` validates the complete formula before changing a cell. A malformed formula throws `FormulonError` with a parser `code` and a `parseError` (see [Formula syntax errors](#parse-errors)) and leaves an existing formula, cached value, and dependency edges unchanged. A malformed formula already stored in an XLSX or XLSB file is kept as file text; after recalculation the cell yields the `#NAME?` error value. The ad-hoc `formulon.evaluateFormula()` path throws the same error for text that does not parse.

`ws.getCellsInRange(range, { cursor, limit })` returns `{ cells, nextCursor }` in row-major order. Each `RangeCell` has `row`, `col`, `formula`, `value` (native) and `kind`. Omit `cursor` for the first page and pass back `nextCursor` until it is `null`; an omitted or zero `limit` uses the 65,536-cell maximum. The second argument is a `PageOptions` object, and a positional `cursor` or `limit` throws `TypeError`. Formula cells, non-blank values, and spill phantoms are included, while styled blanks are not. `ws.getInvalidCells({ cursor, limit })` uses the same options.

Geometry methods use `GeometryMode.Display` for the 96-DPI screen model and `GeometryMode.Print` for the pagination model (DPI-stable under a Windows profile, the screen model under a Mac profile). Display methods return `DisplayStatus.Overflow` with `########` when the value is outside the format's representable range, such as an invalid date serial, and `DisplayStatus.InvalidFormat` when the format code is malformed; the latter falls back to General rendering.

`wb.setCellStyle(record)` adds or replaces a named cell style. The JavaScript record is `{ name, styleXfIndex?, builtinId?, outlineLevel?, hidden?, customBuiltin? }`; omitted fields default to `styleXfIndex: 0`, a `builtinId` of `null` (a custom style), `outlineLevel: 0`, and both flags `false`. The `styleXfIndex` points into the named-style `cellStyleXfs` table, not the per-cell `cellXfs` table.

`wb.getThemeFonts()` returns the four theme typefaces; `wb.getThemeScriptFont({ scheme, script })` reads one script entry and `wb.setThemeScriptFont({ scheme, script, typeface })` changes or appends one. The defaults and the `Jpan` fallback rule are in [Presentation and geometry](/workbook/presentation).

`cache.addFieldSharedItem(fieldIndex, value)` appends a shared item to a cache field, and `pivot.addFieldItem(fieldIndex, { cacheIndex }, { visible })` addresses a manual-filter item by that shared-item index. The index form is the only one that can identify a blank pivot member; an empty name passed to `pivot.addFieldItem()` is text matching and cannot do so. An unresolved index is accepted but filters nothing.

A field placed on an axis lists its items at once, so `addFieldItem` throws `StatusCode.AlreadyExists` for an item the field lists, and `pivot.updateFieldItem(fieldIndex, itemIndex, { visible: false })` hides one of those. `clearFieldItems(fieldIndex)` followed by `addFieldItem` sets a custom order for a field sorted `Manual`.

Data-validation input defaults `allowBlank` to `false` when omitted. Pass `allowBlank: true` to allow empty cells.

AutoFilter criteria are stored separately from row visibility. Use `ws.evaluateAutoFilter()` to inspect matches and `ws.applyAutoFilter()` to update hidden rows; `ws.clearAutoFilterCriteria()` removes criteria while retaining the AutoFilter range. `ws.validateValue()` checks a proposed value without storing it, and `ws.getInvalidCells()` enumerates existing violations.

`formulon.getImageInfo(bytes)` reads PNG, JPEG, GIF, or BMP dimensions without touching the workbook. `ws.listDrawings()` returns the anchored objects in document order as `Drawing` handles; `picture.getProperties()` copies picture bytes, `ws.addPicture()` preserves existing drawing content, and `ws.removeDrawing()` removes a picture, chart, shape or slicer frame and releases its media when no other object references it. Chart methods are described in [Charts](/workbook/charts). Threaded-comment methods include replies; `wb.listPeople()` and the other person methods keep the person list, and removing a person fails while a comment or mention still refers to that person.

`ws.getPagination()` returns the resolved print layout in one `Pagination` object: `printArea`, `rowBreaks`, `columnBreaks`, `pageCount`, `paper`, `margins`, `printable`, `scalePct`, `pageOrder`, `printTitles`, and `pages`. Each entry of `rowBreaks` and `columnBreaks` carries `manual`, `true` for a break a user placed. `paper` reports point dimensions, orientation, and whether the stored paper code was known. `pages` lists physical pages in print order. A missing declared print area leaves `printArea` empty while pagination falls back to the used range (`ws.getPrintArea()` returns `null`); the manual-break arrays parallel their break arrays.

`ws.evaluateFormula` and `ws.evaluateCfFormula` evaluate formula text against an existing workbook **without mutating it or joining the dependency graph**. They resolve local and cross-sheet references, defined names, and `ROW()` / `COLUMN()` anchoring; conditional-format evaluation also shifts relative references from the rule anchor and applies Excel-style predicate coercion, and `evaluateCfFormula` returns a `boolean`.

A 1×1 result is returned as the scalar and any other shape as a 2-D array of native values; `evaluateTypedFormula` returns the tagged `Value`, with an array as an `ArrayValue`.

A formula that reads its own anchor cell reads that cell's current value in every calculation mode, as Excel's Evaluate does, and is not a self-cycle.

`ws.evaluateFormulaArray` is the whole-array companion to `ws.evaluateFormula`. It shares the same read-only resolution and never joins the dependency graph, but always returns the whole result as rows of native values (`NativeValue[][]`; a scalar is a 1×1 array). `evaluateTypedFormulaArray` returns rows of tagged `Value`s. Range-shaped defined names evaluate as `Array` values and spill-phantom cells are enumerated by `listCells()`.

The diagram below contrasts three paths through the same workbook:

<DiagramFlow label="Mutate path: setFormula then recalc" :steps="[
  { label: 'ws.setFormula()', note: 'writes the formula into the cell' },
  { label: 'wb.recalc()', note: 'joins the graph; dependents recompute' }
]" caption="Only the mutate path writes to the workbook and joins the dependency graph." />

<DiagramFlow label="Read-only path: ws.evaluateFormula" :steps="[
  { label: 'ws.evaluateFormula()', note: 'read-only; refs, names, ROW()/COLUMN()' },
  { label: 'Native value', note: '1×1 → scalar · otherwise 2-D array' }
]" caption="A 1×1 result comes back as the scalar; =SEQUENCE(3) comes back as the three rows." />

<DiagramFlow label="Whole-array path: ws.evaluateFormulaArray" :steps="[
  { label: 'ws.evaluateFormulaArray()', note: 'same read-only resolution' },
  { label: 'Rows of values', note: 'always 2-D; a scalar is 1×1' }
]" caption="The array call returns the whole result as rows; a scalar comes back as a 1×1 array." />

## Read next

- [Workbook lifecycle](/workbook/lifecycle) — engine-side flow.
- [Sheets, cells and structure](/workbook/operations) — sheets, cells, structures.
- [Presentation and geometry](/workbook/presentation) — display text, themes, styles, dimensions, and pagination.
- [Tables and AutoFilter](/workbook/tables-autofilter) — table handles, columns, styles, and AutoFilter ranges.
- [Filters and validation](/workbook/filters-validation) — AutoFilter state and proposed-value checks.
- [Comments and notes](/workbook/comments) — threaded comments, persons and notes.
- [Images and drawings](/workbook/images) — drawing objects, picture anchors and pictures in cells.
- [Shapes](/workbook/shapes) — shapes, text boxes and connectors.
- [Slicers](/workbook/slicers) — table slicers.
- [Sparklines](/workbook/sparklines) — sparkline groups.
- [Dynamic arrays](/workbook/dynamic-arrays) — spill semantics referenced above.
- [Compatibility / Error model](/compatibility/errors) — what each error code means.
- [File format support](/compatibility/file-format-support) — what XLSB currently round-trips.
