---
title: Custom cells and formula hints
description: Change how matching cells are displayed, describe extra function names with formula hints, and register host functions on the workbook.
---

# Custom cells and formula hints

The cell registry changes the text used to draw a cell while leaving its stored value intact for formulas, editing, and saving. Formula hints add names, argument labels, and descriptions to formula autocomplete and the argument helper; they describe calls and never compute anything. Host functions, registered on the workbook, compute.

```ts
import { mount } from '@libraz/formulon-cell'
import { ValueKind } from '@libraz/formulon'

const instance = await mount(host, {
  ui: { profile: 'standard' },
  formulaHints: [
    { name: 'TAX', args: ['amount', '[rate]'], description: 'Returns the tax on an amount.' },
  ],
  seed: (wb) => {
    const sheet = wb.sheet(0)
    sheet.setValue('A1', 'Order')
    sheet.setValue('A2', 42)
  },
})

// Paint order numbers in column A as INV-0042.
const removeFormatter = instance.cells.add({
  id: 'invoice-number',
  match: ({ sheet, at, value }) => sheet === 0 && at.col === 0 && value.kind === ValueKind.Number,
  format: ({ value }) =>
    value.kind === ValueKind.Number ? `INV-${String(value.number).padStart(4, '0')}` : null,
})
```

Cell A2 holds the number `42` and is painted as `INV-0042`. `TAX` appears in formula autocomplete with its argument labels; see [Formula hints](#formula-hints) for how a workbook gets a function of that name.

Both registries belong to the mounted instance: `instance.cells` is a `CellRegistry`, and `instance.formulaHints` a `FormulaHints`. React and Vue expose them on the instance from `onReady` or the `ready` event.

## Display formatters

A formatter substitutes the text painted in matching cells. The grid still paints that text through its normal pipeline, so font, color, fill, and alignment come from the cell's format. Only the painted text changes: the cell value, the formula bar, and the in-cell editor keep the stored value, and saving writes the stored value.

`cells.add(entry)` takes a `CellFormatter`:

| Field | Meaning |
| --- | --- |
| `id` | Stable identifier. Adding the same `id` again replaces the earlier entry. |
| `match(cell)` | Return `true` to run `format` for this cell. |
| `format(cell)` | Return the text to paint, or `null` to pass the cell to the next formatter. |
| `priority` | Lower values run first. The default is `50`. |

Both functions receive the same cell description:

| Field | Type |
| --- | --- |
| `sheet` | The zero-based sheet index. |
| `at` | `{ row, col }`, zero-based. |
| `value` | The engine's tagged value: `kind` is a `ValueKind` from `@libraz/formulon`, with `number`, `text`, `boolean`, `errorCode`, or `pictureId` beside it. |
| `formula` | The stored formula text, or `null`. |

Formatters run in priority order and the first non-`null` result is painted. When none returns text, the cell shows its number-format text as usual. A formatter's result replaces the number-format text, so a formatter that matches dates or currency takes over their display.

`cells.add()` returns a function that removes that entry only, so it does nothing after a later `add()` replaced the id. `cells.remove(id)` removes by identifier and throws `NotFound` when none has that id; `cells.get(id)` and `cells.list()` read the registered entries, and `cells.on('change', listener)` reports additions and removals. Adding or removing a formatter repaints the grid.

`match` and `format` run for each painted cell on every repaint, including scrolling. Keep them to a few comparisons, and look up any host data in a prepared `Map` rather than fetching it inside the callback.

```ts
const statusLabels = new Map([
  [1, 'Open'],
  [2, 'Shipped'],
  [3, 'Closed'],
])

instance.cells.add({
  id: 'order-status',
  priority: 10,
  match: ({ sheet, at }) => sheet === 0 && at.col === 3 && at.row > 0,
  format: ({ value }) =>
    value.kind === ValueKind.Number ? (statusLabels.get(value.number) ?? null) : null,
})
```

A status code without a label returns `null`, so the cell falls back to its normal display.

## Formula hints {#formula-hints}

The `formulaHints` option registers each `{ name, args?, description? }` entry in `instance.formulaHints`. Add more later with `add()`:

```ts
const removeNet = instance.formulaHints.add({
  name: 'NET',
  args: ['gross', 'rate'],
  description: 'Removes tax from a gross amount.',
})
```

| Member | Behavior |
| --- | --- |
| `add(entry)` | Add or replace a hint. Returns a function that removes this hint only, so it does nothing after a later `add()` replaced the name. |
| `remove(name)` | Remove a hint; throws `NotFound` when none has that name. |
| `has(name)`, `get(name)` | Check for a hint, or read it. |
| `list()`, `clear()` | List the hints; remove every hint. |
| `on('change', listener)` | Listen for additions and removals. |

Names are matched case-insensitively. Wrap an optional argument in brackets (`'[step]'`); autocomplete and the argument helper show the `args` signature and the description as the user types after `=`. `update({ formulaHints })` replaces the whole list.

A hint does not add a worksheet function, and the calculator never calls it. A workbook gets a function of its own in two ways: a defined name whose formula is a `LAMBDA`, which is saved with the workbook and evaluated by the engine, or a [host function](#host-functions) the host implements in JavaScript. A hint with the same name as either gives it argument labels and a description in the editor.

## Function help from the workbook {#function-help}

The workbook answers the same questions the cell editor's autocomplete and argument tips ask, for a host-owned formula field. Each method covers the built-in functions, the workbook's LAMBDA defined names and its host functions. A host function or LAMBDA name is reported as the workbook spells it.

| Method | Returns |
| --- | --- |
| `workbook.suggestFunctions(formula, caret, { sheet?, max? })` | `{ token, tokenStart, names }`: the partial name before `caret`, where it starts, and up to `max` (default 8) names that complete it, names that start with the typed text first. `null` when the caret is not at a function name, or sits inside one with a name character after it |
| `workbook.functionCallAt(formula, caret, { sheet? })` | `{ name, args, argIndex }`: the innermost call around `caret` by its canonical name, its argument labels, and the argument the caret is in, counted from 0. A known function with no argument labels gives `args: []`. `null` outside a call, or for an unknown name |
| `workbook.describeFunction(name, { sheet? })` | `{ name, localizedName, args, description }` for a built-in function, LAMBDA name or host function, given canonical or in the workbook's language. `null` for any other name |

```ts
const typed = '=ROUND(SUM(A1:A3), 2) + VLO'
workbook.suggestFunctions(typed, typed.length)
// { token: 'VLO', tokenStart: 24, names: ['VLOOKUP'] }

workbook.functionCallAt('=ROUND(SUM(A1:A3), ', 19)
// { name: 'ROUND', args: ['number', 'num_digits'], argIndex: 1 }

workbook.describeFunction('ROUND')
// { name: 'ROUND', localizedName: 'ROUND', args: ['number', 'num_digits'],
//   description: 'Rounds a number to a given precision.' }
```

`caret` and `tokenStart` are UTF-16 offsets into the formula, as an input's `selectionStart` gives them. Suggested names, the argument separator, and descriptions follow the workbook's locale, and there is no locale option: in a German workbook, `=SU` suggests `SUMME`, and `describeFunction('SUMME')` returns `name: 'SUM'` with `localizedName: 'SUMME'`. Without `sheet`, only the workbook-scoped LAMBDA names are included; `sheet` adds the names scoped to that sheet. A LAMBDA's arguments are its parameters, and its description is empty. A host function's arguments are its declared parameters, an optional one in brackets, and its description is the one it was registered with; a LAMBDA name of the same spelling takes precedence. A mounted spreadsheet's `formulaHints` add to its own cell editor only; these methods do not see them.

## Host functions {#host-functions}

`instance.workbook` registers functions the host implements in JavaScript, with the members of the engine `Workbook` of the same name. Formulas call them by name, and the formula editor offers them in autocomplete and the argument helper, after the workbook's LAMBDA names.

```ts
instance.workbook.addHostFunction(
  { name: 'TAX', description: 'Tax on an amount', params: [{ name: 'amount' }] },
  (_call, amount) => Number(amount) * 0.1
)
instance.workbook.sheet(0).setFormula('B1', '=TAX(A1)')
```

| Member | Behavior |
| --- | --- |
| `addHostFunction(input, callback)` | Register a function and return its name as registered. Cells that already call the name calculate with it. Throws `InvalidArgument` for a name that is not a function name (empty, starting with a digit or an underscore, or containing a space), a name the locale reads as a cell reference such as `NOW2`, or a required parameter after an optional one, and `AlreadyExists` for the name of a built-in function, a reserved word such as `TRUE`, or a host function already registered. |
| `removeHostFunction(name)`, `clearHostFunctions()` | Remove one function or all of them. Cells that call a removed name read `#NAME?` at once, including cells still waiting for a result. `removeHostFunction` throws `NotFound` when no host function has the name. |
| `getHostFunction(name)`, `listHostFunctions()` | Read a registration, or all of them in registration order. |
| `hasPendingHostCalls()` | Whether an asynchronous call is still waiting for its result. |

Registering or removing a function is a calculation change, reported by `workbook.on('change')`, and is not an undo step. An asynchronous result or a streamed value is calculated and painted when it arrives, so a cell showing `#BUSY!` updates without a host recalculation. Under manual calculation the cell keeps `#BUSY!` until the next recalculation.

A saved file keeps the formula and the last value, not the registration. In a loaded workbook, a cell that calls a function not registered keeps its saved value until the cell is calculated again, for example by editing it, and then reads `#NAME?`; `workbook.recalc()` alone does not recalculate it. [Add your own functions](/tasks/host-functions) covers the callback, argument kinds and streaming results.

## Seed a new workbook {#seed-a-new-workbook}

`seed(workbook)` receives the `Workbook` the instance creates and runs once, before the first render. It is not allowed together with `workbook`: a workbook passed in is never seeded, and passing both rejects the mount with a `TypeError`. The locale's Excel profile is already selected, so seeded formulas evaluate with the same settings as the first paint. A seed that throws rejects the mount and releases the workbook. `seed` is mostly useful for demos and tests.

React and Vue accept `formulaHints` and `seed` as props. `seed` is read when the component mounts; a changed `formulaHints` prop is applied with `update()`.

## Related pages

- [API surface](/cell/api) — the instance members and events.
- [Host integration](/cell/host-integration) — `applyChanges()`, save flows, and host providers.
- [Options](/cell/options) — feature switches, including `autocomplete`.
- [React and Vue adapters](/cell/frameworks) — the `formulaHints` and `seed` props.
- [Add your own functions](/tasks/host-functions) — host functions in the engine.
