---
description: How Formulon spills dynamic-array formulas into neighboring cells, handles collisions and legacy CSE array formulas, and recalculates spill ranges.
---

# Dynamic Arrays

Dynamic arrays let one formula return multiple values that *spill* into neighboring cells. The anchor cell holds the formula; the surrounding spill range holds the computed values. Formulon models the spill shape, dependency edges, and collision behavior as part of recalculation.

::: info Glossary: spill / spill range
The rectangle of cells produced when a dynamic-array formula returns more than one value. The top-left cell (the *anchor*) holds the formula text; the other cells obtain their values from that anchor and do not hold independent formulas.
:::

::: info Glossary: anchor cell
The cell that owns the dynamic-array formula. Editing or clearing the anchor changes the whole spill. A host API can write to a non-anchor cell: the existing spill projection is invalidated and the anchor becomes dirty. After the next calculation, a blank non-anchor cell lets the spill regenerate; a non-blank cell blocks it with `#SPILL!`.
:::

## Legacy CSE array formulas

A legacy Ctrl+Shift+Enter (CSE) array formula is stored as one formula over a fixed block. Writing a value, text, formula or blank to any non-anchor cell fails with `StatusCode.PreconditionFailed` and leaves the block unchanged; writing to the anchor replaces the whole block. Every block member reports the block formula: `FORMULATEXT` returns it in braces (`{=...}`), and `ISFORMULA` returns `TRUE`.

## What to expect

- Spill ranges are computed from the formula's result shape (scalar, row, column, or 2-D array).
- A formula that changes shape dirties dependent cells and recomputes their spill anchors.
- Collisions — when a spill would overwrite a non-empty cell — return `#SPILL!` rather than silently overwriting data.
- A result of more than one cell cannot spill into a table: when its spill range touches a table, the anchor cell included, the formula returns `#SPILL!`. Removing or moving the table lets it spill again on the next recalculation.
- Spill winners and legacy array blocks resolve in a fixed recalc order, so the same workbook gives the same result on every run.
- A scalar error broadcasts against an array: the error appears in every element rather than being dropped.
- Dimension mismatches (e.g. mixing a 3-row argument with a 5-row argument under implicit broadcasting) follow Excel's error rules per function family.
- Bare ranges, arithmetic and comparison operators, and `IF` spill to the shape of their arguments. Blank cells in a bare-range spill become `0`.
- Scalar functions evaluate range arguments element-wise. Range-returning built-ins use the common spill allocator, so their results follow the same collision and out-of-grid checks.
- `@` applies implicit intersection and reduces a range or array to the value selected by the formula's anchor.
- The spill operator `#` can use an anchor computed by `OFFSET`, `INDIRECT`, `CHOOSE`, `IF`, a parenthesised reference, or a `LET`-bound name. An anchor that resolves to more than one cell returns `#REF!` instead of being silently narrowed to its top-left cell.
- `X#` over a formula that does not spill reads that formula's value as a one-cell region: a number, text or error passes through, and a formula that reads a blank gives `0`. `ROWS` and `COLUMNS` count it as one cell, so `ROWS(B1#)` over `=NA()` in `B1` is `1`. An anchor holding a constant has no region and reads `#REF!`, and a blocked anchor reads `#SPILL!`.

<DiagramFlow :steps="[
  { label: 'Anchor formula evaluates', note: 'the formula in the top-left cell' },
  { label: 'Compute result shape', note: 'scalar · row · column · 2-D' },
  { label: 'Check spill rectangle', note: 'empty → write; else #SPILL!' },
  { label: 'Check shape change', note: 'changed → dependents marked dirty' }
]" label="Spill evaluation: the anchor evaluates, the result shape is computed, the spill rectangle is checked for collisions, and dependents are marked dirty when the shape changed" caption="A collision writes no values at all: the anchor shows #SPILL! and the spill range stays empty." />

<DiagramGrid :panels="[
  {
    title: 'Spill range free',
    regions: [
      { range: 'D2:D6', label: 'D2:D6: the spill range, which D2# refers to', tone: 'card' },
      { range: 'D2', label: 'D2: the anchor, which holds the formula', tone: 'alt' }
    ],
    marks: [
      { cell: 'D2', text: '1' }, { cell: 'D3', text: '2' }, { cell: 'D4', text: '3' },
      { cell: 'D5', text: '4' }, { cell: 'D6', text: '5' }
    ]
  },
  {
    title: 'D4 occupied',
    regions: [
      { range: 'D2:D6', label: 'D2:D6: the range the result needs; nothing is spilled', tone: 'outline' },
      { range: 'D4', label: 'D4: already holds a value, so the spill is refused', tone: 'card' },
      { range: 'D2', label: 'D2: the anchor shows #SPILL!', tone: 'alt' }
    ],
    marks: [{ cell: 'D2', text: '#SPILL!' }, { cell: 'D4', text: '42' }]
  }
]" label="Two grids with the anchor in D2 holding a five-row result. In the first, D2:D6 is free and the result fills it. In the second, D4 already holds a value, so the anchor shows #SPILL! and nothing is spilled." caption="The anchor owns the whole spill range or none of it: a single occupied cell refuses the spill." />

## Array size limit

An array a formula evaluates is capped at 107,374,182 elements, whatever its shape or origin. This is the bound measured on Mac Excel 365: `A:CX+0` (106,954,752 elements) evaluates, while `A:CY+0` and `SEQUENCE(1048576,103)` (108,003,328) give the number `0` as the formula's whole result. The bound is the same under every profile, although Windows Excel abandons smaller arrays. `SUM`, `AVERAGE`, `MIN`, `MAX`, `PRODUCT` and `COUNTA` fold the result of an operation over whole rows or columns without building it, so a large whole-axis aggregate stays within the budget.

## Functions that spill

Spill behavior is most visible with:

```text
=SEQUENCE(5)
=UNIQUE(A1:A100)
=SORT(A1:B20, 2, -1)
=FILTER(A1:C50, B1:B50 > 0)
=LET(x, A1:A10, x * 2)
```

Those formulas can be run below. The upper table comes from `ws.evaluateFormulaArray()`, so the rows × columns printed beside it is the shape the engine computed, not a shape drawn to illustrate the idea; the sheet below it is a live `formulon-cell` grid holding the same formula written into `D2` and recalculated, with the selected rectangle read back from `getSpill()`. Use *Block the spill range* to put a value inside that rectangle: the anchor turns into `#SPILL!` and not one result cell is written — the collision rule above, not a special case built into the demo.

<SpillDemo />

::: tip A short way to explore the demo
Start with `=SEQUENCE(3,4)` and note the preview shape. Write it to the sheet, then block its far corner to observe that the anchor becomes `#SPILL!` without partially writing a result. Clear the blocker, switch to `=FILTER(A2:B6,B2:B6>4)`, and edit a source value in columns A or B. The preview changes immediately; the committed formula keeps its own spill range until it is recalculated.
:::

## Recalculation interaction

The recalc engine stores per-anchor spill metadata:

| Field | Purpose |
| --- | --- |
| Anchor address | Sheet / row / column of the formula owner |
| Result shape | Rows × columns of the last successful evaluation |
| Spill error | `#SPILL!` if the result could not materialize; otherwise null |
| Dependents on the range | Cells that read from any address in the spill range |

When the anchor recomputes to a different shape, dependents anywhere in the old or new spill rectangle are marked dirty.

::: tip Inspecting spill state
`ws.getSpill(row, col)` (`get_spill()` in Python) returns `null` (Python `None`) for a cell that is neither inside a spill, the anchor of a blocked one, nor a PivotTable report's anchor, and otherwise a record with `anchor` (the formula cell, or the report's anchor), `blocked`, `cause` and the `range` it covers. For a blocked anchor, `range` is the rectangle it would fill, clipped to the grid, and `cause` is `SpillCause.Occupied`, `Merged` or `BeyondEdge`; it is `null` when nothing blocks the spill. The MCP `formulon_trace` tool reads precedents, dependents, and spill info from a session. Use these when a formula returns `#SPILL!` and you need to find what occupies the target cells.
:::

## Compatibility caveats

Dynamic-array semantics depend on workbook-level flags and on whether legacy CSE (Ctrl+Shift+Enter) array formulas exist in the same sheet. For a workbook that mixes the two, compare results against the same file calculated in the target Excel version before relying on them.

## Read next

- [Recalculation](/workbook/recalculation) — how dirty cells and spill shape interact.
- [Formula coverage](/compatibility/formula-coverage) — which array-aware functions are registered.
- [Error model](/compatibility/errors) — how `#SPILL!` differs from host failures.
