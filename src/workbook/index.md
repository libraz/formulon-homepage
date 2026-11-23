---
description: 'Overview of the Formulon workbook engine: how it opens .xlsx and .xlsb files, models and edits sheets, recalculates formulas, and saves the result.'
---

# Workbook Engine

This section explains how Formulon models, edits, recalculates, and saves workbooks. The runtime pages cover how to call the engine from each host; these pages cover what the engine does once called. The flow is the same on every host. Packaging, memory ownership, and error reporting are what differ.

<DiagramFlow :steps="[
  { label: 'Open bytes', note: 'XLSX or XLSB' },
  { label: 'Workbook model', note: 'sheets · cells · styles · names' },
  { label: 'Edit', note: 'cells or structure' },
  { label: 'Dependency graph', note: 'reference edges between cells' },
  { label: 'Recalculate', note: 'on a read, a save, or recalc()' },
  { label: 'Read or save', note: 'cached values, or bytes' }
]" label="Workbook flow: open bytes, build the model, edit, update the dependency graph, recalculate, then read values or save bytes" caption="The flow is the same on every host; only packaging, memory ownership and error reporting differ." />

## Read next {#read-next}

If the distinction between a formula and its cached value is new, start with [Basic concepts](/start/concepts). Then follow the lifecycle through calculation before exploring individual workbook features.

### Files, cells and sheets {#files-cells-sheets}

- [Lifecycle](/workbook/lifecycle) — how bytes become a workbook model and back.
- [Sheets, cells and structure](/workbook/operations) — sheets, cells, ranges, and structural edits.
- [Names, merges, hyperlinks and outlines](/workbook/names-links) — defined names, merged cells, hyperlinks, outline levels, and sheet protection.
- [Styles and workbook settings](/workbook/styles) — cell formats, named cell styles, workbook settings, and protection.
- [File formats](/workbook/file-formats) — OOXML and preservation boundaries.
- [XLSB](/workbook/xlsb) — what the XLSB writer emits, keeps, leaves out, or refuses.

### Formulas and calculation {#formulas-calculation}

- [Formula engine](/workbook/formula-engine) — value kinds, coordinates, function behavior.
- [Formula language](/workbook/language) — localized formula input, display, and Excel profiles.
- [Recalculation](/workbook/recalculation) — dirty cells, dependencies, partial recalc.
- [Calculation settings and iteration](/workbook/calculation-settings) — calc mode, the Compatibility Version, and iterative calculation.
- [Dynamic arrays](/workbook/dynamic-arrays) — spill behavior and shape-sensitive recalculation.

### Tables, pivots and rules {#tables-pivots-rules}

- [Tables and AutoFilter](/workbook/tables-autofilter) — authoring tables, their columns and styles, and AutoFilter ranges.
- [Filters and validation](/workbook/filters-validation) — visible rows and proposed-value checks.
- [Conditional formats](/workbook/conditional-formats) — rules, differential formats, and evaluation for rendering.
- [PivotTables](/workbook/pivots) — build and inspect cache-backed summaries.
- [Pivot caches](/workbook/pivot-caches) — worksheet sources, refresh, and building a cache by hand.
- [Configure PivotTable fields](/workbook/pivot-fields) — field placement, filters, grouping, and calculated fields.
- [Slicers](/workbook/slicers) — table slicers.

### Charts, drawings and display {#charts-drawings-display}

- [Charts](/workbook/charts) — read, create, and edit charts, and resolve their series against cell values.
- [Images and drawings](/workbook/images) — drawing objects, picture anchors and pictures in cells.
- [Shapes](/workbook/shapes) — shapes, text boxes and connectors.
- [Sparklines](/workbook/sparklines) — sparkline groups.
- [Comments and notes](/workbook/comments) — threaded comments, persons and notes.
- [Presentation and geometry](/workbook/presentation) — display text, themes, effective styles, dimensions, and pagination.
