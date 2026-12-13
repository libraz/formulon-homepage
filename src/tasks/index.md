---
description: 'Map of the Formulon guides: how-to pages and matching feature references for files, formulas, tables, pivots and charts, plus complete application examples.'
---

# Guides {#use-cases}

Each page below covers one job from start to finish. The examples come in a JavaScript tab and a Python tab, plus a CLI tab where the command line can do the job. Every JavaScript and Python example is a complete program, and the site's checks run each one against the documented release, so the output shown in the comments is what you get.

Rows and columns are 0-based, and a cell can be given as an A1 string. In the default calculation mode a read recalculates whatever is dirty, so the examples do not call `recalc()` between a write and a read. If you have not installed Formulon yet, start with [Install](/start/install).

Each table pairs a how-to page, which walks through a job with runnable examples, with the feature reference page that covers the same topic in full. An empty cell means that side has no page of its own.

## Files, cells and sheets {#files-cells-sheets}

| How-to | Feature reference |
| --- | --- |
| [Open, edit and save](/tasks/files) — load, edit, save, cached values | [Lifecycle](/workbook/lifecycle) — how bytes become a model and back |
| [Read and write cells](/tasks/cells) — values, blocks, dates, number formats | [Sheets, cells and structure](/workbook/operations) — sheets, cells, ranges, structural edits |
| [Insert, delete and move](/tasks/structure) — shift rules and formula effects |  |
| [Define names](/tasks/names) — workbook and sheet names | [Names and links](/workbook/names-links) — names, merges, hyperlinks, outlines, protection |
|  | [Styles and settings](/workbook/styles) — cell formats, named styles, workbook settings |
|  | [File formats](/workbook/file-formats) — OOXML and preservation boundaries |
|  | [XLSB](/workbook/xlsb) — what the XLSB writer keeps or refuses |

## Formulas and calculation {#formulas-calculation}

| How-to | Feature reference |
| --- | --- |
| [Enter and recalculate formulas](/tasks/formulas) — calculation modes, parse errors, ad-hoc evaluation | [Recalculation](/workbook/recalculation) — dirty cells, dependencies, partial recalc |
| [Spill a dynamic array](/tasks/dynamic-arrays) — spill range, `#SPILL!`, legacy arrays | [Dynamic arrays](/workbook/dynamic-arrays) — spill behavior and shape-sensitive recalculation |
| [Handle errors](/tasks/errors) — `FormulonError`, status codes, error values | [Formula engine](/workbook/formula-engine) — value kinds, coordinates, function behavior |
| [Work with profiles and locales](/tasks/locale) — Excel profiles, translation, collation | [Formula language](/workbook/language) — localized formula input and display |
| [Run off the main thread](/tasks/concurrency) — Web Workers, Node workers, Python processes |  |
| [Add your own functions](/tasks/host-functions) — host functions, async and streaming results, add-in calls |  |
|  | [Calculation settings](/workbook/calculation-settings) — calc mode, Compatibility Version, iteration |

## Tables, pivots and rules {#tables-pivots-rules}

| How-to | Feature reference |
| --- | --- |
| [Work with tables](/tasks/tables) — structured references, totals row | [Tables and AutoFilter](/workbook/tables-autofilter) — tables, columns, styles, AutoFilter ranges |
| [Build a PivotTable](/tasks/pivots) — place fields, add values, refresh | [PivotTables](/workbook/pivots) — cache-backed summaries |
| [Validate input and filter rows](/tasks/validation) — validation rules, typed AutoFilters | [Filters and validation](/workbook/filters-validation) — visible rows and proposed-value checks |
| [Add conditional formatting](/tasks/conditional-formats) — highlight rules, scales, bars, icons | [Conditional formats](/workbook/conditional-formats) — rules, differential formats, evaluation |
|  | [Pivot caches](/workbook/pivot-caches) — worksheet sources, refresh, manual caches |
|  | [PivotTable fields](/workbook/pivot-fields) — placement, filters, grouping, calculated fields |
|  | [Slicers](/workbook/slicers) — table slicers |

## Charts, drawings and display {#charts-drawings-display}

| How-to | Feature reference |
| --- | --- |
| [Create and edit a chart](/tasks/charts) — plot, axes, series, read back | [Charts](/workbook/charts) — read, create, edit, resolve series |
| [Add notes and comments](/tasks/comments) — notes, threaded comments, mentions | [Comments and notes](/workbook/comments) — threaded comments, persons, notes |
| [Render in your own UI](/tasks/render) — display text, styles, geometry, panes | [Presentation and geometry](/workbook/presentation) — display text, themes, dimensions, pagination |
| [Set up printing](/tasks/printing) — print areas, titles, page setup, breaks |  |
|  | [Images and drawings](/workbook/images) — drawing objects, picture anchors, cell pictures |
|  | [Shapes](/workbook/shapes) — shapes, text boxes, connectors |
|  | [Sparklines](/workbook/sparklines) — sparkline groups |

## Applications {#applications}

The pages above cover single tasks. The [application examples](/scenarios/) put them together into complete deployments.

| Application | Goal |
| --- | --- |
| [Browser workbook upload](/scenarios/browser-upload) | Recalculate an uploaded `.xlsx` in the browser |
| [Node service recalculation](/scenarios/node-service) | Recalculate workbooks behind an API |
| [Python batch recalculation](/scenarios/python-batch) | Recalculate reports and models in jobs |
| [openpyxl returns None](/scenarios/openpyxl-formula-values) | Fill in values openpyxl reads as `None` |
| [CI workbook regression](/scenarios/ci-regression) | Detect formula and value drift in CI |
| [All applications](/scenarios/) | Overview, shared lifecycle, and the compatibility gate |

For every option of a feature, follow the link at the end of each task page to its feature reference and to the [API reference](/api/).
