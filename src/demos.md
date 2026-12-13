---
title: Demos
description: Every interactive demo on the Formulon docs site, grouped by what you can try.
---

# Demos

Each demo runs the real engine in your browser; nothing is sent to a server. Each link opens the page that hosts the demo, next to the explanation it illustrates.

## Formulas and recalculation

- [Evaluate a formula](/start/evaluate): type a formula and see the engine's result, its value kind, and how errors such as `#DIV/0!` come back as values.
- [Recalculate a workbook](/start/recalculate): load an `.xlsx` or generate a sample, recalculate it, and download the saved bytes. The same demo appears in [Browser workbook upload](/scenarios/browser-upload).
- [Ad-hoc formula evaluation](/workbook/operations#ad-hoc-formula-evaluation): evaluate a formula standalone or against a seeded sheet without writing it to a cell.
- [Dependency tracing](/workbook/recalculation): select a cell in a formula chain and see its precedents and dependents, with a depth control.
- [Iterative calculation](/workbook/calculation-settings): solve a circular reference and watch the residual curve change as you adjust the tolerance.
- [Host functions](/tasks/host-functions#async): register a synchronous and an asynchronous function, watch the asynchronous cell read `#BUSY!` until its answer arrives, and recalculate to publish it.
- [Read or save](/workbook/lifecycle): load a workbook or generate a sample, recalculate it, and download the saved bytes.
- [Translate formulas and function names](/tasks/locale): switch the locale and see one stored formula in each language.

## Workbook features

- [Data-validation checks](/workbook/filters-validation): test a proposed number without writing it, then see that a direct engine write can store a value outside the rule.
- [Dynamic arrays](/workbook/dynamic-arrays): preview the spill shape of an array formula, commit it to a sheet, and trigger a `#SPILL!` case.
- [PivotTables](/workbook/pivots): configure a pivot table and inspect the cells the engine projects.
- [Inserting and deleting rows and columns](/workbook/operations): edit the structure and compare formulas before and after, including references that collapse to `#REF!`.
- [Evaluate conditional formats over a range](/workbook/conditional-formats#evaluate-a-range): edit a value in a small grid and see the matches `evaluateCfRange()` returns for a threshold rule and a color scale.
- [Create a table and insert rows](/workbook/tables-autofilter): create a table, switch its header and totals rows, insert a row, and watch the table range and a `[#Totals]` reference update.
- [XLSX and XLSB round trip](/workbook/file-formats): write one workbook into both containers and read each back.
- [Check a value before you store it](/tasks/validation): check a number against a 0-through-100 rule, then write it directly and see it stored.
- [Read the pivot layout for rendering](/tasks/pivots): change the row field, column field and aggregation and inspect the cells `getLayout()` returns.
- [See what becomes #REF!](/tasks/structure): delete a row or column that a formula reads and compare the formulas before and after.

## Compatibility

- [How far compatibility goes](/compatibility/edge-cases): run floating-point, date, coercion, locale and spill edge cases and compare each result with the value captured from Excel.
- [Function lookup](/compatibility/formula-coverage): search the function catalog read from the running engine, with arity and implementation status.
- [Error model](/compatibility/errors): compare a formula error value with a host failure from loading invalid bytes.
- [Errors: a wrong call and a refused value](/api/conventions#errors-a-wrong-call-and-a-refused-value): evaluate a formula that returns an error next to a load that throws.
- [Function catalog](/workbook/formula-engine#function-catalog): search the catalog by name or purpose, with counts read from the running engine.
- [Mac and Windows text collation](/compatibility/text-collation#mac-and-windows-profiles-use-different-models): run `MATCH`, `CODE` and `LENB` under both Japanese profiles.

## formulon-cell UI

- [Charts](/cell/charts): select the sample data, insert a chart, and explore its series and settings in the full spreadsheet demo.
- [Dynamic language switching](/cell/language-switching): try seven UI languages on the same workbook, comparing the Excel profile, localized formula, stored formula and results.
- [Full spreadsheet demo](/cell/demo): edit a seeded workbook, open menus and dialogs, switch themes and platform UI, and change which controls are visible.
- [Read-only report viewer](/cell/embedding): a fixed viewport that allows only selection and copy.
- [Fixed-input form](/cell/embedding): a sheet where only designated cells accept input.
- [UI profiles](/cell/options): switch chrome and density with `update({ ui })` without remounting.
- [Host updates and events](/cell/host-integration): push values from the host and watch the events the sheet emits.
- [Theme and locale switching](/cell/theming): change theme and UI dictionary on a mounted sheet.
- [Overlays inside a native dialog](/cell/modals): keep the sheet and its floating UI inside one dialog boundary.
