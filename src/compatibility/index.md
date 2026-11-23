---
description: 'Start here when a workbook result differs from Excel: links to formula coverage, file formats, locale profiles, error values and oracle testing.'
---

# Compatibility

Formulon treats compatibility as something you can inspect and reproduce. Use this section when a workbook result differs from Excel, or when you want to understand which formulas and file features are implemented.

::: warning Compatibility is workload-specific
“Excel-compatible” does not mean every workbook behaves exactly like every Excel build. It means the documented profile, implemented function families, file-format support, and oracle tests match the workbook you plan to process.
:::

To see how closely Formulon follows Excel in practice, start with [How far compatibility goes](/compatibility/edge-cases): floating-point, date, coercion, locale and spill cases, each checked live against a value captured from Excel.

## What to check

1. Compare formulas against [Formula coverage](/compatibility/formula-coverage).
2. Check workbook structures in [File format support](/compatibility/file-format-support).
3. Pin the target in [Locale profiles](/compatibility/locale-profiles), then check [Text collation](/compatibility/text-collation) when comparisons, sorting, or lookup results matter.
4. Review [Error model](/compatibility/errors) so spreadsheet errors and host failures are handled separately.

::: info Current status
Formulon remains pre-1.0. Of the **{{ FUNCTION_COUNT }}** recognized names, **{{ FUNCTION_IMPLEMENTED }}** are real implementations, including the {{ FUNCTION_ENV_BOUND }} environment-bound functions (`CELL`, `INFO`), and **{{ FUNCTION_STUBS }}** are intentional unavailable service stubs. APIs can still change, so pin versions and keep a small workbook fixture set when results matter.
:::

## Coverage areas

| Area | What to check |
| --- | --- |
| Formula functions | Local implementation count, service stubs, and validation guidance in [Formula coverage](/compatibility/formula-coverage) |
| Files | Read / write / preserve boundaries in [File format support](/compatibility/file-format-support) |
| Locale and language | The 28 profile IDs, locale facts, formula localization, and runtime editor links in [Locale profiles](/compatibility/locale-profiles) and [Workbook language](/workbook/language) |
| Text behavior | Mac measured collation, Windows word sort, and per-function strength in [Text collation](/compatibility/text-collation) |
| Errors | `#VALUE!`, `#REF!`, parser failures, and host exceptions in [Error model](/compatibility/errors) |
| Verification | Captured Excel values per profile, accepted divergences, and the closure checks in [Oracle testing](/compatibility/oracle-testing) |

## Pages in this section {#pages}

| Group | Page | What it covers |
| --- | --- | --- |
| Compatibility | [Formula coverage](/compatibility/formula-coverage) | Which functions run locally and which are service stubs |
| Compatibility | [File format support](/compatibility/file-format-support) | Read, write and preserve boundaries per format |
| Compatibility | [Locale profiles](/compatibility/locale-profiles) | The profile IDs, locale facts and formula localization |
| Compatibility | [Text comparison and sorting](/compatibility/text-collation) | Collation behavior and per-function strength |
| Compatibility | [Error model](/compatibility/errors) | Spreadsheet error values versus host failures |
| How far compatibility goes | [Overview](/compatibility/edge-cases) | Selected cases checked against captured Excel values |
| How far compatibility goes | [Numbers and rounding](/compatibility/edge-cases/numbers) | Floating-point and rounding residues |
| How far compatibility goes | [Dates and times](/compatibility/edge-cases/dates) | Date serials and time handling |
| How far compatibility goes | [Blanks, coercion and error order](/compatibility/edge-cases/coercion) | Type coercion and error precedence |
| How far compatibility goes | [Text by locale and host](/compatibility/edge-cases/text) | Text results that vary by locale and operating system |
| How far compatibility goes | [Lookups, intersection and spills](/compatibility/edge-cases/lookup-spill) | Lookup matching, intersection and spill shape |
| How far compatibility goes | [Edits and saves](/compatibility/edge-cases/workbook) | Workbook behavior across edits and saves |
| How far compatibility goes | [Remaining differences](/compatibility/edge-cases/differences) | Known differences from Excel |
| How far compatibility goes | [Checking another application](/compatibility/edge-cases/evaluate) | Running the same cases against another application |
| How it is verified | [Compatibility model](/compatibility/model) | What compatibility means and how it is scoped |
| How it is verified | [Oracle testing](/compatibility/oracle-testing) | Captured Excel values, accepted divergences and closure checks |
| How it is verified | [Non-goals](/compatibility/non-goals) | What Formulon deliberately does not do |
