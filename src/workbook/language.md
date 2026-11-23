---
title: Formula language
description: Convert localized formula text to the stored English form, inspect locale facts, and choose the Excel profile.
---

# Formula language

A spreadsheet application has three language settings to coordinate: the labels in its UI, the formula text a person reads or enters, and the profile used to calculate values. Formulon's engine handles the last two.

<CellFeatureDemo feature="language" />

[formulon-cell](/cell/language-switching) also supplies translated UI controls and coordinates their language with the workbook.

## What you can do

- Convert a localized formula to the stored English form and back: [Translate an entire formula](#translate-an-entire-formula).
- Translate a single function name: [Translate a function name](#translate-a-function-name).
- Inspect separators and display rules: [Inspect separators and display rules](#inspect-separators-and-display-rules).
- Choose calculation behavior separately from display: [Choose calculation behavior separately](#choose-calculation-behavior-separately).
- Quote sheet names correctly in formula text: [Sheet-name quoting and formula text](#sheet-name-quoting-and-formula-text).
- Switch the language of a live sheet and compare displayed and stored formulas: [Try dynamic language switching](#try-dynamic-language-switching).

## Stored and displayed formulas

The engine stores formulas with English function names, decimal points and invariant separators. Translate at the input and display boundaries; keep that stored form in files and application state.

<DiagramFlow :steps="[
  { label: 'Localized input', note: '=SUMME(1;2,5)' },
  { label: 'canonicalizeFormula', note: 'profile: mac-365-de_DE' },
  { label: 'Stored formula', note: '=SUM(1,2.5)' },
  { label: 'localizeFormula', note: 'display in the chosen language' }
]" label="Localized input is canonicalized into the stored English form and localized again for display" caption="Files and application state keep the stored English form; translation happens only at the input and display boundaries." />

## Translate an entire formula

Use a profile id for both directions. In JavaScript the calls are `formulon.localizeFormula(formula, profileId)` and `formulon.canonicalizeFormula(formula, profileId)`; in Python they are the module-level `formulon.localize_formula()` and `formulon.canonicalize_formula()`. Neither needs a workbook. These calls translate text without changing the workbook's Excel profile.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const profile = 'mac-365-de_DE'
const displayed = formulon.localizeFormula('=SUM(1,2.5)', profile)
console.log(displayed) // =SUMME(1;2,5)

const stored = formulon.canonicalizeFormula(displayed, profile)
ws.setFormula('A1', stored)
console.log(ws.getValue('A1')) // 3.5
```

```python run [Python]
import formulon
from formulon import Workbook

profile = "mac-365-de_DE"
displayed = formulon.localize_formula("=SUM(1,2.5)", profile)
print(displayed)  # =SUMME(1;2,5)

with Workbook.create_default() as wb:
    ws = wb[0]
    stored = formulon.canonicalize_formula(displayed, profile)
    ws.set_formula("A1", stored)
    print(ws["A1"])  # 3.5
```

:::

The CLI accepts stored English formulas. It has no whole-formula translation command; `--profile` selects calculation behavior. The C ABI exposes `fm_localize_formula` and `fm_canonicalize_formula`; see the [C reference](/api/c).

### What the rewrite covers

The rewrite covers:

- function names
- decimal points
- argument and array separators
- boolean literals
- error names
- built-in defined names

For built-in defined names, `_xlnm.Print_Area` is `Druckbereich` in de_DE and `Zone_d_impression` in fr_FR, and the same goes for `Print_Titles`, `_FilterDatabase`, `Criteria`, `Extract` and `Database`. `canonicalizeFormula` reads a local spelling back, in any letter case, as the `_xlnm.` form, and `localizeFormula` rewrites only that form, so a bare `Print_Area` stays as written in de_DE.

`Consolidate_Area`, `Sheet_Title`, `Auto_Open`, `Auto_Close`, `Auto_Activate`, `Auto_Deactivate`, `Data_Form` and `Recorder` are rewritten too, for example to `Konsolidierungsbereich` and `Aufzeichnung` in de_DE, and `Data_Form` to `Grille` in fr_FR. Locales with no local spelling, such as en_US and ja_JP, keep the English names.

### Defined names on their own

A defined name on its own, as Excel's Name Manager lists it, goes through `formulon.localizeDefinedName(name, profileId)` and `formulon.canonicalizeDefinedName(name, profileId)` (Python module-level `localize_defined_name()` and `canonicalize_defined_name()`).

- `_xlnm.Print_Area` is `Druckbereich` in de_DE and back.
- en_US keeps the stored letters (`_xlnm.print_area` is `print_area`).
- Any other name passes through unchanged.
- The sheet qualifier is not part of the result.

### Quoting and unchanged text

Quoted string contents, external workbook qualifiers and structured-reference brackets remain unchanged.

Sheet qualifiers are requoted for the target side. `localizeFormula` quotes a sheet name by the profile's display rule, so a sheet named `Z1S1` reads `'Z1S1'!A1` in de_DE, where `Z1S1` is a cell reference. `canonicalizeFormula` writes the stored English quoting.

### Invalid formulas

Translation is a text rewrite that installs nothing, but both directions check the grammar first. A formula that does not parse throws (Python raises `FormulaSyntaxError`) with the position as UTF-16 offsets into the text you passed, which for `canonicalizeFormula` is the localized text. See the [error model](/compatibility/errors).

### R1C1 references {#r1c1}

A third argument `{ r1c1: true }` (Python `r1c1=True`) writes every reference in R1C1 on the profile side, with the profile's row and column letters and brackets:

| Profile language | Relative reference spelling |
| --- | --- |
| de_DE | `Z(-1)S(1)` |
| fr_FR | `L(-1)C(1)` |
| es_ES | `F[-1]C[1]` |
| English and Japanese | `R[-1]C[1]` |

A relative reference is measured from the cell at `baseRow` and `baseCol` (Python `base_row`, `base_col`), 0-based and given together; an absolute reference needs no base. Without a base, a relative reference fails with `StatusCode.ParserInvalidReference` (Python `FormulaSyntaxError`).

`canonicalizeFormula` with the same options reads the R1C1 text back into A1. The options are one record type, `ReferenceNotationOptions` (C `fm_reference_notation_spec_t`), which `wb.parseReference` also takes.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'
const at = { r1c1: true, baseRow: 4, baseCol: 4 } // relative to E5
const shown = formulon.localizeFormula('=SUM(C3,$B$2)', profile, at)
console.log(shown) // =SUMME(Z(-2)S(-2);Z2S2)
console.log(formulon.canonicalizeFormula(shown, profile, at)) // =SUM(C3,$B$2)
console.log(formulon.localizeFormula('=SUM(C3,$B$2)', 'win-365-es_ES', at)) // =SUMA(F[-2]C[-2];F2C2)
console.log(formulon.localizeFormula("=Z1S1!A1", profile)) // ='Z1S1'!A1
```

```python run [Python]
import formulon

profile = "mac-365-de_DE"
at = dict(r1c1=True, base_row=4, base_col=4)  # relative to E5
shown = formulon.localize_formula("=SUM(C3,$B$2)", profile, **at)
print(shown)  # =SUMME(Z(-2)S(-2);Z2S2)
print(formulon.canonicalize_formula(shown, profile, **at))  # =SUM(C3,$B$2)
print(formulon.localize_formula("=SUM(C3,$B$2)", "win-365-es_ES", **at))  # =SUMA(F[-2]C[-2];F2C2)
print(formulon.localize_formula("=Z1S1!A1", profile))  # ='Z1S1'!A1
```

:::

A new defined name or table name that opens with a reference in the workbook profile's R1C1 letters is refused with `StatusCode.InvalidArgument`, such as `Z1S1x` under de_DE. So is a typed structured reference to an existing table so named.

Names and tables that already exist keep working, and a table may still be renamed by case.

## Translate a function name

For a function picker, use `formulon.localizeFunctionName(canonicalName, profileId)` and `formulon.canonicalizeFunctionName(localizedName, profileId)` (module-level `formulon.localize_function_name()` and `formulon.canonicalize_function_name()` in Python). An unknown profile or function throws `FormulonError` with `StatusCode.InvalidArgument` (Python `InvalidArgumentError`).

Function names differ by profile language:

| Profile language | Function names |
| --- | --- |
| German, French, Spanish (Spain and Mexico), Brazilian Portuguese, Russian, Italian, Dutch | Localized |
| Japanese | Only `DBCS`, `DOLLAR` and `USDOLLAR` are renamed |
| Traditional Chinese | Only `DBCS` is renamed |
| Simplified Chinese, Korean, Thai, US English | English names |

A language's unchanged function names do not imply that its separators, currency or text comparisons are unchanged.

`formulon.getFunctionMetadata(name)` (Python `formulon.get_function_metadata(name)`) describes the canonical function's arity and availability, and returns `null` (`None`) for an unknown name. Its result is locale-invariant; it does not provide localized descriptions or argument help. Supply those from a host-owned catalog when the UI needs them.

## Inspect separators and display rules

Use `formulon.getLocaleFacts(profileId)` rather than guessing from the browser's locale. It returns the facts object directly, and an unknown profile throws `FormulonError`. Python's module-level `formulon.get_locale_facts(profile_id)` returns the same facts.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const facts = formulon.getLocaleFacts('mac-365-de_DE')
console.log(facts.decimalSeparator, facts.listSeparator) // , ;
console.log(facts.trueName, facts.falseName) // WAHR FALSCH
```

```python run [Python]
import formulon

facts = formulon.get_locale_facts("mac-365-de_DE")
print(facts.decimal_separator, facts.list_separator)  # , ;
print(facts.true_name, facts.false_name)  # WAHR FALSCH
```

:::

Facts include grouping and array separators, date order, boolean names, currency placement and default decimal places, and localized error names.

`measured` describes whether the profile's scalar facts were captured from Excel. `collationMeasured` (`collation_measured` in Python) is separate: it is `true` for every `mac-*` profile and `false` for every `win-*` profile, including `win-365-ja_JP` even though its scalar `measured` value is `true`.

Error-name entries carry their own `measured` flag, so a measured profile does not make every error spelling measured.

## Choose calculation behavior separately

`Workbook.createDefault()` / `create_default()` uses `win-365-en_US` for a new workbook. `Workbook.createForProfile(profileId)` / `create_for_profile(profile_id)` selects another profile and applies that profile's new-workbook template defaults. There are [28 profile ids](/compatibility/locale-profiles).

A profile affects parsing of numeric and date text, currency formats, code pages, text matching and ordering, and PivotTable labels. It can change results even when the stored formula is identical.

`wb.getProfileId()` / `wb.setProfileId(profileId)` (Python `get_profile_id()` / `set_profile_id()`) read and change the profile; the id is a `ProfileId`. Changing it marks formulas dirty, and the next read recomputes them. A translation call with a different profile only changes the returned string.

The profile is not saved into XLSX or XLSB; persist it alongside the file and reapply it after loading.

The UI library uses names such as `mac-de_DE` and `windows-de_DE` for its `SpreadsheetProfileId`, while the engine uses `mac-365-de_DE` and `win-365-de_DE` for `ProfileId`. Keep each id at its own API boundary.

## Sheet-name quoting and formula text

<DiagramLayers :layers="[
  { title: 'Input', nodes: [{ label: 'Sheet name', note: 'as it appears in a reference' }] },
  { title: 'Rules', nodes: [
      { label: 'Stored formula', note: 'English rules: digit or dot first, TRUE / FALSE, A1 or R1C1 shape' },
      { label: 'ADDRESS', note: 'active profile rules: its R1C1 letters and boolean names', tone: 'alt' }
    ] },
  { title: 'Output', nodes: [{ label: '\'Name\'!A1', note: 'quoted when its rules call for it' }] }
]" label="A sheet name is quoted by English rules in stored formulas and by the active profile's rules in ADDRESS output" caption="The same sheet name can need quotes in ADDRESS output under one profile and not in a stored formula." />

### Quoting rules

Stored formulas quote a sheet name by English rules. The names that need quotes are:

- names that start with a digit or `.`
- `TRUE` / `FALSE`
- names shaped like a cell address or an R1C1 reference
- names with characters outside letters, digits, `.`, `_` and non-ASCII text (other than U+3000)

`ADDRESS` instead quotes by the active profile, because it produces display text: the profile's own R1C1 letters (`Z` and `S` in de_DE) and boolean names count, and U+3000 forces quotes only in double-byte locales.

`CELL("address")` on a cell of another sheet prints `Sheet2!$A$1`, and a reference to the formula's own sheet prints `$A$1`, qualified or not; once the workbook has a location, another sheet is prefixed with the file name ([Workbook location](#workbook-location)).

### 3-D spans

A 3-D span names every sheet from its first sheet to its last. The shapes Excel recognises are spans:

| Form | Reading |
| --- | --- |
| `Data:Mid!A1`, `'Data':Mid!A1`, `'Data:My Sheet'!A1` | A span |
| `Data:'My Sheet'!A1`, `'Data':'My Sheet'!A1` (a separately quoted second sheet) | Not a span: it ranges the name `Data` with that sheet's cell and evaluates to `#NAME?` |

Formula text quotes a span as one unit when either sheet needs quotes (`'Data:My Sheet'!A1`, in R1C1 `'Data:My Sheet'!R[-4]C[-2]`), and keeps the quotes of a qualifier after an unqualified name (`Data:'Mid'!A1`), also after a sheet rename.

Moving a sheet so that one endpoint passes the other moves that endpoint to its neighbour inside the span, and a span left with one sheet collapses to it: with `Data` moved after `Mid`, `SUM(Data:Mid!A1)` reads `SUM(Mid!A1)`.

A span entered last-to-first is stored in tab order, with the same value: `=SUM(Sheet3:Sheet1!A1)` reads back as `=SUM(Sheet1:Sheet3!A1)`, in a cell, a defined name, a conditional format or a data validation. An external span follows the linked workbook's sheet list, and a span naming a sheet or workbook the workbook does not know is stored as typed.

`IF` and `CHOOSE` return a span they select as that span, so `=SUM(IF(TRUE,Data:Mid!A1))` adds the cell across the sheets as `=SUM(Data:Mid!A1)` does; `IFS` and `SWITCH` make a selected span `#VALUE!`.

### Spelling of entered formulas

A formula entered through the API, in a cell or as a conditional-format formula or threshold, a data-validation formula or a defined-name formula, is stored in Excel's spelling. Built-in function names, A1 references, `TRUE` / `FALSE` and error literals are upper-cased, so `=sum(a1)` reads back as `=SUM(A1)`.

A sheet qualifier, a defined name and a table name take their stored spelling, a `LET` / `LAMBDA` parameter takes the spelling of its definition, and a function the engine does not know takes the spelling first seen in the workbook. Strings and external qualifiers keep the typed text, and a sheet name that needs quotes stays quoted.

A cell formula loaded from an `.xlsx` file, shared and array formulas included, is respelled the same way, as Excel respells it on open, and keeps its cached value; an `.xlsb` file's formulas already carry Excel's spelling. A loaded defined name, conditional-format, data-validation or table column formula, and an unknown function name inside a loaded cell formula, keep the text the file stores.

## Workbook location {#workbook-location}

`CELL("filename")` reads where the workbook is saved, which `wb.setLocation({ directory, fileName })` (Python `set_location(WorkbookLocationInput(...))`) sets and `wb.getLocation()` reads back. It returns `<folder>/[<file>]<sheet>` for the referenced sheet, or the active sheet without a reference, and `""` while the workbook has no folder.

With a location set, `CELL("address")` on another sheet is prefixed with the file name (`[Book.xlsx]Sheet2!$A$1`), and the whole `[book]sheet` is quoted when either part needs it (`'[Book 1.xlsx]Sheet2'!$A$1`).

The location is metadata only and never touches a file system; `setLocation` marks nothing dirty, so these values change at the next recalculation, as Excel's do after Save As. Under a `win-*` profile `CELL("filename")` writes the Windows form with `\` separators, which is an estimate, not measured against Excel.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createForProfile('mac-365-en_US')
const ws = wb.sheet(0)
wb.addSheet('Sheet2')
ws.setFormula('A1', 'CELL("filename")')
ws.setFormula('A2', 'CELL("address",Sheet2!A1)')
console.log(ws.getValues('A1:A2')) // [ [ '' ], [ 'Sheet2!$A$1' ] ]
wb.setLocation({ directory: '/Users/me/Documents', fileName: 'Book.xlsx' })
wb.recalc()
console.log(ws.getValue('A1')) // /Users/me/Documents/[Book.xlsx]Sheet1
console.log(ws.getValue('A2')) // [Book.xlsx]Sheet2!$A$1
```

```python run [Python]
from formulon import Workbook, WorkbookLocationInput

with Workbook.create_for_profile("mac-365-en_US") as wb:
    ws = wb[0]
    wb.add_sheet("Sheet2")
    ws.set_formula("A1", 'CELL("filename")')
    ws.set_formula("A2", 'CELL("address",Sheet2!A1)')
    print(ws.get_values("A1:A2"))  # [[''], ['Sheet2!$A$1']]
    wb.set_location(WorkbookLocationInput(file_name="Book.xlsx", directory="/Users/me/Documents"))
    wb.recalc()
    print(ws["A1"])  # /Users/me/Documents/[Book.xlsx]Sheet1
    print(ws["A2"])  # [Book.xlsx]Sheet2!$A$1
```

:::

While a file name is set, formula text spells a reference to the workbook's own defined name as the formula bar does (`=Book.xlsx!Rate`), and that spelling, like `[Book.xlsx]Sheet1!A1`, can be entered for this workbook without creating an external link.

Formula text that shows `SINGLE` / `ANCHORARRAY` as `@` / `#`, or places an implied `@`, is written correctly when the formula also holds non-ASCII text, such as a Japanese sheet name or a string literal. `ANCHORARRAY` of a cell that is not a spill anchor keeps its call spelling rather than an unparsable `x#`.

## Try dynamic language switching

This demo uses the real Cell UI and engine. Change the language on the mounted sheet and compare its active profile, displayed formula and stored formula. Edits remain in the same workbook. See [the language switching guide](/cell/language-switching) for host controls, persistence and failed-switch handling.

<LocaleSwitchDemo />

## Read next

- [Locale profiles](/compatibility/locale-profiles) — platform and locale coverage.
- [Text comparison and sorting](/compatibility/text-collation) — why matching and ordering depend on the profile.
- [Internationalization](/cell/i18n) — UI dictionaries and application-specific labels.
