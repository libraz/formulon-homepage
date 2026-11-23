---
description: Apply typed AutoFilters and run data-validation checks on an in-memory workbook without a UI, and see how filter state differs from row visibility.
---

# Filters and validation

Typed AutoFilters and data-validation checks expose spreadsheet decisions without requiring a UI. They operate on the in-memory workbook and use zero-based row and column indices.

<CellFeatureDemo feature="validation" />

## What you can do

- Set typed AutoFilter criteria without changing row visibility: [Set, evaluate, apply and clear](#set-evaluate-apply-and-clear).
- Evaluate a filter to see which rows match, or apply it to hide the rest: [Set, evaluate, apply and clear](#set-evaluate-apply-and-clear).
- Filter by values, custom conditions, colours, icons and sort state: [AutoFilter fields](#autofilter-fields).
- Check a proposed value against a stored rule: [Check a value](#check-a-value).
- Use formula rules and list rules: [Formula rules](#formula-rules), [List matching](#list-matching).
- Update and remove rules: [Update and remove rules](#update-and-remove-rules).

## Typed AutoFilters

Sheet filters and validation rules are methods of the `Sheet` handle (`ws = wb.sheet(key)`); table filters are methods of the `Table` handle (`table = ws.table(key)`).

`ws.getAutoFilter()` and `table.getAutoFilter()` return the `AutoFilter`, or `null` when no filter exists.

### AutoFilter fields

An `AutoFilter` contains these fields:

| Field | Holds |
| --- | --- |
| `range` | An inclusive `CellRect`, including its header. `setAutoFilter` also takes an A1 string such as `'A1:A3'` as `range`, in JavaScript and Python. |
| `columns` | Ordered `AutoFilterColumn` entries. Each `columnOffset` is an offset from the first column of the range. |
| `sort` | Optional sort state. |

`FilterKind` selects `Values`, `Custom`, `Top10`, `Dynamic`, `Color`, or `Icon`. The corresponding fields carry values, date groups, operators, thresholds, colours, or icons. `SortBy`, `SortMethod`, and `DateTimeGrouping` describe sort and date-group state.

### Custom conditions

A custom column lists its one or two `conditions`, each `{ operator, value }` with a `ComparisonOperator` and the `<customFilter val>` text. The list is empty for any other kind, and any other count is `StatusCode.InvalidArgument`.

An operator takes `Equal`, `NotEqual`, `LessThan`, `LessThanOrEqual`, `GreaterThan` and `GreaterThanOrEqual`. `Between` or `NotBetween` throws `StatusCode.InvalidArgument`.

### Icon, colour and sort criteria

An icon filter with no icon (`iconIndex` omitted or `null`) reads with the default `3Arrows` set whatever set it was authored with. It saves as Excel saves it: `iconSet="3Arrows"` with no `iconId` in `.xlsx`, and no set and no icon in `.xlsb`.

A sort condition's `descending` is a boolean.

A colour filter's or sort condition's `dxfIndex` must be below the workbook's differential-format count. Otherwise `setAutoFilter` fails with `StatusCode.IndexOutOfRange`, as a conditional-format rule does. A stored index past the count reads back as absent, so `setAutoFilter(getAutoFilter())` succeeds on a loaded file.

### Set, evaluate, apply and clear

An AutoFilter definition, its match results, and row visibility are separate states:

| Operation | Changes filter definition? | Changes row visibility? | Calculation state |
| --- | --- | --- | --- |
| `setAutoFilter` | Replaces the criteria | No | Marks visibility-dependent formulas dirty |
| `evaluateAutoFilter` | No | No; returns matches for body rows | Unchanged |
| `applyAutoFilter` | No | Hides non-matching rows and shows matches | Marks dependent formulas such as `SUBTOTAL` dirty; the next read recomputes them |
| `clearAutoFilterCriteria` | Clears criteria | Shows all body rows | Marks visibility-dependent formulas dirty |
| `setAutoFilter(null)` | Removes the definition | Leaves current visibility unchanged | Marks visibility-dependent formulas dirty |

These operations do not run recalculation themselves. After a state-changing operation, the next read in Auto calc mode recomputes the formulas that depend on filtering or row visibility; under Manual mode, call `recalc()` first.

| Call | Does |
| --- | --- |
| `setAutoFilter` | Replaces a sheet filter but does not change row visibility. |
| `evaluateAutoFilter` | Read-only. Returns an `AutoFilterEval`: `firstRow` (a row position) plus a Boolean `match` array for body rows. |
| `applyAutoFilter` | Hides excluded rows, shows matching rows, and marks dependent formulas such as `SUBTOTAL` and `AGGREGATE` dirty; the next read recomputes their values. Throws `StatusCode.NotFound` when the sheet has no filter. |
| `clearAutoFilterCriteria` | Drops criteria and shows all body rows. |
| `setAutoFilter(null)` | Removes the definition while leaving visibility unchanged. Does nothing when there is none. |

`Table` has the same five members under the same names (`getAutoFilter`, `setAutoFilter`, `evaluateAutoFilter`, `applyAutoFilter`, `clearAutoFilterCriteria`). Python uses snake_case.

Typed writes retain `xr:uid`, `calendarType`, `extLst`, and unknown AutoFilter attributes that the model does not interpret. A date-group criterion read in its plain form is written back in that form to `.xlsx` and `.xlsb`, as Excel keeps it.

### Binding names

| Call | C | Python |
| --- | --- | --- |
| `getAutoFilter` | `fm_sheet_get_auto_filter` | `get_auto_filter` |
| `setAutoFilter` | `fm_sheet_set_auto_filter` | `set_auto_filter` |
| `evaluateAutoFilter` | `fm_sheet_evaluate_auto_filter` | `evaluate_auto_filter` |
| `applyAutoFilter` | `fm_sheet_apply_auto_filter` | `apply_auto_filter` |
| `clearAutoFilterCriteria` | `fm_sheet_clear_auto_filter_criteria` | `clear_auto_filter_criteria` |

`fm_sheet_set_auto_filter(wb, sheet, NULL)` removes the filter, and so does `set_auto_filter(None)` in Python. Table calls use `fm_sheet_*_table_auto_filter`. The WASM and Native Node method names are camelCase.

### Text matching and ordering

Text equality, custom criteria, and AutoFilter ordering use the workbook's active Excel profile.

- Every `mac-*` profile follows its measured Mac Excel collation across comparisons, sorting, lookups, grouping, and AutoFilters.
- `win-*` profiles follow the Windows word sort measured on Windows Excel 365 ja-JP.

Profiles are runtime workbook state and are not saved in the file; apply the intended profile again after loading. See [Text collation](/compatibility/text-collation) for the comparison classes and examples.

Value-list matching trims only leading and trailing U+0020 ASCII spaces from both the filter entry and the cell's shown text. Tabs, non-breaking spaces (U+00A0), and ideographic spaces (U+3000) remain significant.

A custom text criterion whose value holds `*` or `?` under `LessThan`, `LessThanOrEqual`, `GreaterThan` or `GreaterThanOrEqual` is tested by match, as in Excel:

| Operator | Keeps |
| --- | --- |
| `LessThanOrEqual` | The text values the pattern matches. |
| `GreaterThan` | The text values it does not match. |
| `GreaterThanOrEqual` | Every text value. |
| `LessThan` | None. |

Numbers never pass.

A criterion entered under `NotEqual` on text with no `*` or `?` carries Excel's literal-comparison flag and compares its text as written, `~` included, so `<>~B` hides the rows holding `~B` and keeps the rows holding `B`. The flag is saved to `.xlsb` and read back from it.

## Data-validation checks

Try a proposed number against a rule that allows 0 through 100. Validation leaves A1 unchanged; the direct-write button shows that an engine write can still store a value that fails the rule. Applications that require rejection must check the validation result before writing.

<ValidationDemo />

### Stored rules

`ws.listValidations()` reads stored rules and `ws.addValidation(rule)` appends one and returns its id.

The id is an opaque `ValidationId` that each record carries as `id`. It stays valid while the workbook is open, across row and column edits, and is assigned again on load.

| Rule field | Holds |
| --- | --- |
| `ranges` | An A1 string, a `CellRect`, or an array of either. |
| `type` | A `ValidationType`: `Whole`, `Decimal`, `List`, `Date`, `Time`, `TextLength`, `Custom`. |
| `operator` | A `ComparisonOperator`: `Between` (0), `NotBetween`, `Equal`, `NotEqual`, `LessThan`, `LessThanOrEqual`, `GreaterThan`, `GreaterThanOrEqual` (7). Conditional-format `cellIs` rules and AutoFilter conditions use the same table. |
| error style | A `ValidationErrorStyle`: `Stop`, `Warning`, or `Information`. |

`enumName(ValidationType, 3)` returns `'List'` for a rule read back (Python `enum_name`).

Rule formulas are accepted with or without a leading `=` and read back with it. A formula that starts with `==` is rejected with `StatusCode.ParserUnexpectedToken`, and one that does not parse fails with its parser status and `parseError`.

### Check a value

`ws.validateValue(cell, value)` checks a proposed value without storing it. The value is given as `setValue` takes it (a number, string, boolean, `null`, `Date` or `Value`).

The result reports `valid`, `ruleId`, and `errorStyle`. `ruleId` and `errorStyle` are `null` (and `valid` is `true`) when no rule covers the cell. When rules overlap, the first stored rule wins.

`ws.getInvalidCells(cursor, limit)` returns populated cells that currently fail a rule in row-major order and supplies a resumable `nextCursor`, paged as `getCellsInRange` is. To audit an existing workbook, call `getInvalidCells()`.

Setting a value does not automatically reject it. The host must call `validateValue()`, decide what to do with the result, and then apply an accepted edit separately.

### Formula rules

Formula rules (custom formulas, list sources, and rule bounds) evaluate with the proposed value substituted wherever they read the checked cell, including through ranges and indirect references. Other cells retain their stored values, and validation does not mutate the workbook. For example, `COUNTIF($A:$A,5)>0` sees a proposed `5` in column A.

A range used in a calculation, rather than passed to a function that takes a range, reads as its top-left cell whichever cell is checked, as Excel reads a validation formula. With `A1:A3` holding 1, 2 and 3, `SUM($A$1:$A$3*2)>5` rejects every value. A range passed to a function that takes one, such as `SUM($A$1:$A$3)` or `COUNTIF`, is read whole.

### List matching

For an inline list such as `"Open,Closed"`, validation compares the text Excel shows after trimming leading and trailing U+0020 spaces. A U+0020 after each comma is dropped while parsing the list.

Text matches are exact, including case and width. Text that reads as a number is also compared numerically under the active profile, so `01`, full-width `１`, and `1e0` can match `1`, and a percentage can match `50%`.

Lists backed by a range keep their existing `MATCH(..., 0)` behavior.

Built-in number-format IDs `5`–`8` and `41`–`44` resolve to the active profile's locale-specific format codes during validation.

### Update and remove rules

`ws.updateValidation(validation, patch)` changes part of a rule. `ws.removeValidation(validation)` and `ws.clearValidations()` edit the stored rules.

| Case | Result |
| --- | --- |
| A key left out of the patch | Kept. |
| `null` for `formula1`, `formula2` or one of the four prompt and error texts | Clears it. |
| `null` for any other key | `TypeError`. |
| The record `listValidations()` returned | Can be passed back as the patch. |
| A different `type` | Throws `StatusCode.InvalidArgument`. |
| An unknown id as `validation` | Throws `StatusCode.NotFound`. |
| A position past the end as `validation` | Throws `StatusCode.IndexOutOfRange`. |

`validation` is an id or a position.

The C calls are `fm_sheet_validate_value`, `fm_sheet_get_invalid_cells`, `fm_sheet_get_validation` (by id), `fm_sheet_add_validation`, `fm_sheet_update_validation`, `fm_sheet_remove_validation`, and `fm_sheet_clear_validations`. Python uses the snake_case names (`list_validations`, `validate_value`, `get_invalid_cells`) and raises `FormulonError` for host-side failures.

::: code-group

```js run [JavaScript]
import createFormulon, { FilterKind, ValidationType } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Name'], ['Ada'], ['Bob']])
// Fields a criterion does not use may be left out; they read as zero, false or empty.
ws.setAutoFilter({
  range: 'A1:A3',
  columns: [{ columnOffset: 0, kind: FilterKind.Values, values: ['Ada'] }],
})
console.log(ws.evaluateAutoFilter().match) // [ true, false ]
ws.addValidation({
  ranges: 'B1',
  type: ValidationType.List,
  formula1: '"Open,Closed"',
})
console.log(ws.validateValue('B1', 'Open').valid) // true
console.log(ws.validateValue('B1', 'Done').valid) // false
```

```python run [Python]
from formulon import AutoFilterColumn, AutoFilterInput, DataValidationInput, FilterKind, ValidationType, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [["Name"], ["Ada"], ["Bob"]]
    ws.set_auto_filter(AutoFilterInput("A1:A3", [AutoFilterColumn(0, kind=FilterKind.VALUES, values=["Ada"])]))
    print(ws.evaluate_auto_filter().match)  # [True, False]
    ws.add_validation(DataValidationInput(type=ValidationType.LIST, ranges="B1", formula1='"Open,Closed"'))
    print(ws.validate_value("B1", "Open").valid)  # True
    print(ws.validate_value("B1", "Done").valid)  # False
```

:::

A sheet AutoFilter loaded from XLSB is read into the typed API like one from XLSX, and saving XLSB writes the sheet's filter and sort state. A date-group criterion in the rich-data form, and a top-ten or dynamic criterion without the bounds Excel computed when it last applied the filter, are left out of an XLSB save and reported ([XLSB](/workbook/xlsb)). Top-N or average criteria use all body rows. Validation rules are preserved, but no binding enforces them during mutation.

### Data-validation defaults

| Option | Default |
| --- | --- |
| `allowBlank` | `true` in JavaScript and Python alike, as Excel's dialog does. Set `allowBlank: false` (or `allow_blank=False`) to reject empty cells. |
| `showInputMessage`, `showErrorMessage` | `true`. |
| `showInCellDropdown` (Python `show_in_cell_dropdown`) | `true` when the in-cell list arrow is shown, the opposite of the file's `showDropDown` attribute. |

These apply when `ws.addValidation()` / `add_validation()` omits the option.

Use `ws.validateValue(row, col, value)` / `validate_value()` to check a proposed value without storing it, and `ws.getInvalidCells(cursor, limit)` / `get_invalid_cells()` to inspect existing violations, paged as `getCellsInRange` is. The host decides whether to accept an edit; value setters do not enforce validation. See [Filters and validation](/workbook/filters-validation).
