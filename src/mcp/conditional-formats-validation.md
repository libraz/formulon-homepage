---
description: Add conditional formatting and data validation to a workbook through formulon-mcp, check which cells match, and save the rules to XLSX.
---

# Conditional formats and data validation

Ask the agent for rules in plain terms: "highlight amounts over 1,000 in red", "shade the whole row when the status is Draft", "put a Draft/Approved/Paid dropdown on column C", "allow only 0 to 2,000 in the amount column". The agent writes them with `formulon_conditional_format_operation` and `formulon_validation_operation`, checks the result in the session, and saves an `.xlsx` that Excel opens with the rules in place.

A prompt that names the source or asks for a new workbook, the range, the condition, the look, and the output file is enough:

> Create a workbook. In `Sheet1!B2:B5`, give amounts over 1000 a light red fill with dark red text. Add a dropdown with Draft, Approved, and Paid to `C2:C21`. Check which cells match, then save as `out/sales-rules.xlsx`.

## Worked example

This example creates a new workbook with `Sheet1`, then adds amounts in `B2:B5` and statuses in `C2:C5`. Choosing `win-365-en_US` makes the first sheet name predictable. Both object tools take ranges as A1 text such as `B2:B5`; a zero-based rectangle `{ "firstRow": 1, "firstCol": 1, "lastRow": 4, "lastCol": 1 }` is accepted in its place.

<SheetFigure figure="mcp-cf-validation" />

Call `formulon_open_workbook` to create a session, then call `formulon_set_range` to write the header and four records:

```json
{
  "sessionId": "sales",
  "profile": "win-365-en_US"
}
```

```json
{
  "sessionId": "sales",
  "start": "Sheet1!B1",
  "values": [
    ["Amount", "Status"],
    [1200, "Draft"],
    [850, "Approved"],
    [2050, "Paid"],
    [500, "Draft"]
  ]
}
```

The first call omits `path`, so it creates a new workbook. `formulon_set_range` writes the rectangle; its default recalculates the workbook.

### 1. Add the rule

A rule such as "greater than 1000" applies a differential format: only the properties the rule changes, such as fill and font color. The rule carries it as `format`, and the engine registers it as a *dxf* in the workbook. `formulon_conditional_format_operation` with `operation: "add"`:

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "B2:B5",
    "type": "CellIs",
    "operator": "GreaterThan",
    "formula1": "1000",
    "format": {
      "font": { "color": "#9C0006" },
      "fill": { "pattern": 1, "foreground": "#FFC7CE", "background": "#FFC7CE" }
    }
  }
}
```

`type: "CellIs"` is a cell-value rule and `operator: "GreaterThan"` compares it with `formula1`. Colors are `"#RRGGBB"` strings (`#FFC7CE` is light red, `#9C0006` dark red). `pattern: 1` is a solid fill. The response's `result` is the rule's id, a brace-wrapped GUID such as `{00000000-000E-0000-0000-000001000000}`. A rule without `format` or `dxfIndex` is accepted and still matches, but it changes nothing on screen.

### 2. Add the dropdown

`formulon_validation_operation` with `operation: "add"`:

```json
{
  "sessionId": "sales",
  "operation": "add",
  "validation": {
    "ranges": "C2:C21",
    "type": "List",
    "formula1": "\"Draft,Approved,Paid\"",
    "errorTitle": "Unknown status",
    "errorMessage": "Pick Draft, Approved, or Paid."
  }
}
```

A literal list keeps Excel's double quotes inside the string. `allowBlank`, `showInputMessage`, `showErrorMessage`, and `showInCellDropdown` default to `true`, so this rule accepts empty cells, shows the arrow, and shows the error box. The response's `result` is the new rule's id.

### 3. Check and save

Evaluate the range to see which cells the rules hit, then save with `formulon_save_session` and an explicit `.xlsx` `outputPath`. Both steps are described below.

## Conditional formats {#conditional-formats}

### Rule types

`rule.type` is a `CfRuleType` member name, and each type reads its own fields:

| `type` | Rule | Fields it reads |
| --- | --- | --- |
| `Expression` | Formula is true | `formula1` |
| `CellIs` | Cell value compares | `operator`, `formula1`, and `formula2` for `Between` / `NotBetween` |
| `ColorScale` | Color scale | `colorScale` |
| `DataBar` | Data bar | `dataBar` |
| `IconSet` | Icon set | `iconSet` |
| `Top10` | Top / bottom N | `rank`, `percent`, `bottom` |
| `AboveAverage` | Above / below average | `aboveAverage`, `equalAverage`, `stdDev` |
| `ContainsText`, `NotContainsText` | Contains / does not contain text | `text` |
| `BeginsWith`, `EndsWith` | Begins / ends with | `text` |
| `ContainsBlanks`, `NotContainsBlanks` | Blank / not blank | none |
| `ContainsErrors`, `NotContainsErrors` | Error / no error | none |
| `TimePeriod` | Date period | `timePeriod` |
| `DuplicateValues`, `UniqueValues` | Duplicate / unique values | none |

The `CellIs` `operator` is `LessThan`, `LessThanOrEqual`, `Equal`, `NotEqual`, `GreaterThanOrEqual`, `GreaterThan`, `Between`, or `NotBetween`; the data-validation `operator` below takes the same members. `timePeriod` is `Today`, `Yesterday`, `Tomorrow`, `Last7Days`, `ThisWeek`, `LastWeek`, `NextWeek`, `ThisMonth`, `LastMonth`, or `NextMonth`. A name outside the list is refused with `InvalidArgument: rule.type must be one of Expression, CellIs, ...`, and a `null` `operator` or `timePeriod` counts as omitted.

Every rule needs `ranges`: A1 text (`"A2:D5"`), a list of A1 ranges and `{firstRow, firstCol, lastRow, lastCol}` rectangles, or a mix of both. Several areas go in a list, as `["A1:A2", "C1:C2"]`; one string with spaces between areas is refused.

Formulas may be written with or without the leading `=`. Relative references in a formula are read from the top-left cell of the bounding box of all `ranges`, as in Excel, so a rule on `A2:D5` that shades every row whose status is Draft uses `$C2`:

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "A2:D5",
    "type": "Expression",
    "formula1": "$C2=\"Draft\"",
    "format": { "fill": { "foreground": "#FFEB9C" } }
  }
}
```

A formula that does not parse, or that starts with `==`, is rejected and nothing is added. For `==` the server answers `ParserUnexpectedToken: Sheet.addCfRule formula cannot start with '==' (field=formula1) [parse 34 at 1-2, line 1 column 2]`, followed by the JSON item `{"code":"ParserUnexpectedToken","message":"Sheet.addCfRule formula cannot start with '=='","context":"field=formula1","parseError":{...}}`.

Formulas read back with a leading `=`, both before and after a save and reload. Text, blank, error, and time-period rules added without `formula1` carry the formula Excel derives for them, so `formula1` reads back populated.

### Styles for formula and comparison rules

Rules of type `Expression`, `CellIs`, `Top10`, `AboveAverage`, the text, blank, and error types, `TimePeriod`, `DuplicateValues`, and `UniqueValues` show their result through a differential format. Give it in one of two ways, never both:

- `format`: a cell-format patch written inside the rule, registered as a new dxf. Its groups are `numberFormat`, `font` (`color`, `bold`, `italic`, `strike`, `underline`, `sizePt`, `name`), `fill` (`pattern`, `foreground`, `background`), `border` (`left`, `right`, `top`, `bottom`, each `{style, color}`), `alignment`, and `protection`.
- `dxfIndex`: the position of a dxf already in the workbook. Register one with the `addDxf` method on the `WorkbookOoxml` handle, which returns the index in `result`, so several rules can share one style:

```json
{
  "sessionId": "sales",
  "target": { "kind": "WorkbookOoxml" },
  "method": "addDxf",
  "args": [
    {
      "font": { "color": "#9C0006" },
      "fill": { "pattern": 1, "foreground": "#FFC7CE", "background": "#FFC7CE" }
    }
  ]
}
```

- Adding an identical record again returns the existing index. In a workbook that already has differential formats, use the returned index instead of assuming `0`.
- A `dxfIndex` past the end of the list fails with `IndexOutOfRange: Sheet.addCfRule rule.dxfIndex 0 is out of range (0 items) (dxf_index=0 count=0)`.
- Giving `format` together with `dxfIndex` is refused.
- `getDxf` with the index and `listDxfs` read registered styles back, `setDxf` overwrites one, and `formulon_workbook_api` with `operation: "describe"` and `method: "addDxf"` returns the full record declaration.
- A dxf that no rule references is not saved.

### Color scales, data bars, and icon sets

`ColorScale`, `DataBar`, and `IconSet` carry their own colors or icons and take no `format`. The payload object matching the type is required. A two-color scale from white at the lowest value to green at the highest:

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "B2:B5",
    "type": "ColorScale",
    "colorScale": {
      "thresholds": [{ "type": "Min" }, { "type": "Max" }],
      "colors": ["#FFFFFF", "#63BE7B"]
    }
  }
}
```

Threshold `type` is `Number`, `Percent`, `Percentile`, `Min`, `Max`, `Formula`, `AutoMin`, or `AutoMax`; number, percent, percentile, and formula thresholds put their value in `value` as a string. A color scale has two or three thresholds and the same number of colors. Colors are `"#RRGGBB"` or `"#AARRGGBB"` strings, or the `{kind, argb, theme, tint, indexed}` records a listing returns.

A data bar takes `min`, `max`, and `fill`, plus optional `showValue`, `minLengthPct`, `maxLengthPct`, `gradient`, `negativeFill`, `border`, `negativeBorder`, `axisColor`, `axisPosition` (`Automatic`, `Middle`, or `None`), and `direction` (`Context`, `LeftToRight`, or `RightToLeft`):

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "B2:B5",
    "type": "DataBar",
    "dataBar": {
      "min": { "type": "Min" },
      "max": { "type": "Max" },
      "fill": "#638EC6",
      "axisPosition": "Middle",
      "direction": "LeftToRight"
    }
  }
}
```

An icon set takes `name` and one threshold fewer than its icon count: two for the three-icon sets, three for four icons, four for five. A wrong count fails with `InvalidArgument: Sheet.addCfRule rule icon set fields are invalid`. Optional fields are `reverse`, `showValue`, `percent`, `floor`, and `icons`:

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "B2:B5",
    "type": "IconSet",
    "iconSet": {
      "name": "ThreeTrafficLights1",
      "thresholds": [
        { "type": "Percent", "value": "33" },
        { "type": "Percent", "value": "67" }
      ]
    }
  }
}
```

`name` is `ThreeArrows`, `ThreeArrowsGray`, `ThreeFlags`, `ThreeTrafficLights1`, `ThreeTrafficLights2`, `ThreeSigns`, `ThreeSymbols`, `ThreeSymbols2`, `FourArrows`, `FourArrowsGray`, `FourRedToBlack`, `FourRating`, `FourTrafficLights`, `FiveArrows`, `FiveArrowsGray`, `FiveRating`, `FiveQuarters`, `ThreeStars`, `ThreeTriangles`, `FiveBoxes`, or `NoIcons`. A workbook saved as `.xlsb` cannot hold a data bar whose `min` or `max` is a `Formula` threshold; that save fails with `IoFeatureNotWritable`.

### Order, list, and removal

Rules run in `priority` order, lowest first. An omitted `priority` places the new rule after the existing ones, and `stopIfTrue: true` stops lower-priority rules from applying to a cell that matched.

`operation: "list"` returns every rule on the sheet in that order as the array in `result`.

Each record has `id`, `type`, `priority`, `stopIfTrue`, `ranges` (rectangles), `dxfIndex` (`null` when the rule has no format), `formula1` and `formula2` (with a leading `=`), and the type fields, with `null` for every field the rule's type does not use.

Enum fields are member names (`"type": "CellIs"`, `"operator": "GreaterThan"`, threshold `"type": "Percent"`, icon set `"name"`, data bar `"axisPosition"` and `"direction"`), the same names `add` takes, so a listed record can be passed back as the `rule` of an `add` call unchanged.

The replay holds for each family on this page: expression, cell value, color scale, data bar, icon set, and time period rules were listed and added back, and the new listing matched the old one field for field except `id`. A replayed `id` that is already in use is replaced by a generated one, `priority` is kept as listed, and `dxfIndex` names a dxf in the same workbook. To replace a rule, remove it first.

To remove one rule, pass its position in that list:

```json
{
  "sessionId": "sales",
  "operation": "removeAt",
  "index": 1
}
```

Positions shift after each add or remove, so list again before a second `removeAt`. `operation: "clear"` removes every rule on the sheet.

### Check which cells match {#evaluate}

`operation: "evaluate"` runs every rule on the sheet over a rectangle and returns the matching cells without changing the workbook:

```json
{
  "sessionId": "sales",
  "operation": "evaluate",
  "firstRow": 1,
  "firstCol": 0,
  "lastRow": 4,
  "lastCol": 3
}
```

`result` is an array with one `{row, col, matches}` entry per cell that has at least one match; the rectangle is zero-based. Each match has `kind` (0 dxf style, 1 color scale, 2 data bar, 3 icon set) and `priority`. The remaining fields depend on `kind`:

- A dxf match carries `dxfIndex`, which is `null` when the rule has no format.
- A color-scale match carries the resolved `color`.
- A data-bar match carries `bar` with `lengthPct`, `axisPositionPct`, `isNegative`, `fill`, `border`, `gradient`, and `direction`.
- An icon-set match carries `icon` with `iconSet` and `iconIndex`.

Time-period rules depend on today's date. The evaluation uses the date given in `todaySerial`, an Excel date serial in the workbook's date system. Without `todaySerial` it uses the workbook's pinned clock when one is set, else the current date.

`0` is a valid serial, not a way to disable time-period rules. Its calendar date depends on whether the workbook uses the 1900 or 1904 date system.

This rule shades dates in the current month; for a workbook using the 1900 system, 2026-10-13 is serial `46308`:

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "D2:D5",
    "type": "TimePeriod",
    "timePeriod": "ThisMonth",
    "format": { "fill": { "foreground": "#FFEB9C" } }
  }
}
```

```json
{
  "sessionId": "sales",
  "operation": "evaluate",
  "firstRow": 1,
  "firstCol": 3,
  "lastRow": 4,
  "lastCol": 3,
  "todaySerial": 46308
}
```

`formulon_preview_range` does not draw conditional formatting, so `evaluate` is the way to confirm a rule before the file is opened in Excel.

## Data validation {#data-validation}

`validation.type` is a `ValidationType` member name that chooses what a cell may hold, and `operator` with `formula1` and `formula2` sets the bounds:

| `type` | Allows | Bounds |
| --- | --- | --- |
| `None` | Anything | none |
| `Whole` | Whole numbers | `operator`, `formula1`, `formula2` |
| `Decimal` | Decimals | `operator`, `formula1`, `formula2` |
| `List` | A value from a list | `formula1` |
| `Date` | Dates | `operator`, `formula1`, `formula2` |
| `Time` | Times | `operator`, `formula1`, `formula2` |
| `TextLength` | Text of a given length | `operator`, `formula1`, `formula2` |
| `Custom` | Values for which a formula is true | `formula1` |

`operator` is `Between`, `NotBetween`, `Equal`, `NotEqual`, `LessThan`, `LessThanOrEqual`, `GreaterThan`, or `GreaterThanOrEqual`. `formula2` is the upper bound for `Between` and `NotBetween`. When `operator` is omitted it is `Between`.

A `type` or `operator` outside the lists is refused, for example `InvalidArgument: validation.type must be one of None, Whole, Decimal, List, Date, Time, TextLength, Custom`.

`ranges` follows the same rules as for conditional formats, except that it must not name a sheet: `Sheet1!I9` fails with `InvalidArgument: Sheet.addValidation validation.ranges[0] must not name a sheet (address=Sheet1!I9)`; the `sheet` argument picks the sheet.

### Dropdown list

`formula1` is either a quoted literal list, as in the worked example, or a reference to cells that hold the choices, such as `"$H$2:$H$5"`. Set `showInCellDropdown: false` to keep the list check without showing the in-cell arrow.

### Number range

Amounts from 0 to 2,000, with an input prompt shown when the cell is selected:

```json
{
  "sessionId": "sales",
  "operation": "add",
  "validation": {
    "ranges": "B2:B21",
    "type": "Decimal",
    "operator": "Between",
    "formula1": "0",
    "formula2": "2000",
    "promptTitle": "Amount",
    "promptMessage": "Enter 0 to 2000."
  }
}
```

### Custom formula

A `Custom` rule accepts the entry when the formula is true. Relative references follow the top-left cell of the bounding box of all ranges, and the leading `=` is optional. This one keeps region names in `A2:A21` unique:

```json
{
  "sessionId": "sales",
  "operation": "add",
  "validation": {
    "ranges": "A2:A21",
    "type": "Custom",
    "formula1": "COUNTIF($A$2:$A$21,A2)=1",
    "errorMessage": "Each region appears once."
  }
}
```

### Messages

`errorStyle` decides what Excel does with a rejected entry: `Stop` (the default), `Warning`, or `Information`. `allowBlank`, `showInputMessage`, and `showErrorMessage` default to `true`; set one to `false` to turn it off, for example `allowBlank: false` to reject empty entries. `errorTitle`, `errorMessage`, `promptTitle`, and `promptMessage` fill in the error box and the input prompt.

### List, remove, and check existing values

`operation: "list"` returns the sheet's rules as the array in `result`, each with every field filled in: `id`, `ranges` (rectangles), `type`, `operator`, `errorStyle`, the four booleans, `formula1` and `formula2` (with a leading `=`, or `null`), and the four message texts (`null` when unset).

Enum fields are member names, so a listed record can be passed back as the `validation` of an `add` call unchanged. Validations of each kind on this page (list, decimal, custom, and whole with `Warning`) were listed and added back with an identical listing apart from `id`; the `id` of an added record is ignored and a new one is assigned.

A successful `add` returns that id as `result`, a string such as `"1"`. `removeAt` takes a position from the list, and `clear` removes all of them.

Adding a rule does not change cells that already hold values. To find values that break a rule, call `getInvalidCells` on the sheet through `formulon_workbook_call`:

```json
{
  "sessionId": "sales",
  "target": { "kind": "Sheet", "sheet": 0 },
  "method": "getInvalidCells",
  "args": []
}
```

`result` is `{cells, nextCursor}`. Each cell has `row`, `col`, `value`, `formula`, and `kind`. Pass `{ "limit": 100, "cursor": <nextCursor> }` as the argument for the next page while `nextCursor` is not `null`; the cursor is an opaque number from the previous page. The call is read-only and leaves the session as it was.

Data validation rules are workbook metadata. Excel applies them when a user edits the file, but `formulon_set_cells` and `formulon_set_range` do not reject values that violate a rule. After adding the list rule to column C, for example, this write succeeds even though `Archived` is not one of its choices:

```json
{
  "sessionId": "sales",
  "mutations": [{ "type": "text", "a1": "Sheet1!C3", "value": "Archived" }]
}
```

Run `getInvalidCells` after the write to find the violation. To check a proposed value before writing it, call `validateValue` on the sheet through `formulon_workbook_call` with the row, the column, and the value, here `Archived` at `C3` (row 2, column 2):

```json
{
  "sessionId": "sales",
  "target": { "kind": "Sheet", "sheet": 0 },
  "method": "validateValue",
  "args": [2, 2, "Archived"]
}
```

`result` is `{valid, ruleId, errorStyle}`: here `{"valid":false,"ruleId":"1","errorStyle":0}`, where `errorStyle` is the engine's ordinal (0 is `Stop`). The check does not write the value, and the first rule covering the cell decides when rules overlap.

## Saving {#saving}

Rules and styles live in the session until `formulon_save_session` writes them. Save to `.xlsx`:

```json
{
  "sessionId": "sales",
  "outputPath": "out/sales-rules.xlsx"
}
```

The `.xlsx` file carries the rules, their dxf styles, and the validations. An `.xlsb` save also writes the rules, their dxf styles, and the validations, including when `addDxf` ran on a workbook loaded from `.xlsb`. Loading an `.xlsb` decodes its differential formats, so converting it to `.xlsx` keeps the conditional-format styling.

A reopened file can number its dxfs differently, hold fewer rules where Excel merges them on open, and list them in another order; what they resolve to is unchanged. The save response carries `losses` when something was left out; read it either way.

The full field lists are in the [tool reference](/mcp/tools#rich-workbook-objects). Discovery and the low-level call contract are in [Advanced API](/mcp/advanced).
