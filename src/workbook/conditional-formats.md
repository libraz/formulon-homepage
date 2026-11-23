---
description: Store, evaluate, and save Excel conditional formatting rules, from value thresholds to color scales, data bars, and icon sets, and read back what matched.
---

# Conditional Formats

Formulon stores conditional-format rules on a worksheet, evaluates them on request, and saves them with the workbook. The engine does not paint cells.

<CellFeatureDemo feature="conditional-formats" />

`ws.evaluateCfRange()` tells the host which rules matched each cell and what to draw; the host combines that with the cell's own style.

## What you can do

- Highlight values above a threshold with a differential format and a `cellIs` rule: [Highlight values above a threshold](#highlight-values-above-a-threshold).
- Choose from the rule types and operators, including formulas and time periods: [Rule types and operators](#rule-types-and-operators).
- Set rule priority: [Priority](#priority).
- Evaluate a range to see which rules matched each cell: [Evaluate a range](#evaluate-a-range).
- Add color scales, data bars and icon sets: [Color scales, data bars, and icon sets](#color-scales-data-bars-and-icon-sets).
- Read back and remove rules: [Read back and remove rules](#read-back-and-remove-rules).
- Save the rules with the workbook and load them again: [Saving and loading](#saving-and-loading).

## Highlight values above a threshold

::: info Glossary: conditional-format rule
A rule applies to one or more ranges (its `ranges`) and has a type, a condition, and a priority. A style rule (a value comparison, a formula, a top-N or text test, and so on) points at a *differential format*: a partial style stored in the workbook's `dxf` table, such as a fill or a font colour, that is laid over the cell's style where the rule matches. A visual rule (color scale, data bar, icon set) carries its own colours and thresholds instead. Rules never change the cell's stored style.
:::

Register the fill with `wb.ooxml.addDxf()`, then add a `cellIs` rule on the sheet with `ws.addCfRule()` that points at it. The example marks values in `A1:A4` that are greater than 70.

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, ComparisonOperator, FillPattern } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[40], [75], [90], [60]])

// Light red fill. Set both colours: Excel paints a solid dxf fill with bgColor.
const dxfIndex = wb.ooxml.addDxf({
  fill: { pattern: FillPattern.Solid, foreground: '#FFC7CE', background: '#FFC7CE' },
})

ws.addCfRule({
  ranges: 'A1:A4',
  type: CfRuleType.CellIs,
  operator: ComparisonOperator.GreaterThan,
  formula1: '70',
  dxfIndex,
})

const hits = ws.evaluateCfRange('A1:A4')
for (const cell of hits) console.log(cell.row, cell.matches[0].dxfIndex)
// 1 0
// 2 0
```

```python run [Python]
from formulon import (CfCellIsRuleInput, ComparisonOperator, DxfInput, Fill, FillPattern,
                      Workbook)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A4"] = [[40], [75], [90], [60]]

    # Light red fill. Set both colours: Excel paints a solid dxf fill with bgColor.
    dxf_index = wb.ooxml.add_dxf(DxfInput(
        fill=Fill(pattern=FillPattern.SOLID, foreground="#FFC7CE", background="#FFC7CE"),
    ))

    ws.add_cf_rule(CfCellIsRuleInput(
        ranges="A1:A4",
        operator=ComparisonOperator.GREATER_THAN,
        formula1="70",
        dxf_index=dxf_index,
    ))

    for cell in ws.evaluate_cf_range("A1:A4"):
        print(cell.row, cell.matches[0].dxf_index)
# 1 0
# 2 0
```

:::

### Ranges and Python inputs

Native Node (`@libraz/formulon-native`) has the same methods as the WASM package. `ranges` takes an A1 string (`'A1:A4'`), a `CellRect`, or an array of either; `listCfRules()` reads them back as `CellRect`s.

Python has one input dataclass per rule type that carries only the fields its type uses:

- `CfExpressionRuleInput`
- `CfCellIsRuleInput`
- `CfColorScaleRuleInput`
- `CfDataBarRuleInput`
- `CfIconSetRuleInput`
- `CfTop10RuleInput`
- `CfAboveAverageRuleInput`
- `CfTextRuleInput`
- `CfTimePeriodRuleInput`
- `CfPlainRuleInput`

`ConditionalFormatInput` is their union; a field of another type is a `TypeError`.

`dxf_index` is `Optional`: a value that is not `None` is stored, and `None` leaves the field out. `ConditionalFormat.operator`, `rank`, `std_dev`, and `time_period` are `None` when the rule does not state them, so a rule read back can be passed to `add_cf_rule` unchanged.

A `cellIs` rule with no operator never matches, and a rule with no `dxfIndex` matches without a format to apply.

## Differential formats

| Member | Does |
| --- | --- |
| `wb.ooxml.addDxf()` / `wb.ooxml.add_dxf()` | Appends a record to the workbook's `dxf` table and returns its index, which is the rule's `dxfIndex` |
| `wb.ooxml.getDxf()` / `get_dxf()` | Reads a record back |
| `wb.ooxml.listDxfs()` / `list_dxfs()` | Lists the whole table |

A record holds any of `font`, `fill`, `border`, and `numberFormat` (Python: `font`, `fill`, `border`, `number_format`); a part left out does not change that aspect of the cell. Several rules can share one record.

Colours are `'#RRGGBB'` or `'#AARRGGBB'` strings, or `Color` objects (`{ kind, argb, theme, tint, indexed }`). A record read back carries `Color` objects whose `argb` is the number `0xAARRGGBB`.

| Part | Guidance |
| --- | --- |
| Fill | Use `FillPattern.Solid` and give `background` the colour as well as `foreground`: Excel draws a solid differential fill from its background colour |
| Font | Set only the fields to change, such as `bold: true` or `color: '#9C0006'`; a field left out or `null` is not stated by the record |

A differential font carries `<sz>` only when `size` is a number. A font without one leaves the cell's size unchanged, whereas a font with `size` saves it with the record, so then keep the default 11 or set it to the body font size.

## Rule types and operators

`type` is a `CfRuleType` member (Python `CfRuleType.CELL_IS`, an `IntEnum`). Each type reads only some of the input fields:

| `CfRuleType` | Rule | Fields |
| --- | --- | --- |
| `Expression` | Formula | `formula1` |
| `CellIs` | Cell value | `operator`, `formula1`, `formula2` for between |
| `ColorScale` | Color scale | `colorScale` |
| `DataBar` | Data bar | `dataBar` |
| `IconSet` | Icon set | `iconSet` |
| `Top10` | Top / bottom N | `rank`, `percent`, `bottom` |
| `AboveAverage` | Above / below average | `aboveAverage`, `equalAverage`, `stdDev` |
| `ContainsText`, `NotContainsText`, `BeginsWith`, `EndsWith` | Text tests | `text` |
| `ContainsBlanks`, `NotContainsBlanks`, `ContainsErrors`, `NotContainsErrors` | Blank and error tests | none |
| `TimePeriod` | Time period | `timePeriod` |
| `DuplicateValues`, `UniqueValues` | Duplicate and unique values | none |

The tables are ordinal objects, and `enumName(CfRuleType, 3)` returns `'DataBar'` (Python `enum_name(CfRuleType, 3)`, `'DATA_BAR'`); it returns `null` (`None`) when no member has the value. Reading a rule back gives the number, and the same call names it.

### Operators and comparison

The `cellIs` `operator` is a `ComparisonOperator`: `Between` (0), `NotBetween`, `Equal`, `NotEqual`, `LessThan`, `LessThanOrEqual`, `GreaterThan`, `GreaterThanOrEqual` (7). Validation and custom AutoFilter conditions use the same table. A between rule accepts its bounds in either order.

A `cellIs` rule compares with worksheet semantics: a blank cell is `0` against a number and `""` against text, and values order as numbers, then text, then booleans. Error cells match a does-not-contain text rule and do not match a no-blanks rule.

### Time periods

`timePeriod` is a `DatePeriod`: `Today` (0), `Yesterday`, `Tomorrow`, `Last7Days`, `ThisMonth`, `LastMonth`, `NextMonth`, `ThisWeek`, `LastWeek`, `NextWeek` (9).

### Formulas

`formula1` / `formula2` are accepted with or without a leading `=` (`'$B1>100'` and `'=$B1>100'` are the same input). A rule's `formula1`, `formula2` and formula-typed thresholds read back with the leading `=`. A formula that starts with `==` is rejected.

An expression is written for the top-left cell of the bounding box of all the rule's ranges and shifts for the others, so `formula1: '$B1>100'` over `A1:C10` tests column B of each row.

<SheetFigure figure="cf-relative-formula" />

| Condition | Result |
| --- | --- |
| A formula, or a formula-typed threshold, that does not parse | Rejected with a parser status (1000–1014) and a `parseError` |
| An empty string for a rule's id, formula or threshold value | `StatusCode.InvalidArgument`; omit it to generate the id or fill a text rule's formula |

#### Text, blank, error and time-period rules

A text rule (contains, does not contain, begins with, ends with) formats the cells its stored formula selects, as Excel does, and an error cell matches only a does-not-contain rule.

A rule added through the API stores the formula Excel writes for its text, such as `NOT(ISERROR(SEARCH("abc",A1)))`, so a contains rule with an empty `text` matches every cell that is not an error. The `text` itself is the operand the rule shows: it is kept and read back as stored, and an empty `text` stays distinct from an omitted one.

Text, blanks, errors, and time-period rules added without a formula get the formula Excel stores for them, anchored at the same cell, and `formula1` reads it back.

A contains rule matches like `SEARCH`, wildcards included, and begins-with and ends-with rules compare under the active profile's [collation](/compatibility/text-collation).

To check what a predicate returns at one cell without adding a rule, use `ws.evaluateCfFormula()` (see [Ad-hoc formula evaluation](/workbook/operations#ad-hoc-formula-evaluation)).

### Priority

`priority` orders rules across the sheet: a lower number is evaluated first. When it is omitted or not positive, the new rule goes after every existing rule. With `stopIfTrue`, a match stops evaluation of lower-priority rules for that cell.

`ws.setCfRulePriority(cfRule, priority)` / `set_cf_rule_priority(cf_rule, priority)` gives an existing rule that priority. Every other rule whose priority number is the same or higher, including rules a loaded file keeps outside the model, has its number raised by one; rules that tie shift together.

| Priority passed | Result |
| --- | --- |
| Above the current maximum | Shifts nothing |
| Below 1 | Fails with `StatusCode.InvalidArgument` |

After `addCfRule`, `setCfRulePriority(id, 1)` puts the new rule first. The order of `listCfRules()` does not change.

## Evaluate a range

`ws.evaluateCfRange(range, { today, timePeriodRules })` / `ws.evaluate_cf_range(range, *, today=None, time_period_rules=True)` evaluates every rule on the sheet against the inclusive `CellRect`. It does not change the workbook.

The options are a `CfRangeEvaluationOptions` object (in Python both are keyword-only). With `timePeriodRules: false` (`time_period_rules=False`) no date is used and no `TimePeriod` rule matches; combining that with `today` is `InvalidArgument`.

The result is a list of `{ row, col, matches }` that holds only cells that matched at least one rule, each with its matches in priority order:

| `kind` (`CfMatchKind`) | Match | Fields to read |
| --- | --- | --- |
| `DifferentialFormat` | Differential format | `dxfIndex` (`null` when the rule applies no format) |
| `ColorScale` | Color scale | `color` |
| `DataBar` | Data bar | `bar`: `lengthPct`, `axisPositionPct`, `isNegative`, `fill`, `border` (`null` when the bar draws none), `gradient`, `direction` |
| `IconSet` | Icon set | `icon`: `iconSet`, `iconIndex` |

A match is one of four shapes told apart by `kind`, and each carries only the fields of its kind, so `if (m.kind === CfMatchKind.DataBar) m.bar` narrows in TypeScript. Every shape also has `priority`. Colours in a match are `Color` objects whose `argb` is `0xAARRGGBB`.

Python's `CfMatch` has `kind`, `priority` and the members `dxf_index`, `color`, `bar` and `icon`, the ones the kind does not use being `None`, with the snake-case field names and the `CfMatchKind` `IntEnum`.

### The `today` option

`today` is the date that time-period rules compare against: a `CivilTime` or a `Date` (Python `date` or `datetime`), read as local wall-clock fields. Left out, it is the pinned clock when the workbook has one (`wb.setPinnedNow()`), else the local date.

To pass the current local date:

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, DatePeriod, FillPattern } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const dxfIndex = wb.ooxml.addDxf({
  fill: { pattern: FillPattern.Solid, foreground: '#FFC7CE', background: '#FFC7CE' },
})
ws.addCfRule({
  ranges: 'A1:J100',
  type: CfRuleType.TimePeriod,
  timePeriod: DatePeriod.Today,
  dxfIndex,
})

ws.setFormula('A1', '=TODAY()')
const hits = ws.evaluateCfRange('A1:J100', { today: new Date() })
console.log(hits.length) // 1
```

```python run [Python]
from datetime import date

from formulon import CfTimePeriodRuleInput, DatePeriod, DxfInput, Fill, FillPattern, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    dxf_index = wb.ooxml.add_dxf(DxfInput(
        fill=Fill(pattern=FillPattern.SOLID, foreground="#FFC7CE", background="#FFC7CE"),
    ))
    ws.add_cf_rule(CfTimePeriodRuleInput(
        ranges="A1:J100", time_period=DatePeriod.TODAY, dxf_index=dxf_index,
    ))

    ws["A1"] = "=TODAY()"
    hits = ws.evaluate_cf_range("A1:J100", today=date.today())
    print(len(hits))  # 1
```

:::

### Drawing the result

`ws.ooxml.getEffectiveStyle()` does not include conditional formatting. A host that renders cells applies the matched differential format over the effective style itself.

Edit a value in the grid to see which cells `evaluateCfRange()` reports and which rules match each one.

<ConditionalFormatDemo />

## Color scales, data bars, and icon sets

Visual rules position a cell between thresholds. Each threshold is a value object:

| Field | Holds |
| --- | --- |
| `type` | A `CfValueObjectType`: `Number`, `Percent`, `Percentile`, `Min`, `Max`, `Formula`, `AutoMin`, `AutoMax` |
| `value` | A string where the type needs one (`null` on a read for a type that has none) |
| `gte` | The comparison flag |

The threshold a read returns passes back to a rule input as is. Colours are `'#RRGGBB'` strings or `Color` objects.

::: code-group

```js run [JavaScript]
import createFormulon, {
  CfMatchKind, CfRuleType, CfValueObjectType, IconSetName,
} from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[10], [40], [70], [100]])
const ranges = 'A1:A4'
const min = { type: CfValueObjectType.Min }
const max = { type: CfValueObjectType.Max }

ws.addCfRule({
  ranges, type: CfRuleType.ColorScale,
  colorScale: { thresholds: [min, max], colors: ['#F8696B', '#63BE7B'] },
})
ws.addCfRule({
  ranges, type: CfRuleType.DataBar,
  dataBar: { min, max, fill: '#638EC6' },
})
ws.addCfRule({
  ranges, type: CfRuleType.IconSet,
  iconSet: {
    name: IconSetName.ThreeArrows,
    thresholds: [{ type: CfValueObjectType.Percent, value: '33' }, { type: CfValueObjectType.Percent, value: '67' }],
  },
})

for (const cell of ws.evaluateCfRange(ranges)) {
  const parts = cell.matches.map((m) => {
    if (m.kind === CfMatchKind.ColorScale) {
      const { argb } = m.color
      return `rgb(${(argb >>> 16) & 255},${(argb >>> 8) & 255},${argb & 255})`
    }
    if (m.kind === CfMatchKind.DataBar) return `bar ${m.bar.lengthPct.toFixed(1)}%`
    return `icon ${m.icon.iconIndex}`
  })
  console.log(cell.row, parts.join(' | '))
}
// 0 rgb(248,105,107) | bar 10.0% | icon 0
// 1 rgb(198,133,112) | bar 36.7% | icon 1
// 2 rgb(149,162,118) | bar 63.3% | icon 1
// 3 rgb(99,190,123) | bar 90.0% | icon 2
```

```python run [Python]
from formulon import (CfColorScaleInput, CfColorScaleRuleInput, CfDataBarInput, CfDataBarRuleInput,
                      CfIconSetInput, CfIconSetRuleInput, CfMatchKind, CfValueObject, CfValueObjectType,
                      IconSetName, Workbook)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A4"] = [[10], [40], [70], [100]]
    ranges = "A1:A4"
    low, high = CfValueObject(CfValueObjectType.MIN), CfValueObject(CfValueObjectType.MAX)

    ws.add_cf_rule(CfColorScaleRuleInput(
        ranges=ranges,
        color_scale=CfColorScaleInput([low, high], ["#F8696B", "#63BE7B"]),
    ))
    ws.add_cf_rule(CfDataBarRuleInput(
        ranges=ranges,
        data_bar=CfDataBarInput(min=low, max=high, fill="#638EC6"),
    ))
    ws.add_cf_rule(CfIconSetRuleInput(
        ranges=ranges,
        icon_set=CfIconSetInput(IconSetName.THREE_ARROWS, [CfValueObject(CfValueObjectType.PERCENT, "33"), CfValueObject(CfValueObjectType.PERCENT, "67")]),
    ))

    for cell in ws.evaluate_cf_range(ranges):
        color, bar, icon = (m for m in cell.matches if m.kind != CfMatchKind.DIFFERENTIAL_FORMAT)
        r, g, b = (color.color.argb >> 16) & 255, (color.color.argb >> 8) & 255, color.color.argb & 255
        print(cell.row, (r, g, b), round(bar.bar.length_pct, 1), icon.icon.icon_index)
# 0 (248, 105, 107) 10.0 0
# 1 (198, 133, 112) 36.7 1
# 2 (149, 162, 118) 63.3 1
# 3 (99, 190, 123) 90.0 2
```

:::

### Color scales

A **color scale** takes two or three thresholds and the same number of colours. The match reports the interpolated `color`.

### Data bars

A **data bar** takes `min`, `max`, and `fill`, plus `showValue` and `minLengthPct` / `maxLengthPct` (defaults 10 and 90). It also carries the `x14` extension settings:

| Key | Meaning |
| --- | --- |
| `gradient` | Gradient fill |
| `axisPosition` | A `CfDataBarAxisPosition`: `Automatic`, `Middle`, `None` |
| `negativeFill` | Fill for negative values |
| `border`, `negativeBorder` | Borders |
| `axisColor` | The axis colour |
| `direction` | A `CfDataBarDirection`: `Context` follows the sheet's reading direction, `LeftToRight`, `RightToLeft` |

Omitted values use the model defaults: gradient fill, automatic axis, the positive fill for negative values, no border, and a black axis.

The match gives the bar's length and axis position as percentages of the cell width, stated from the left edge; `isNegative` marks a negative value. The host mirrors the bar for a `RightToLeft` rule, and for a `Context` rule on a right-to-left sheet.

### Icon sets

An **icon set** takes `name`, an `IconSetName`, and exactly N−1 `thresholds` between the buckets of an N-icon set; `ThreeArrows` takes two. Adding a rule with any other count is rejected with `StatusCode.InvalidArgument`, and evaluation ignores thresholds past N−1 in a loaded rule.

The members are `ThreeArrows`, `ThreeArrowsGray`, `ThreeFlags`, `ThreeTrafficLights1`, `ThreeTrafficLights2`, `ThreeSigns`, `ThreeSymbols`, `ThreeSymbols2`, `FourArrows`, `FourArrowsGray`, `FourRedToBlack`, `FourRating`, `FourTrafficLights`, `FiveArrows`, `FiveArrowsGray`, `FiveRating` and `FiveQuarters`; the leading word is the level count.

`floor` is the lower bound of the lowest bucket and defaults to `percent 0`; a value below it gets no icon and no match. `iconIndex` counts from `0` for the lowest bucket, and `reverse` flips it. The `percent` flag is kept for round-trip only; each threshold's own `type` decides how it is read.

#### Custom icons

A set can draw its own icons instead of the ones its `name` implies. Give `icons`, one entry per level (the set's icon count), each naming the set the icon comes from as an `IconSetName` and its zero-based `iconIndex` within that set: `{ iconSet: IconSetName.ThreeTriangles, iconIndex: 0 }` in JavaScript, `CfIcon(IconSetName.THREE_TRIANGLES, 0)` in Python.

A custom level also takes `ThreeStars` (17), `ThreeTriangles` (18), `FiveBoxes` (19) and `NoIcons` (20, a level that draws nothing); a rule's own `name` rejects those four with `StatusCode.InvalidArgument`.

Omit `icons` for the set's own icons. Evaluation still buckets against `name`, so `iconIndex` selects the level and the host looks up that level's entry. Custom icons are saved in the rule's `x14` extension, and a rule Excel stores only there loads as one rule.

## Read back and remove rules

| Member | Does |
| --- | --- |
| `ws.listCfRules()` / `list_cf_rules()` | Returns every rule on the sheet in one flattened list |
| `ws.addCfRule()` | Returns the new rule's `id` string |
| `ws.removeCfRule(cfRule)` | Removes one rule |
| `ws.clearCfRules()` | Removes all of them |
| `ws.getCfRule(cfRule)` | Reads one rule |
| `ws.updateCfRule(cfRule, patch)` | Changes the keys `patch` names |

`cfRule` is the rule's position in the list or its `id` (`ws.removeCfRule(rules[0].id)`).

| Condition | Result |
| --- | --- |
| An unknown id in `removeCfRule`, `updateCfRule` or `setCfRulePriority` | Throws `StatusCode.NotFound` |
| An unknown id in `getCfRule` | Returns `null` (Python `None`) |
| A position past the end | Throws `StatusCode.IndexOutOfRange` |
| An `id` the sheet already uses | Throws `StatusCode.AlreadyExists` |

A loaded file can hold rules that share one id. The id then names the first of them, and a later one is reached by its position.

Adding or removing a rule renumbers the list, so read it again before using an index; an id does not move.

An `id` must be a GUID in braces (`'{12345678-1234-1234-1234-123456789ABC}'`), stored upper case; omitted, the engine generates one. A rule read back is re-added to the same sheet with its `id` cleared.

A rule read back can be passed to `addCfRule()` / `add_cf_rule()` unchanged, visual payloads included. A `formula1` or `formula2` is accepted with or without a leading `=`, so a round trip never doubles it. Python returns a `ConditionalFormat` record, which carries the same fields as `ConditionalFormatInput`.

## Saving and loading

### What is saved

Rules are saved in both `.xlsx` and `.xlsb`, with the differential formats they use, data-bar `x14` settings, icon-set floors and custom icons, and the theme or indexed colours of a loaded rule. A rule edited after load is written from the model.

When several data bars of a loaded file share one `x14` id, each takes the settings of the last payload with that id, as Excel shows them, and a save gives each its own id.

A formula threshold is written to `.xlsb` too; an `.xlsb` save of a threshold whose formula names a defined name of another workbook fails with `StatusCode.InvalidArgument` and writes nothing. Inserting or deleting rows and columns moves rule ranges and formulas.

### Merging rules on open

Opening `.xlsx` or `.xlsb` merges rules as Excel does on open. Two rules combine into one when all of these hold:

- they match in type, operator, stop-if-true, formula (compared relative to each rule's range) and differential-format content;
- their ranges together form one rectangle, or cover the same cells;
- no rule with a priority between theirs overlaps the range of the later one.

The merged rule keeps the lower priority number and takes the combined range, and merging repeats until no pair is left.

Only formula-based rules merge: expression, cell value, text, blank and error rules, and date periods. Top/bottom, above-average, duplicate and unique values, colour scales, data bars and icon sets never merge.

A loaded workbook can therefore list fewer rules than the file holds, matching what Excel shows; evaluation results do not change. Rules added through the API are kept as added in the workbook, and a save writes them merged by the same rules, as the blocks Excel keeps after opening the file. A sheet whose conditional formats Formulon keeps only verbatim is not merged.

### Range pieces on open

Opening a file also rewrites the ranges of formula-based blocks, on every sheet and whether or not any rules merged.

When every rule of a block is a formula-based rule of the kinds above, Excel's open is followed: two of its range pieces that tile one rectangle are joined, repeatedly, the joined piece keeping the earlier piece's place, and the pieces are then ordered by top row. A block stored as `A3:B3 A1:B2` reads as `A1:B3`.

Formulon leaves the pieces of every other block as stored:

- blocks holding colour scales, data bars, icon sets, top/bottom, above-average or duplicate and unique rules
- pivot-scoped blocks
- blocks carrying extension content

One of these is reordered without joining: in a block holding a single data bar or colour scale rule, when the first piece is one cell, the first two pieces trade places on every load, as in Excel. A block stored as `B2 B3` reads as `B3 B2`, so saving and opening it again alternates between the two orders; `D4:E4 B2 D5:E5` keeps its order.

### Layout on save

A save writes the rules in Excel's layout. Rules with the same ranges share one `<conditionalFormatting>` block, in priority order, and blocks are ordered by their first area: left column, then top row, right column and bottom row.

Each rule gets a differential format record of its own in the file, even when rules share one in the workbook. A workbook saved and reloaded can therefore list its rules in a different order, with different `dxfIndex` values, as the example below shows.

::: code-group

```js run [JavaScript]
import createFormulon, { CfRuleType, DatePeriod, FillPattern } from '@libraz/formulon'

const formulon = await createFormulon()
let bytes
{
  using wb = formulon.Workbook.createDefault()
  const ws = wb.sheet(0)
  const dxfIndex = wb.ooxml.addDxf({
    fill: { pattern: FillPattern.Solid, foreground: '#C6EFCE', background: '#C6EFCE' },
  })
  ws.addCfRule({ ranges: 'A1:A10', type: CfRuleType.TimePeriod, timePeriod: DatePeriod.Today, dxfIndex })
  ws.addCfRule({ ranges: 'A1:A10', type: CfRuleType.DuplicateValues, dxfIndex })
  bytes = wb.save()
}

using loaded = formulon.Workbook.load(bytes)
const lws = loaded.sheet(0)
const rules = lws.listCfRules()
console.log(rules.map((r) => `${formulon.enumName(CfRuleType, r.type)}:${r.priority}:${r.dxfIndex}`)) // [ 'TimePeriod:1:1', 'DuplicateValues:2:0' ]
console.log(loaded.ooxml.getDxf(rules[0].dxfIndex).fill.background.argb.toString(16)) // ffc6efce

lws.removeCfRule(0)
console.log(lws.listCfRules().map((r) => formulon.enumName(CfRuleType, r.type))) // [ 'DuplicateValues' ]
lws.clearCfRules()
```

```python run [Python]
from formulon import (CfPlainRuleInput, CfRuleType, CfTimePeriodRuleInput, DatePeriod, DxfInput, Fill,
                      FillPattern, Workbook, enum_name)

with Workbook.create_default() as wb:
    ws = wb[0]
    dxf_index = wb.ooxml.add_dxf(DxfInput(
        fill=Fill(pattern=FillPattern.SOLID, foreground="#C6EFCE", background="#C6EFCE"),
    ))
    ws.add_cf_rule(CfTimePeriodRuleInput(ranges="A1:A10", time_period=DatePeriod.TODAY, dxf_index=dxf_index))
    ws.add_cf_rule(CfPlainRuleInput(ranges="A1:A10", type=CfRuleType.DUPLICATE_VALUES, dxf_index=dxf_index))
    data = wb.save()

with Workbook.load(data) as loaded:
    lws = loaded[0]
    rules = lws.list_cf_rules()
    print([(enum_name(CfRuleType, r.type), r.priority, r.dxf_index) for r in rules])  # [('TIME_PERIOD', 1, 1), ('DUPLICATE_VALUES', 2, 0)]
    print(hex(loaded.ooxml.get_dxf(rules[0].dxf_index).fill.background.argb))  # 0xffc6efce

    lws.remove_cf_rule(0)
    print([enum_name(CfRuleType, r.type) for r in lws.list_cf_rules()])  # ['DUPLICATE_VALUES']
    lws.clear_cf_rules()
```

:::

See [File formats](/workbook/file-formats) for what each container keeps.

## Read next

- [Styles and workbook settings](/workbook/styles) — named styles and range styles.
- [Presentation and geometry](/workbook/presentation) — effective styles and display text.
- [Filters and validation](/workbook/filters-validation) — the data-validation rule model.
