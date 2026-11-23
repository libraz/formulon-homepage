---
description: セルに入力規則（ドロップダウンリスト、整数、カスタム数式）を設定し、値を規則と照合して無効なセルを探し、AutoFilter で行を絞り込む手順です。
---

# 入力を検証して行を絞り込む

セルに入力できる値を制限し、保存する前に値をその規則と照合し、Excel の AutoFilter と同じ方法で表の行を絞り込むときの手順です。全オプションは [フィルターと入力規則](/ja/workbook/filters-validation) に、呼び出しは WASM API の [入力規則](/ja/api/wasm#validation) と [AutoFilter](/ja/api/wasm#filters)、および [Python API](/ja/api/python#validation) にあります。

## ドロップダウンリストを用意する

`List` の規則は `formula1` から項目を取ります。`$E$1:$E$3` のような範囲参照か、`"Low,Mid,High"` のように引用符で囲んだカンマ区切りの一覧を指定します。`addValidation` は規則の id を返します。`showInCellDropdown` を `false` にしない限り、Excel はリストの規則にセル内のドロップダウンを表示します。

::: code-group

```js run [JavaScript]
import createFormulon, { ValidationType } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('E1', [['Red'], ['Green'], ['Blue']])

  const colours = ws.addValidation({ ranges: 'A2:A100', type: ValidationType.List, formula1: '$E$1:$E$3' })
  ws.addValidation({ ranges: 'B2:B100', type: ValidationType.List, formula1: '"Low,Mid,High"' })

  console.log(ws.getValidation(colours).formula1) // =$E$1:$E$3
  console.log(ws.validateValue('A2', 'Green').valid) // true
  console.log(ws.validateValue('A2', 'Pink').valid) // false
  console.log(ws.validateValue('B2', 'Mid').valid) // true
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import DataValidationInput, ValidationType, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("E1", [["Red"], ["Green"], ["Blue"]])

    colours = ws.add_validation(DataValidationInput(ranges="A2:A100", type=ValidationType.LIST, formula1="$E$1:$E$3"))
    ws.add_validation(DataValidationInput(ranges="B2:B100", type=ValidationType.LIST, formula1='"Low,Mid,High"'))

    print(ws.get_validation(colours).formula1)  # =$E$1:$E$3
    print(ws.validate_value("A2", "Green").valid)  # True
    print(ws.validate_value("A2", "Pink").valid)  # False
    print(ws.validate_value("B2", "Mid").valid)  # True
```

:::

インラインの一覧の項目は、大文字・小文字も含めて表示文字列と完全に一致する必要があります。そのため `mid` は `"Low,Mid,High"` に対して無効です。

## 範囲内の整数だけを許可する

`Whole`、`Decimal`、`Date`、`Time`、`TextLength` の規則は、値を `operator`（`ComparisonOperator`）と 1 つまたは 2 つの境界値で比較します。`Between` と `NotBetween` は `formula1` と `formula2` の両方を取ります。`errorTitle` と `errorMessage` は不正な入力に対して Excel が表示する警告で、`errorStyle` はその警告で入力を止めるか、注意だけにするかを選びます。

::: code-group

```js run [JavaScript]
import createFormulon, { ComparisonOperator, ValidationType } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.addValidation({
    ranges: 'B2:B100',
    type: ValidationType.Whole,
    operator: ComparisonOperator.Between,
    formula1: '1',
    formula2: '100',
    errorTitle: 'Quantity',
    errorMessage: 'Enter a whole number from 1 to 100.',
  })

  console.log(ws.validateValue('B2', 50).valid) // true
  console.log(ws.validateValue('B2', 2.5).valid) // false
  console.log(ws.validateValue('B2', 500).valid) // false
  console.log(ws.validateValue('B2', 'ten').valid) // false
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import ComparisonOperator, DataValidationInput, ValidationType, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.add_validation(DataValidationInput(
        ranges="B2:B100",
        type=ValidationType.WHOLE,
        operator=ComparisonOperator.BETWEEN,
        formula1="1",
        formula2="100",
        error_title="Quantity",
        error_message="Enter a whole number from 1 to 100.",
    ))

    print(ws.validate_value("B2", 50).valid)  # True
    print(ws.validate_value("B2", 2.5).valid)  # False
    print(ws.validate_value("B2", 500).valid)  # False
    print(ws.validate_value("B2", "ten").valid)  # False
```

:::

## 数式で値を検証する

`Custom` の規則は、数式が真のときに通ります。数式は範囲の左上のセルを基準に書き、相対参照はほかのセルに合わせてずれます。そのため `C2:C100` に `C2<=B2*10` を設定すると、各行の C 列を同じ行の B 列と比べます。

<SheetFigure figure="validation-relative" />

::: code-group

```js run [JavaScript]
import createFormulon, { ValidationType } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('B2', [[3], [8]])
  ws.addValidation({ ranges: 'C2:C100', type: ValidationType.Custom, formula1: 'C2<=B2*10' })

  console.log(ws.validateValue('C2', 30).valid) // true
  console.log(ws.validateValue('C2', 31).valid) // false
  console.log(ws.validateValue('C3', 31).valid) // true
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import DataValidationInput, ValidationType, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("B2", [[3], [8]])
    ws.add_validation(DataValidationInput(ranges="C2:C100", type=ValidationType.CUSTOM, formula1="C2<=B2*10"))

    print(ws.validate_value("C2", 30).valid)  # True
    print(ws.validate_value("C2", 31).valid)  # False
    print(ws.validate_value("C3", 31).valid)  # True
```

:::

## 保存する前に値を確認する

`validateValue(cell, value)` は、そのセルに適用される規則で値を検証します。値は書き込みません。結果には `valid`、判定した規則の `ruleId`、その規則の `errorStyle` が入ります。規則のないセルでは、値は有効で規則の id は `null` です。ここでは文字列は `=` で始まっていても常に文字列として扱います。セルへの書き込みでは検証は行われません。貼り付けやマクロで値が入ったときの Excel と同じく、`setValue` はどんな値も保存します。

::: code-group

```js run [JavaScript]
import createFormulon, { ComparisonOperator, ValidationErrorStyle, ValidationType } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  const rule = ws.addValidation({
    ranges: 'B2:B100',
    type: ValidationType.Whole,
    operator: ComparisonOperator.GreaterThan,
    formula1: '0',
    errorStyle: ValidationErrorStyle.Warning,
  })

  const outcome = ws.validateValue('B2', -5)
  console.log(outcome.valid, outcome.ruleId === rule) // false true
  console.log(outcome.errorStyle === ValidationErrorStyle.Warning) // true
  console.log(JSON.stringify(ws.validateValue('Z1', -5))) // {"valid":true,"ruleId":null,"errorStyle":null}
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import ComparisonOperator, DataValidationInput, ValidationErrorStyle, ValidationType, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    rule = ws.add_validation(DataValidationInput(
        ranges="B2:B100",
        type=ValidationType.WHOLE,
        operator=ComparisonOperator.GREATER_THAN,
        formula1="0",
        error_style=ValidationErrorStyle.WARNING,
    ))

    outcome = ws.validate_value("B2", -5)
    print(outcome.valid, outcome.rule_id == rule)  # False True
    print(outcome.error_style == ValidationErrorStyle.WARNING)  # True
    print(ws.validate_value("Z1", -5))  # ValidationOutcome(valid=True, rule_id=None, error_style=None)
```

:::

0 以上 100 以下を許す規則に対して数値を検証し、続けて直接書き込んで、規則外の値でも保存されることを確認できます。

<ValidationDemo />

## 規則に違反しているセルを探す

`getInvalidCells()` は、値が入っていて、適用される規則を満たさないセルを、行優先の順で返します。Excel の「無効データのマーク」にあたります。結果は 1 ページずつ返るので、`nextCursor` を渡して次のページを読み、`null` になるまで繰り返します。

::: code-group

```js run [JavaScript]
import createFormulon, { ComparisonOperator, ValidationType } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.addValidation({ ranges: 'A2:A100', type: ValidationType.List, formula1: '"Red,Green,Blue"' })
  ws.addValidation({
    ranges: 'B2:B100',
    type: ValidationType.Whole,
    operator: ComparisonOperator.Between,
    formula1: '1',
    formula2: '100',
  })
  ws.setValues('A2', [['Red', 10], ['Pink', 20], ['Blue', 500]])

  const page = ws.getInvalidCells()
  console.log(page.cells.map((c) => `${c.row},${c.col}=${c.value}`).join(' ')) // 2,0=Pink 3,1=500
  console.log(page.nextCursor) // null
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import ComparisonOperator, DataValidationInput, ValidationType, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.add_validation(DataValidationInput(ranges="A2:A100", type=ValidationType.LIST, formula1='"Red,Green,Blue"'))
    ws.add_validation(DataValidationInput(
        ranges="B2:B100",
        type=ValidationType.WHOLE,
        operator=ComparisonOperator.BETWEEN,
        formula1="1",
        formula2="100",
    ))
    ws.set_values("A2", [["Red", 10], ["Pink", 20], ["Blue", 500]])

    page = ws.get_invalid_cells()
    print(" ".join(f"{c.row},{c.col}={c.value}" for c in page.cells))  # 2,0=Pink 3,1=500.0
    print(page.next_cursor)  # None
```

:::

`listValidations()`、`updateValidation(id, patch)`、`removeValidation(id)` で規則の読み出し、変更、削除ができます。

## AutoFilter で行を絞り込む

`setAutoFilter` は、先頭行を見出しとする範囲に AutoFilter を設定します。`columns` の各要素が 1 列を絞り込みます。列は範囲の先頭列からの `columnOffset` で指定し、`kind`（`FilterKind`）で条件の種類を選びます。`Values` は指定した値を残し、`Custom` は 1 つまたは 2 つの比較を適用し、`Top10` は上位または下位の項目を残します。`Dynamic`、`Color`、`Icon` は Excel のそのほかのフィルターにあたります。エンジンは選んだ `kind` のフィールドだけを読むので、`kind` は対応するフィールドと一緒に指定してください。

`evaluateAutoFilter()` は、シートを変更せずに、条件に合うデータ行を返します。`applyAutoFilter()` は条件に合わない行を非表示にし、残りを表示します。

::: code-group

```js run [JavaScript]
import createFormulon, { ComparisonOperator, FilterKind } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Item', 'Qty'], ['Bolts', 40], ['Nuts', 75], ['Washers', 5], ['Pins', 120]])

  ws.setAutoFilter({
    range: 'A1:B5',
    columns: [{
      columnOffset: 1,
      kind: FilterKind.Custom,
      conditions: [{ operator: ComparisonOperator.GreaterThan, value: '50' }],
    }],
  })
  const result = ws.evaluateAutoFilter()
  console.log(result.firstRow, JSON.stringify(result.match)) // 1 [false,true,false,true]

  ws.applyAutoFilter()
  console.log(ws.listRowOverrides().filter((r) => r.hidden).map((r) => r.row).join()) // 1,3

  ws.setAutoFilter({ range: 'A1:B5', columns: [{ columnOffset: 0, kind: FilterKind.Values, values: ['Bolts', 'Pins'] }] })
  console.log(JSON.stringify(ws.evaluateAutoFilter().match)) // [true,false,false,true]
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import (
    AutoFilterColumn,
    AutoFilterCondition,
    AutoFilterInput,
    ComparisonOperator,
    FilterKind,
    Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["Item", "Qty"], ["Bolts", 40], ["Nuts", 75], ["Washers", 5], ["Pins", 120]])

    ws.set_auto_filter(AutoFilterInput(
        range="A1:B5",
        columns=[AutoFilterColumn(
            column_offset=1,
            kind=FilterKind.CUSTOM,
            conditions=[AutoFilterCondition(ComparisonOperator.GREATER_THAN, "50")],
        )],
    ))
    result = ws.evaluate_auto_filter()
    print(result.first_row, result.match)  # 1 [False, True, False, True]

    ws.apply_auto_filter()
    print([r.row for r in ws.list_row_overrides() if r.hidden])  # [1, 3]

    ws.set_auto_filter(AutoFilterInput(
        range="A1:B5",
        columns=[AutoFilterColumn(column_offset=0, kind=FilterKind.VALUES, values=["Bolts", "Pins"])],
    ))
    print(ws.evaluate_auto_filter().match)  # [True, False, False, True]
```

:::

`setAutoFilter` はフィルター全体を置き換え、`applyAutoFilter()` を実行するまで行の表示状態は変えません。`clearAutoFilterCriteria()` は条件を削除してすべての行を表示し、AutoFilter 自体は残します。`setAutoFilter(null)` は AutoFilter を削除します。テーブルの AutoFilter は、その `Table` ハンドルから設定します。
