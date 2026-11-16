---
description: '数式の入力、値と数式と表示文字列の読み分け、計算モードと recalc、構文エラーの報告、書き込まずに評価する方法、時計の固定を扱います。'
---

# 数式と再計算

プログラムからワークブックに数式を書き込んで結果を読むとき、またはワークブックがいつ計算するかを制御したいときに使います。

## 数式を入力する

`setFormula(cell, text)`（Python は `set_formula`）で数式を保存します。`setValue`、`setValues`、Python の `ws[...] =` に `=` で始まる文字列を渡しても、同じ経路で入力されます。`setFormula` では先頭の `=` を省略できます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[2], [3]])
  ws.setFormula('B1', '=SUM(A1:A2)')
  ws.setValue('B2', '=A1*A2')
  ws.setValues('B3', [['=B1+B2']])

  console.log(ws.getValue('B1'), ws.getValue('B2'), ws.getValue('B3')) // 5 6 11
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A2"] = [[2], [3]]
    ws.set_formula("B1", "=SUM(A1:A2)")
    ws["B2"] = "=A1*A2"
    ws.set_values("B3", [["=B1+B2"]])

    print(ws["B1"], ws["B2"], ws["B3"])  # 5.0 6.0 11.0
```

:::

数式の文字列は、ワークブックのプロファイルにかかわらず en-US の関数名と `,` の引数区切りで書きます。ユーザーのロケールとの相互変換は [数式の言語](/ja/workbook/language) で扱っています。

## 値、数式、表示文字列を読む

数式セルからは 3 種類の情報を読めます。`getValue` は計算結果を、`getFormula` は先頭の `=` を含む保存済みの数式を返します。数式のないセルでは `null` です。`getDisplayText(cell).text` はセルの表示形式で表示したときの文字列を返します。`getFormulaR1C1` はセルを基準にした R1C1 形式の数式を返します。保存される数式は解析結果から書き直されるので、`1.50` のようなリテラルは `1.5` として読み戻されます。入力した数式は Excel と同じ表記になり、`=sum(a1)` は `=SUM(A1)` として読み戻されます（[数式の文字列](/ja/workbook/language#sheet-name-quoting-and-formula-text)）。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValue('A1', 1234.5)
  ws.setFormula('B1', '=A1*1.50')
  ws.updateCellFormat('B1', { numberFormat: '#,##0.00' })

  console.log(ws.getValue('B1')) // 1851.75
  console.log(ws.getFormula('B1')) // =A1*1.5
  console.log(ws.getFormulaR1C1('B1')) // =RC[-1]*1.5
  console.log(ws.getDisplayText('B1').text) // 1,851.75
  console.log(ws.getFormula('A1')) // null
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 1234.5
    ws.set_formula("B1", "=A1*1.50")
    ws.update_cell_format("B1", number_format="#,##0.00")

    print(ws["B1"])  # 1851.75
    print(ws.get_formula("B1"))  # =A1*1.5
    print(ws.get_formula_r1c1("B1"))  # =RC[-1]*1.5
    print(ws.get_display_text("B1").text)  # 1,851.75
    print(ws.get_formula("A1"))  # None
```

:::

## ワークブックが計算するタイミングを選ぶ

既定の `CalcMode.Auto` では、読み取りと `save` の前に再計算待ちのセルが計算されます。`CalcMode.Manual` では `recalc()` を呼ぶまで何も計算されません。読み取りは前回の計算結果を返し、一度も計算されていない数式では `null` を返します。`hasDirtyCells()`（Python は `has_dirty_cells()`）で、再計算待ちのセルが残っているかどうかを確認できます。

::: code-group

```js run [JavaScript]
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValue('A1', 2)
  ws.setFormula('B1', '=A1*10')
  console.log(ws.getValue('B1')) // 20

  wb.setCalcMode(CalcMode.Manual)
  ws.setValue('A1', 5)
  ws.setFormula('C1', '=A1+1')
  console.log(ws.getValue('B1'), ws.getValue('C1'), wb.hasDirtyCells()) // 20 null true

  wb.recalc()
  console.log(ws.getValue('B1'), ws.getValue('C1'), wb.hasDirtyCells()) // 50 6 false
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import CalcMode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 2
    ws.set_formula("B1", "=A1*10")
    print(ws["B1"])  # 20.0

    wb.set_calc_mode(CalcMode.MANUAL)
    ws["A1"] = 5
    ws.set_formula("C1", "=A1+1")
    print(ws["B1"], ws["C1"], wb.has_dirty_cells())  # 20.0 None True

    wb.recalc()
    print(ws["B1"], ws["C1"], wb.has_dirty_cells())  # 50.0 6.0 False
```

:::

計算モードはファイルに保存されるので、手動計算のまま保存したワークブックは手動計算で開きます。`ws.recalcViewport(range)` は 1 つの矩形に必要なセルだけを計算します。反復計算や並列計算のオプションとあわせて [再計算](/ja/workbook/recalculation#full-vs-partial-recalculation) で説明しています。

## 解析できない数式を報告する {#report-a-formula-that-does-not-parse}

解析できない数式を渡すと `FormulonError`（Python は `FormulaSyntaxError`）が送出され、ワークブックは何も変わりません。`parseError`（Python は `parse_error`）が失敗した位置を示します。`start` と `end` は渡した文字列の UTF-16 オフセット、`line` と `column` は 1 始まりです。`code` は `ParseErrorCode` で、`enumName` で名前に変換できます。

::: code-group

```js run [JavaScript]
import createFormulon, { ParseErrorCode, enumName } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setFormula('A1', '=1+1')
  for (const text of ['=SUM(', '=1+*2', '="abc']) {
    try {
      ws.setFormula('A1', text)
    } catch (e) {
      if (!(e instanceof formulon.FormulonError) || !e.parseError) throw e
      const { code, start, end, column } = e.parseError
      console.log(enumName(ParseErrorCode, code), start, end, column)
    }
  }
  console.log(ws.getFormula('A1'))
} finally {
  wb.dispose()
}
// UnexpectedEof 5 5 6
// ExpectedExpression 3 4 4
// LexerUnterminatedString 1 5 2
// =1+1
```

```python run [Python]
import formulon
from formulon import ParseErrorCode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_formula("A1", "=1+1")
    for text in ["=SUM(", "=1+*2", '="abc']:
        try:
            ws.set_formula("A1", text)
        except formulon.FormulaSyntaxError as e:
            pe = e.parse_error
            print(formulon.enum_name(ParseErrorCode, pe.code), pe.start, pe.end, pe.column)
    print(ws.get_formula("A1"))
# UNEXPECTED_EOF 5 5 6
# EXPECTED_EXPRESSION 3 4 4
# LEXER_UNTERMINATED_STRING 1 5 2
# =1+1
```

:::

`#NAME?` は、`=NOSUCH(1)` のように構文は正しいが未知の名前を使う数式の結果で、構文エラーを表すことはありません。読み込んだファイルに不正な数式が保存されている場合は、そのまま保持され、`#NAME?` に評価されます。ほかの失敗の扱いは [エラーを処理する](/ja/tasks/errors) を参照してください。

## 書き込まずに数式を評価する

`ws.evaluateFormula(cell, text)`（Python は `evaluate_formula`）は、そのセルに数式を置いたら何が返るかを、何も保存せずに求めます。結果はスカラー値で、複数セルの結果なら 2 次元配列です。`formulon.evaluateFormula(text)` は、新しい 1 シートのワークブックで同じことをします。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [[4, 5]])

  console.log(ws.evaluateFormula('C1', '=A1*B1')) // 20
  console.log(JSON.stringify(ws.evaluateFormula('C1', '=SEQUENCE(2)'))) // [[1],[2]]
  console.log(ws.getValue('C1')) // null
  console.log(formulon.evaluateFormula('=ROUND(PI(),4)')) // 3.1416
} finally {
  wb.dispose()
}
```

```python run [Python]
import formulon
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B1"] = [[4, 5]]

    print(ws.evaluate_formula("C1", "=A1*B1"))  # 20.0
    print(ws.evaluate_formula("C1", "=SEQUENCE(2)"))  # [[1.0], [2.0]]
    print(ws["C1"])  # None
    print(formulon.evaluate_formula("=ROUND(PI(),4)"))  # 3.1416
```

```bash [CLI]
formulon eval '=ROUND(PI(),4)'
formulon eval --in book.xlsx '=SUM(A1:B2)'
```

:::

この呼び出しは依存グラフに加わらないので、読んだセルがあとで再計算待ちになることもありません。同じ呼び出しを各環境で実行する例は [数式を評価する](/ja/start/evaluate) にあります。

## 揮発性関数のために時計を固定する

`NOW()` と `TODAY()` は、ワークブックに固定時刻がなければホストの時計を読みます。`wb.setPinnedNow(time)` は `Date`（ローカル時刻として読みます）か `CivilTime` レコードを受け取ります。Python の `set_pinned_now` は `datetime` か `date` を受け取ります。`null`（`None`）を渡すとホストの時計に戻ります。固定時刻はファイルには保存されません。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setFormula('A1', '=TEXT(NOW(),"yyyy-mm-dd hh:mm")')
  ws.setFormula('A2', '=TODAY()')
  wb.setPinnedNow(new Date(2026, 0, 15, 9, 30))

  console.log(ws.getValue('A1')) // 2026-01-15 09:30
  console.log(ws.getValue('A2')) // 46037
  console.log(JSON.stringify(wb.getPinnedNow())) // {"year":2026,"month":1,"day":15,"hour":9,"minute":30,"second":0}
} finally {
  wb.dispose()
}
```

```python run [Python]
from datetime import datetime

from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_formula("A1", '=TEXT(NOW(),"yyyy-mm-dd hh:mm")')
    ws.set_formula("A2", "=TODAY()")
    wb.set_pinned_now(datetime(2026, 1, 15, 9, 30))

    print(ws["A1"])  # 2026-01-15 09:30
    print(ws["A2"])  # 46037.0
    print(wb.get_pinned_now())  # 2026-01-15 09:30:00
```

```bash [CLI]
formulon eval --now 2026-01-15T09:30:00 '=TEXT(NOW(),"yyyy-mm-dd hh:mm")'
```

:::

時計を固定または解除すると、すべての数式が再計算待ちになります。固定していない場合、揮発性関数が再評価されるのは編集や `recalc()` で計算されたときで、読み取りのたびではありません。固定時刻として受け付ける値の範囲は [再計算](/ja/workbook/recalculation#pinning-clock-dependent-calculations) にあります。

## 次に読むもの

- [再計算](/ja/workbook/recalculation): 依存関係の追跡、部分再計算、反復計算。
- [数式エンジン](/ja/workbook/formula-engine): 参照、配列、関数カタログ。
- [動的配列をスピルさせる](/ja/tasks/dynamic-arrays): 複数のセルを返す数式。
