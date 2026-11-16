---
description: 'Formulon の失敗の扱い方です。FormulonError と StatusCode、誤った呼び出しと拒否された値の違い、セルの Excel エラー、構文エラーの位置、Python の例外クラスを扱います。'
---

# エラーを処理する

Formulon の呼び出しまわりのエラー処理を書くときに使います。失敗には 3 種類あり、それぞれ別の経路で届きます。引数の型が誤った呼び出し、エンジンが受け付けない値、そして数式が結果として返す Excel エラーです。

## 拒否された呼び出しをコードで捕捉する

エンジンが拒否した呼び出しは `FormulonError` を送出します。`code` は `StatusCode` の数値で、`enumName(StatusCode, code)` でメンバー名に変換できます。`message` は表示用、`context` は詳細情報なので、判定は文字列ではなく `code` で行います。

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode, enumName } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const attempts = [
    () => wb.sheet('Missing'),
    () => wb.addSheet('sheet1'),
    () => wb.removeSheet(0),
    () => wb.sheet(5),
  ]
  for (const attempt of attempts) {
    try {
      attempt()
    } catch (e) {
      if (!(e instanceof formulon.FormulonError)) throw e
      console.log(enumName(StatusCode, e.code))
    }
  }
} finally {
  wb.dispose()
}
// NotFound
// AlreadyExists
// PreconditionFailed
// SheetIndexOutOfRange
```

```python run [Python]
import formulon
from formulon import FormulonError, StatusCode, Workbook

with Workbook.create_default() as wb:
    attempts = [
        lambda: wb.sheet("Missing"),
        lambda: wb.add_sheet("sheet1"),
        lambda: wb.remove_sheet(0),
        lambda: wb.sheet(5),
    ]
    for attempt in attempts:
        try:
            attempt()
        except FormulonError as e:
            print(formulon.enum_name(StatusCode, e.code))
# NOT_FOUND
# ALREADY_EXISTS
# PRECONDITION_FAILED
# SHEET_INDEX_OUT_OF_RANGE
```

:::

拒否された呼び出しはワークブックを何も変えません。拒否の種類ごとのステータスは [エラーモデル](/ja/compatibility/errors#statuses-returned-by-argument-and-structure-checks) にあります。

## 誤った呼び出しと拒否された値を見分ける

型の誤った引数や、整数が必要な場所の小数はプログラムの誤りなので、エンジンが動く前に送出されます。JavaScript では `TypeError` と `RangeError`、Python では `TypeError` です。型は正しくてもエンジンが受け付けない値（負の行番号など）は、ステータスコード付きの `FormulonError` を送出します。どちらのメッセージも `<Class>.<method> <argument> <constraint>` の形です。

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  const attempts = [
    () => wb.setDate1904('yes'),
    () => ws.insertRows(1.5, 2),
    () => ws.insertRows(-1, 0),
  ]
  for (const attempt of attempts) {
    try {
      attempt()
    } catch (e) {
      const kind = e instanceof formulon.FormulonError ? `FormulonError ${e.code === StatusCode.InvalidArgument}` : e.name
      console.log(kind, '|', e.message)
    }
  }
} finally {
  wb.dispose()
}
// TypeError | Workbook.setDate1904 date1904 must be a boolean
// RangeError | Sheet.insertRows first must be an integer
// FormulonError true | Sheet.insertRows first -1 is outside the grid
```

```python run [Python]
from formulon import FormulonError, InvalidArgumentError, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    attempts = [
        lambda: wb.set_date1904(1),
        lambda: ws.insert_rows(1.5, 2),
        lambda: ws.insert_rows(-1, 0),
    ]
    for attempt in attempts:
        try:
            attempt()
        except (TypeError, FormulonError) as e:
            print(type(e).__name__, isinstance(e, InvalidArgumentError), "|", e)
# TypeError False | Workbook.set_date1904 date1904 must be a boolean
# TypeError False | Sheet.insert_rows first must be an integer
# InvalidArgumentError True | [INVALID_ARGUMENT] Sheet.insert_rows first -1 is outside the grid
```

:::

真偽値の引数が受け付けるのは `true` と `false` だけで、それ以外の値を真偽に読み替えることはありません。制約の語彙と、各ケースで送出されるクラスは [API の規約](/ja/guides/api-conventions#errors-a-wrong-call-and-a-refused-value) にあります。

## セルの Excel エラーを読む

`#DIV/0!` や `#N/A` などの Excel エラーは値であり、例外ではありません。読み取りの呼び出しは成功し、`ExcelError` を返します。`code` は `ErrorCode` で、文字列にすると Excel の表示と同じ文字列になります。`setError` はエラーのリテラルを保存し、`setValue` に `ExcelError` を渡すとそのまま保存されます。

::: code-group

```js run [JavaScript]
import createFormulon, { ErrorCode } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setFormula('A1', '=1/0')
  ws.setError('A2', ErrorCode.NA)
  ws.setFormula('A3', '=IFERROR(A1,"n/a")')

  const value = ws.getValue('A1')
  console.log(value instanceof formulon.ExcelError, String(value)) // true #DIV/0!
  console.log(value.code === ErrorCode.Div0) // true
  console.log(String(ws.getValue('A2')), ws.getValue('A3')) // #N/A n/a
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import ErrorCode, ExcelError, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_formula("A1", "=1/0")
    ws.set_error("A2", ErrorCode.NA)
    ws.set_formula("A3", '=IFERROR(A1,"n/a")')

    value = ws["A1"]
    print(isinstance(value, ExcelError), value)  # True #DIV/0!
    print(value.code == ErrorCode.DIV0)  # True
    print(ws["A2"], ws["A3"])  # #N/A n/a
```

```bash [CLI]
# An Excel error is a result: it prints and the command exits 0
formulon eval '=1/0'
```

:::

エラー値の一覧と意味は [エラーモデル](/ja/compatibility/errors) にあります。

## 数式の構文エラーの位置を特定する

解析できない数式もほかの値と同じく拒否されますが、エラーには位置の情報も付きます。JavaScript では `e.parseError` が `code`、`start`、`end`、`line`、`column` を持ちます。Python の例外は `FormulaSyntaxError` で、同じフィールドが `e.parse_error` にあります。`start` と `end` は渡した文字列の UTF-16 オフセットなので、エディタで該当箇所に下線を引くのに使えます。

::: code-group

```js run [JavaScript]
import createFormulon, { ParseErrorCode, enumName } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const text = '=SUM(1,2))'
  try {
    wb.sheet(0).setFormula('A1', text)
  } catch (e) {
    if (!(e instanceof formulon.FormulonError) || !e.parseError) throw e
    const { code, start, end } = e.parseError
    console.log(enumName(ParseErrorCode, code)) // UnexpectedToken
    console.log(text) // =SUM(1,2))
    console.log(' '.repeat(start) + '^'.repeat(end - start)) //          ^
  }
} finally {
  wb.dispose()
}
```

```python run [Python]
import formulon
from formulon import ParseErrorCode, Workbook

with Workbook.create_default() as wb:
    text = "=SUM(1,2))"
    try:
        wb[0].set_formula("A1", text)
    except formulon.FormulaSyntaxError as e:
        pe = e.parse_error
        print(formulon.enum_name(ParseErrorCode, pe.code))  # UNEXPECTED_TOKEN
        print(text)  # =SUM(1,2))
        print(" " * pe.start + "^" * (pe.end - pe.start))  #          ^
```

```bash [CLI]
# A formula that does not parse exits 65 and prints the position to stderr
formulon eval '=SUM(1,2))'
```

:::

ほかのパーサーのコードは [数式と再計算](/ja/tasks/formulas#report-a-formula-that-does-not-parse) で紹介しています。

## Python の例外をクラスで捕捉する

Python ではステータスに応じた `FormulonError` のサブクラスが送出され、各サブクラスは組み込みの例外も継承しています。`NotFoundError` は `KeyError`、`IndexOutOfRangeError` は `IndexError` で、`InvalidArgumentError`、`AlreadyExistsError`、`FormulaSyntaxError`、`InvalidFileError` は `ValueError` です。JavaScript のクラスは `FormulonError` の 1 つだけで、同じ区別を `code` で表します。

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
try {
  formulon.Workbook.load(new Uint8Array([1, 2, 3, 4]))
} catch (e) {
  console.log(e.name, e.code === StatusCode.IoZipCorrupt) // FormulonError true
}
```

```python run [Python]
from formulon import FormulonError, InvalidFileError, NotFoundError, Workbook

try:
    Workbook.load(b"\x01\x02\x03\x04")
except InvalidFileError as e:
    print(type(e).__name__, isinstance(e, ValueError), e.code.name)  # InvalidFileError True IO_ZIP_CORRUPT

with Workbook.create_default() as wb:
    try:
        wb.sheet("Missing")
    except KeyError as e:
        print(isinstance(e, NotFoundError), isinstance(e, FormulonError))  # True True
```

:::

専用のクラスがないステータスはそのコード範囲のクラスで送出され、`PreconditionFailed` は `FormulonError` そのものになります。`close()` のあとの呼び出しはすべて `WorkbookClosedError` になります。クラスの一覧は [Python API](/ja/api/python#error-handling) にあります。

## 次に読むもの

- [エラーモデル](/ja/compatibility/errors): セルのエラー、ホスト側の失敗、すべてのステータス。
- [API の規約](/ja/guides/api-conventions#errors-a-wrong-call-and-a-refused-value): すべてのバインディングで行う引数の検査。
- [トラブルシューティング](/ja/start/troubleshooting): よくある失敗と対処。
