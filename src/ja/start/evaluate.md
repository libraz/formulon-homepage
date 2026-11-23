---
description: WASM、Python、CLI から Excel の数式を 1 つ評価する方法と、読み込み済みワークブックのセルを参照して評価する方法を説明します。
---

# 数式を評価する

ワークブックファイルを読み込まずにスプレッドシートの結果だけが欲しい場合は、数式を単独で評価します。読み込み済みのワークブックのセルを使って評価する方法は [読み込み済みワークブックに対する評価](#evaluating-against-a-loaded-workbook) を参照してください。

<CellFeatureDemo feature="first-formula" />

::: info Excel エラーは値
`#DIV/0!`、`#VALUE!`、`#NAME?` はスプレッドシートの値として返ります。例外ではなく `ExcelError` の結果です。ホスト API の失敗は、JavaScript と Python では `FormulonError` を送出し、CLI では非ゼロで終了します。構文として読めない数式もホスト側の失敗で、位置は `parseError` に入ります。
:::

<DiagramLayers
  :layers="[
    {
      title: 'どの評価が必要か',
      nodes: [
        { label: 'evaluateFormula / evaluate_formula', note: '空のワークブックの A1 で単発評価' },
        { label: 'sheet.evaluateFormula', note: '読み取り専用、読み込み済みワークブックに対して' },
        { label: 'setFormula', note: '書き込んで保持、依存グラフに参加' }
      ]
    }
  ]"
  label="数式を評価する 3 つの方法。空のワークブックでの単発評価、読み込み済みワークブックに対する読み取り専用の評価、ワークブックへの書き込み"
  caption="ワークブックに書き込むのは setFormula だけで、ほかの 2 つはワークブックを変更しません。"
/>

## 同じ数式を各実行入口で動かす

単発評価の API は、新しいワークブックで数式を評価します。結果はネイティブな値です。数値、文字列、真偽値、空白なら `null`、Excel のエラーなら `ExcelError`、配列の結果なら 2 次元配列です。1x1 の結果はスカラーになるので、`=SUM(1,2,3)` は `6` です。

JavaScript（WASM）の例です。

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(formulon.evaluateFormula('=SUM(1,2,3)')) // 6
```

Python では、数値は `float` で返ります。

```python run
import formulon

print(formulon.evaluate_formula("=SUM(1,2,3)"))  # 6.0
```

コマンドラインでは次のとおりです。

```sh
formulon eval '=SUM(1,2,3)'
```

Native Node パッケージも同じ形で評価できます。ソースのチェックアウトからビルドする方式で、手順は [Native Node 連携](/ja/runtimes/node-native) にあります。コードが `kind` で分岐する場合は、タグ付きの `Value` を返す `evaluateTypedFormula`（Python は `evaluate_typed_formula`）を使います。

Excel のエラーは、捕捉する例外ではなく、読み取る値です。`ExcelError` かどうかを調べ、`String(value)`（Python は `str(value)`）で Excel の表記にします。`value.code` は `ErrorCode` です。

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const value = formulon.evaluateFormula('=1/0')
console.log(value instanceof formulon.ExcelError) // true
console.log(String(value)) // #DIV/0!
```

```python run
import formulon

value = formulon.evaluate_formula("=1/0")
print(isinstance(value, formulon.ExcelError))  # True
print(value)  # #DIV/0!
```

構文として読めない数式は、`FormulonError`（Python は `FormulaSyntaxError`）を投げます。`code` には 1000 から 1014 のパーサーステータスが入り、失敗の位置は `parseError` に入ります。`start` と `end` はテキストの UTF-16 オフセット、`line` と `column` は 1 始まりです。`#NAME?` は、構文は正しいが未知の名前を参照している数式を指します。

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
try {
  formulon.evaluateFormula('=SUM(')
} catch (e) {
  if (!(e instanceof formulon.FormulonError) || !e.parseError) throw e
  console.log(`${e.parseError.line}:${e.parseError.column}`) // 1:6
}
```

```python run
import formulon

try:
    formulon.evaluate_formula("=SUM(")
except formulon.FormulaSyntaxError as e:
    print(f"{e.parse_error.line}:{e.parse_error.column}")  # 1:6
```

## ブラウザで試す

`formulon eval --json '=1/0'` は `{"format":1,"rows":[[{"kind":"error","value":"#DIV/0!"}]]}` を出力し、終了コード `0` で終わります。構文として読めない数式は終了コード `65` で終わり、標準エラー出力に `formulon: eval: <message> at <line>:<column>` を出力します。数式がなければ `64` です。`formulon eval -` は、数式を標準入力から読みます。

下のパネルで実際に確かめられます。`=1/0` のプリセットを選ぶと、エラー値として `#DIV/0!` のテキストが返ります。捕捉すべき例外ではなく、そのまま検査できる値です。2 つ目のタブは、[`Sheet.evaluateFormula`](#evaluating-against-a-loaded-workbook) を使い、初期データを入れたワークブックで評価します。

<FormulaEvalDemo />

## ユーザーの Excel ロケールで数式を表示する

保存される数式は、不変の英語の関数名と区切り文字を使います。UI は、ワークブックを書き換えずに表示ロケールを切り替えられます。そのためには、プロファイル ID（Excel のプラットフォームとロケールの組み合わせの名前で、`mac-365-de_DE` など）を `localizeFormula()` に渡します。編集されたテキストは、保存する前に `canonicalizeFormula()` で元に戻します。数式を評価するときは、ワークブックにも `setProfileId()` で同じプロファイルを選びます。

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'
const displayed = formulon.localizeFormula('=SUM(1.5,TRUE)', profile)
console.log(displayed) // =SUMME(1,5;WAHR)
console.log(formulon.canonicalizeFormula(displayed, profile)) // =SUM(1.5,TRUE)
```

`localizeFormula()` は `formulon` オブジェクトのテキスト変換で、ワークブックは関与しません。関数名、区切り文字、小数点、論理値の名前、エラー名を変換し、文字列、外部参照の修飾子、構造化参照の角括弧はそのままにします。シート名の修飾子にはプロファイルの表示の規則で引用符を付け直し、`r1c1` オプションを付けると参照をプロファイルの R1C1 形式で書きます。

独自のエディターに必要な区切り文字、名前、日付の順序、通貨、ローカライズされたエラー名は、`formulon.getLocaleFacts(profile)` から取得できます。Python では、同じ機能がモジュール関数の `localize_formula`、`canonicalize_formula`、`get_locale_facts` として公開されています。

エンジンのプロファイルカタログには 28 個の ID があります（`formulon profiles` で一覧できます）。`mac-*` プロファイルと `win-365-ja_JP` は Excel で実測したもので、ほかの Windows プロファイルは推定のロケールデータを使います。

## 読み込み済みワークブックに対する評価 {#evaluating-against-a-loaded-workbook}

単発評価のヘルパーは、新しい空のワークブックの `Sheet1!A1` で評価します。そのため、セル参照はすべて空白を読み、`ROW()` と `COLUMN()` は `1` を返します。既存のワークブックのセルと定義名を使うには、ワークブックを読み込み、`Sheet` ハンドルの `evaluateFormula`（または条件付き書式向けの `evaluateCfFormula`）を呼びます。どちらも、数式のテキストを指定したセルに入力したものとして評価し、ワークブックは変更しません。

コマンドラインでは、`formulon eval --in report.xlsx --sheet Data '=B4*1.1'` が、ファイルの 1 シートの `A1` で同じ評価を行います。ファイルは保存されません。

::: warning 読み取り専用
`evaluateFormula` と `evaluateCfFormula` は、ワークブックを変更せず、依存グラフにも参加しません。アンカーのセル自身を読む数式は、Excel の Evaluate と同じく、どの計算モードでもそのセルの現在の値を読みます。循環参照にはなりません。計算モードが `Auto` のときは、先にワークブックが計算されるので、数式は最新の値を見ます。
:::

::: tip 配列の結果
`ws.evaluateFormula` は、1x1 の結果ならスカラーを、それ以外なら配列の行を返します。たとえば `=SEQUENCE(2,2)` は `[[1, 2], [3, 4]]` です。`ws.evaluateFormulaArray(...)` は常に行を返し、スカラーは 1 行 1 値になります。Python の `evaluate_formula_array(...)` は、同じグリッドをリストのリストで返します。
:::

### JavaScript

この例は、用意された `input.xlsx` を読み込みます。ブラウザーでは、アップロードされたファイルのバイト列（`await blob.arrayBuffer()`）を渡します。

```js run
import { readFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.load(await readFile('input.xlsx'))
try {
  const ws = wb.sheet(0)
  ws.setValue('B4', 100)

  // `=B4*2` を B6 に入力したものとして評価します。何も書き込みません。
  console.log(ws.evaluateFormula('B6', '=B4*2')) // 200
  console.log(JSON.stringify(ws.evaluateFormula('B6', '=SEQUENCE(2,2)'))) // [[1,2],[3,4]]
  console.log(ws.getValue('B6')) // null
} finally {
  wb.dispose()
}
```

Native Node パッケージ（`@libraz/formulon-native`）も、同じ `Sheet` ハンドルに同一の `evaluateFormula` と `evaluateCfFormula` を持ちます。詳しくは [Native Node 連携](/ja/runtimes/node-native) を参照してください。

### Python

```python run
from formulon import Workbook

with Workbook.load("input.xlsx") as wb:
    ws = wb[0]
    ws["B4"] = 100

    # `=B4*2` を B6 に入力したものとして評価します。何も書き込みません。
    print(ws.evaluate_formula("B6", "=B4*2"))  # 200.0
    print(ws.evaluate_formula_array("B6", "=SEQUENCE(2,2)"))  # [[1.0, 2.0], [3.0, 4.0]]
    print(ws["B6"])  # None
```

`evaluate_formula` の規則は JavaScript の呼び出しと同じで、読み取り専用です。1x1 の結果ならスカラー、それ以外なら行を返します。`evaluate_cf_formula` は条件付き書式の述語を評価して `bool` を返します。数式を保存するには、`set_formula` か、`=` で始まる文字列で書き込みます。
