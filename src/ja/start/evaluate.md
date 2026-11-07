---
description: WASM、Native Node、Python、CLI から Excel の数式を 1 つ評価する方法と、読み込み済みワークブックのセルを参照して評価する方法を説明します。
---

# 数式を評価する

ワークブックファイルを読み込まずにスプレッドシートの結果だけが欲しい場合は、数式を単独で評価します。読み込み済みのワークブックのセルを使って評価する方法は [読み込み済みワークブックに対する評価](#evaluating-against-a-loaded-workbook) を参照してください。

::: info Excel エラーは値
`#DIV/0!`、`#VALUE!`、`#NAME?` はスプレッドシートの値として返ります。ホスト API の失敗は、JavaScript と Python では `FormulonError` を送出し、CLI では非ゼロで終了します。
:::

<DiagramLayers
  :layers="[
    {
      title: 'どの評価が必要か',
      nodes: [
        { label: 'evaluateFormula / evaluate_formula', note: '空のワークブックの A1 で単発評価' },
        { label: 'sheet.evaluateFormula', note: '読み取り専用、JS/WASM と Native Node' },
        { label: 'setFormula + recalc()', note: '書き込んで保持、依存グラフに参加' }
      ]
    }
  ]"
  label="数式を評価する 3 つの方法。空のワークブックでの単発評価、読み込み済みワークブックに対する読み取り専用の評価、ワークブックへの書き込み"
  caption="ワークブックに書き込むのは setFormula だけで、ほかの 2 つはワークブックを変更しません。"
/>

## 同じ数式を各実行入口で動かす

単発評価の API は、新しいワークブックで数式を評価します。次の例は WASM、Native Node、Python、CLI のすべてで同じ数式を使います。

::: code-group

```ts [WASM]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const result = formulon.evaluateFormula('=SUM(1,2,3)')
console.log(formulon.toNative(result)) // 6
```

```ts [Native Node]
import createFormulon from '@libraz/formulon-native'

const formulon = await createFormulon()
const result = formulon.evaluateFormula('=SUM(1,2,3)')
console.log(formulon.toNative(result)) // 6
```

```python [Python]
import formulon

value = formulon.evaluate_formula("=SUM(1,2,3)")
print(value.to_python())  # 6.0
```

```sh [CLI]
formulon eval '=SUM(1,2,3)'
```

:::

`formulon.toNative(value)` は `Value` を素の JavaScript の値に変換します。空白なら `null`、それ以外は数値、真偽値、文字列です。エラー、配列、参照、ラムダの値はそのまま返るので、数式が失敗しうる場合は `kind` を確認してください。Python の `value.to_python()` も同じ変換で、エラー値には `ExcelError` を返します。

Excel エラーは、捕捉する例外ではなく読み取る値です。`kind` を確認し、コードを Excel の表記に変換します。

::: code-group

```js [JavaScript]
import createFormulon, { ErrorDisplayName, ValueKind } from '@libraz/formulon'

const formulon = await createFormulon()
const value = formulon.evaluateFormula('=1/0')
if (value.kind === ValueKind.Error) console.log(ErrorDisplayName[value.errorCode]) // #DIV/0!
```

```python [Python]
import formulon
from formulon import ValueKind

value = formulon.evaluate_formula("=1/0")
if value.kind is ValueKind.ERROR:
    print(value.error_code.display_name)  # #DIV/0!
```

:::

## ブラウザで試す

`formulon eval --json '=1/0'` は `{"format":1,"rows":[[{"kind":"error","value":"#DIV/0!"}]]}` を出力して終了コード `0` で終わります。非 0 の終了コードは、使い方の誤りやファイルを読めないといったホスト側の失敗に使われます。

下のパネルで実際に確かめられます。`=1/0` のプリセットを選ぶと、値の種類が `Error`、テキストが `#DIV/0!` の結果が返ります。捕捉すべき例外ではなく、そのまま検査できる値です。2 つ目のタブは、[`Sheet.evaluateFormula`](#evaluating-against-a-loaded-workbook) を使い、初期データを入れたワークブックで評価します。

<FormulaEvalDemo />

## ユーザーの Excel ロケールで数式を表示する

保存する数式は、英語の関数名と区切り文字による正規形です。UI では完全な Excel プロファイル ID（`mac-365-de_DE` のような、Excel のプラットフォームとロケールの組を表す名前）を `localizeFormula()` に渡して表示上のロケールへ変換できます。編集後の文字列は保存前に `canonicalizeFormula()` で戻し、評価するワークブックにも同じプロファイルを選択してください。

```ts
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'
const displayed = formulon.localizeFormula('=SUM(1.5,TRUE)', profile) // '=SUMME(1,5;WAHR)'
const canonical = formulon.canonicalizeFormula(displayed, profile) // '=SUM(1.5,TRUE)'
```

`localizeFormula()` は `formulon` オブジェクトにあるテキスト変換で、ワークブックは不要です。関数名、区切り文字、小数点、真偽値名、エラー名を変換し、文字列、引用符付きシート名、外部修飾子、構造化参照の角括弧は保持します。カスタムエディターに必要な区切り文字、名前、日付順、通貨、ローカライズ済みエラー名は `formulon.getLocaleFacts(profile)` から取得できます。Python では同じ関数をモジュール直下の `localize_formula`、`canonicalize_formula`、`get_locale_facts` として使えます。エンジンのプロファイルは 28 個あり、`mac-*` と `win-365-ja_JP` は Excel との実測値、残りの Windows プロファイルは推定ロケールデータです。

## 読み込み済みワークブックに対する評価 {#evaluating-against-a-loaded-workbook}

単発評価は、空の新規ワークブックの `Sheet1!A1` を基準に実行します。そのため、どのセル参照も空白を読み、`ROW()` と `COLUMN()` は `1` を返します。既存ワークブックのセルや定義名を使う場合は、ワークブックを読み込んで `Sheet` ハンドルの `evaluateFormula`（条件付き書式版は `evaluateCfFormula`）を呼び出してください。どちらも指定したセルに入力したかのように数式を評価し、ワークブックの内容は変更しません。

::: warning 読み取り専用、かつスカラーのみ
`evaluateFormula` / `evaluateCfFormula` はワークブックを変更せず、依存グラフにも参加しません。自己参照は `#REF!` を出さず、対象セルのキャッシュ済みの値をそのまま読みます。配列やスピルの結果からは、左上の要素だけを返します。これはスカラー評価 API の動作であり、Excel の暗黙的交差やスピルの挙動ではありません。スピルの実際の挙動は [動的配列](/ja/workbook/dynamic-arrays) を参照してください。
:::

::: tip 配列全体を返す `evaluateFormulaArray`
スピルした結果全体が必要な場合は `ws.evaluateFormulaArray(row, col, formula)`（`evaluateFormulaArray('B6', formula)` でも可）を使います。戻り値は `{ rows, cols, cells }` の形の `EvalArray` で、各値は `cells[r][c]` に入ります。スカラーの結果は 1×1 の配列として返ります。Python の `evaluate_formula_array(...)` は同じ内容を、`Value` の行のリストとして返します。
:::

### JavaScript / WASM と Native Node

例では `report.xlsx` からワークブックを読みます。ブラウザでは、アップロードされたファイルのバイト列を渡してください。

```ts
import { readFile } from 'node:fs/promises'
import createFormulon, { ValueKind } from '@libraz/formulon'

const formulon = await createFormulon()
const xlsxBytes = new Uint8Array(await readFile('report.xlsx'))
const wb = formulon.Workbook.load(xlsxBytes)

try {
  const ws = wb.sheet(0)

  // B6（行 5、列 1）に `=B4*1.1` を入力したかのように評価する。
  // 何も書き込まず、ワークブックの実際のセルを参照して解決する。
  const preview = ws.evaluateFormula('B6', '=B4*1.1')

  if (preview.kind === ValueKind.Number) {
    console.log(preview.number)
  }
} finally {
  wb.dispose()
}
```

Native Node パッケージ（`@libraz/formulon-native`、ソースからビルド）にも、同じ `Sheet` ハンドルに同じ形の `evaluateFormula` / `evaluateCfFormula` があります。詳細は [Native Node 連携](/ja/runtimes/node-native) を参照してください。

### Python

```python
from formulon import Workbook

with open("report.xlsx", "rb") as f:
    xlsx_bytes = f.read()

with Workbook.load(xlsx_bytes) as wb:
    ws = wb[0]
    # B6 に `=B4*1.1` を入力したかのように評価する。何も書き込まない。
    preview = ws.evaluate_formula("B6", "=B4*1.1")
    print(preview.to_python())
```

`evaluate_formula` は JavaScript の呼び出しと同じ規則です。読み取り専用で、スカラーのみ、配列は左上の要素に縮めます。`evaluate_formula_array` はグリッド全体を `Value` の行のリストで返し、`evaluate_cf_formula` は条件付き書式の述語を評価して `bool` を返します。数式を保存するには、`set_formula` で書き込んで `recalc()` を呼んでください。
