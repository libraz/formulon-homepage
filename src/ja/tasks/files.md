---
description: '.xlsx と .xlsb をバイト列やパスから開き、編集して XLSX / XLSB で保存する手順です。再計算せずにキャッシュ値を読む方法と CLI での変換も扱います。'
---

# ワークブックを開いて編集し、保存する

スプレッドシートのファイルを受け取り、いくつかのセルを変えてファイルに書き戻すプログラムで使います。各例は入力ファイルを自分で作ってから読むので、単体で実行できます。

## ファイルを開く

`Workbook.load` はファイルのバイト列を受け取ります。`Uint8Array`、Node の `Buffer`、`ArrayBuffer` のどれでも構いません。Python の `Workbook.load` はパスとバイナリのファイルオブジェクトも受け付けます。形式はパッケージの中身から判定するので、`.xlsb` も `.xlsx` と同じ呼び出しで開け、ファイル名は判定に使いません。

::: code-group

```js run [JavaScript]
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const seed = formulon.Workbook.createDefault()
try {
  seed.sheet(0).setValues('A1', [['Region', 'Sales'], ['East', 120]])
  await writeFile('report.xlsx', seed.save())
} finally {
  seed.dispose()
}

const wb = formulon.Workbook.load(await readFile('report.xlsx'))
try {
  console.log(wb.listSheets().map((s) => s.name).join()) // Sheet1
  console.log(wb.sheet('Sheet1').getValue('B2')) // 120
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as seed:
    seed[0]["A1:B2"] = [["Region", "Sales"], ["East", 120]]
    seed.save("report.xlsx")

with Workbook.load("report.xlsx") as wb:
    print(",".join(s.name for s in wb.list_sheets()))  # Sheet1
    print(wb["Sheet1"]["B2"])  # 120.0
```

:::

ワークブックのパッケージではないバイト列を渡すと、`StatusCode.Io*` のコードを持つ `FormulonError` が送出されます。Python では `InvalidFileError` です。見分け方は [エラーを処理する](/ja/tasks/errors) に、リーダーが保持する内容は [ワークブックの流れ](/ja/workbook/lifecycle#open) にあります。

## 編集して XLSX で保存する

編集は `Sheet` ハンドルを通して行います。JavaScript の `save()` は XLSX のバイト列を返します。Python の `save(path)` はファイルに書き、パスなしの `save()` はバイト列を返します。どちらも書き出す前に再計算待ちの数式を計算するので、計算エンジンを持たない読み手にも最新のキャッシュ値が渡ります。

::: code-group

```js run [JavaScript]
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const seed = formulon.Workbook.createDefault()
try {
  seed.sheet(0).setValues('A1', [['Qty', 'Price'], [3, 2.5]])
  await writeFile('order.xlsx', seed.save())
} finally {
  seed.dispose()
}

const wb = formulon.Workbook.load(await readFile('order.xlsx'))
try {
  const ws = wb.sheet(0)
  ws.setValue('C1', 'Total')
  ws.setFormula('C2', '=A2*B2')
  await writeFile('order.xlsx', wb.save())
} finally {
  wb.dispose()
}

const back = formulon.Workbook.load(await readFile('order.xlsx'))
try {
  console.log(back.sheet(0).getFormula('C2')) // =A2*B2
  console.log(back.sheet(0).getValue('C2')) // 7.5
} finally {
  back.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as seed:
    seed[0]["A1:B2"] = [["Qty", "Price"], [3, 2.5]]
    seed.save("order.xlsx")

with Workbook.load("order.xlsx") as wb:
    ws = wb[0]
    ws["C1"] = "Total"
    ws.set_formula("C2", "=A2*B2")
    wb.save("order.xlsx")

with Workbook.load("order.xlsx") as back:
    print(back[0].get_formula("C2"))  # =A2*B2
    print(back[0]["C2"])  # 7.5
```

:::

## XLSB で保存する

JavaScript では `save(WorkbookFormat.Xlsb)` が XLSB のバイト列を返します。Python ではパスの拡張子で形式が決まります。受け付けるのは `.xlsx` と `.xlsb` で、それ以外の拡張子は `format=` を指定しない限りエラーになります。形式を指定しない `save()` は、XLSB から読み込んだワークブックでも常に XLSX を書きます。出力を XLSB のままにしたいときは、保存のたびに形式を渡してください。

::: code-group

```js run [JavaScript]
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon, { WorkbookFormat } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  wb.sheet(0).setValue('A1', 42)
  await writeFile('book.xlsb', wb.save(WorkbookFormat.Xlsb))
} finally {
  wb.dispose()
}

const back = formulon.Workbook.load(await readFile('book.xlsb'))
try {
  console.log(back.sheet(0).getValue('A1')) // 42
} finally {
  back.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    wb[0]["A1"] = 42
    wb.save("book.xlsb")

with Workbook.load("book.xlsb") as back:
    print(back[0]["A1"])  # 42.0
```

:::

XLSB のライターは、モデルが保持できる内容をすべて書き出すわけではありません。`saveWithDiagnostics(format)`（Python は `save_with_diagnostics(format=...)`）は、バイト列と一緒に書き出せなかった内容の件数を返します。`deferredFeatureCount` が 0 でなければ、XLSB ファイルはモデルと一致していません。XLSX への保存も同じ件数で報告します。たとえば、XLSB 由来で XLSX の形を持たないユーザー設定のビューが対象です。

::: code-group

```js run [JavaScript]
import createFormulon, { WorkbookFormat } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValue('A1', 1)
  ws.setFormula('A2', '=A1+1')
  const out = wb.saveWithDiagnostics(WorkbookFormat.Xlsb)
  console.log(out.bytes.length > 0) // true
  console.log(out.deferredFeatureCount, out.downgradedFormulaCount) // 0 0
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook, WorkbookFormat

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 1
    ws.set_formula("A2", "=A1+1")
    out = wb.save_with_diagnostics(format=WorkbookFormat.XLSB)
    print(len(out.bytes) > 0)  # True
    print(out.deferred_feature_count, out.downgraded_formula_count)  # 0 0
```

:::

各形式で何が残るかは [ファイル形式](/ja/workbook/file-formats#xlsb) にまとめています。

## 再計算せずにファイルの値を読む {#read-the-values-a-file-carries-without-recalculating}

Excel が開くときに再計算するファイル、つまり `fullCalcOnLoad` を設定しているか現在の `calcId` を持たず、Manual モードでないファイルは、すべての数式が再計算待ちで開き、最初の読み取りか `save` で再計算されます。それ以外のファイルは保存された値のまま開き、`wb.recalcFull()`（Python は `recalc_full()`）ですべての数式を計算し直せます。再計算待ちで読み込まれるファイルの値をそのまま読むには、読み込んだ直後に手動計算へ切り替えます。こうすると読み取りはキャッシュ値を返し、ファイルに値がないセルでは `null` を返します。`setCalcOnSave(false)` も設定すると `save` はキャッシュ値を変えずに書くので、最後に Excel で計算したファイルをそのままの状態で保てます。

::: code-group

```js run [JavaScript]
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon, { CalcMode } from '@libraz/formulon'

const formulon = await createFormulon()
const seed = formulon.Workbook.createDefault()
try {
  const ws = seed.sheet(0)
  ws.setValue('A1', 2)
  ws.setFormula('B1', '=A1*10')
  await writeFile('cached.xlsx', seed.save())
} finally {
  seed.dispose()
}

const wb = formulon.Workbook.load(await readFile('cached.xlsx'))
try {
  wb.setCalcMode(CalcMode.Manual)
  wb.setCalcOnSave(false)
  const ws = wb.sheet(0)
  ws.setValue('A1', 3)

  console.log(ws.getValue('B1')) // 20
  await writeFile('unchanged.xlsx', wb.save())
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import CalcMode, Workbook

with Workbook.create_default() as seed:
    seed[0]["A1"] = 2
    seed[0].set_formula("B1", "=A1*10")
    seed.save("cached.xlsx")

with Workbook.load("cached.xlsx") as wb:
    wb.set_calc_mode(CalcMode.MANUAL)
    wb.set_calc_on_save(False)
    ws = wb[0]
    ws["A1"] = 3

    print(ws["B1"])  # 20.0
    wb.save("unchanged.xlsx")
```

```bash [CLI]
# dump opens the workbook in Manual mode, so it prints the cached values
formulon dump --view formulas --json cached.xlsx
```

:::

`recalc()` は、どちらのモードでも呼んだ時点で再計算待ちのセルを計算します。計算モードは [再計算](/ja/workbook/recalculation#reading-the-values-stored-in-a-file) で説明しています。

## CLI で変換・再計算する

`formulon` CLI は、コードを書かずにワークブックを再計算して新しいファイルに書き出します。出力形式は `-o` の拡張子で決まるので、同じコマンドで XLSX から XLSB への変換もできます。入力形式はバイト列から判定します。

```bash
formulon recalc report.xlsx -o report.xlsb
formulon recalc report.xlsb -o report.xlsx
formulon recalc report.xlsx -o out.bin --format xlsb
```

出力形式が保持できない機能があると、損失の警告が標準エラーに出ます。オプションと終了コードは [CLI リファレンス](/ja/api/cli#recalc) にあります。

## 次に読むもの

- [ワークブックの流れ](/ja/workbook/lifecycle): 開いてから保存するまでに起きること。
- [ファイル形式](/ja/workbook/file-formats): 各形式で保持、評価、破棄される内容。
- [値を読み書きする](/ja/tasks/cells): 編集の手順で使うセルの呼び出し。
