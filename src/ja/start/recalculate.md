---
title: Excel なしで Excel ブックを再計算する
description: .xlsx のバイト列を読み込み、入力セルを変更して数式を再計算し、保存するまでを JavaScript・Python・CLI で実行する方法です。Excel は不要です。
---

# Excel なしで Excel ブックを再計算する

ワークブックファイルのバイト列を読み込み、編集して再計算し、結果を保存します。

::: tip 実ワークブックで早めに試す
単一の数式によるテストは、パッケージが正しく読み込めることの確認にしかなりません。実際に使う想定のワークブックで、ファイル構造や数式、ロケールの前提が自分のユースケースに合うかどうかを確認してください。
:::

<DiagramFlow
  :steps="[
    { label: '入力バイト列', note: 'ホストが読み込んだ .xlsx', tone: 'alt' },
    { label: 'Workbook.load', note: 'Python も同じ名前' },
    { label: '入力を変更', note: 'Sheet の setNumber、setFormula' },
    { label: 'recalc()', note: '依存する数式を評価' },
    { label: 'save()', note: '現在の状態を書き出す（再計算なし）' },
    { label: '出力バイト列', note: 'ホストがファイルを保存', tone: 'alt' }
  ]"
  label="ワークブックのバイト列を読み込み、入力を変更して再計算し、新しいバイト列として保存してホストが保管する流れ"
  caption="入力も出力もバイト列で、ファイルの扱いはホストが担い、save() は再計算しません。"
/>

## JavaScript / WASM

```ts
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

// 既存のファイルが要らないように、先に入力用のワークブックを書き出す。
const source = formulon.Workbook.createDefault()
try {
  const sheet = source.sheet(0)
  sheet.setNumber('B4', 100000)
  sheet.setFormula('B6', '=B4*1.1')
  source.recalc()
  await writeFile('input.xlsx', source.save())
} finally {
  source.dispose()
}

const xlsxBytes = new Uint8Array(await readFile('input.xlsx'))
const wb = formulon.Workbook.load(xlsxBytes)
try {
  wb.setExcelProfileId('win-365-en_US')
  wb.setPinnedNow({ year: 2026, month: 10, day: 9, hour: 9, minute: 30, second: 0 })

  const ws = wb.sheet('Sheet1')
  ws.setNumber('B4', 125000)
  wb.recalc()

  const forecast = formulon.toNative(ws.getValue('B6')) // 数式 =B4*1.1 を持つ
  console.log(forecast) // 137500

  await writeFile('output.xlsx', wb.save())
} finally {
  wb.dispose()
}
```

`Workbook.load` は `Uint8Array` を受け取り、`save` は `Uint8Array` を返します。そのためブラウザでは、同じ呼び出しでアップロードされたファイルのバイト列を扱えます。変わるのはファイルの読み書きだけです。`dispose()` はネイティブのワークブックを解放します。明示的なリソース管理に対応した実行環境（Node 24 以降）では、`using wb = formulon.Workbook.load(xlsxBytes)` と書くとスコープの終わりで解放されます。

## Python

```python
from datetime import datetime

from formulon import Workbook

# 既存のファイルが要らないように、先に入力用のワークブックを書き出す。
with Workbook.create_default() as source:
    source[0].set_number("B4", 100_000)
    source[0].set_formula("B6", "=B4*1.1")
    source.recalc()
    source.save("input.xlsx")

with open("input.xlsx", "rb") as f:
    blob = f.read()

with Workbook.load(blob) as wb:
    wb.set_excel_profile_id("win-365-en_US")
    wb.set_pinned_now(datetime(2026, 10, 9, 9, 30, 0))

    ws = wb["Sheet1"]
    ws.set_number("B4", 125_000)
    wb.recalc()

    forecast = ws.get_value("B6")  # 数式 =B4*1.1 を持つ
    print(forecast.to_python())  # 137500.0
    output = wb.save()

with open("output.xlsx", "wb") as f:
    f.write(output)
```

`Workbook.load` はパスやバイナリストリームも受け取り、`save` も同じ形式の保存先を受け取ります。この例ではファイルの扱いが見えるように、バイト列を渡しています。`wb.save("output.xlsb")` は拡張子から XLSB を選び、それ以外のパスは XLSX で書きます。

## CLI

```sh
formulon recalc --profile win-365-en_US --now 2026-10-09T09:30:00 input.xlsx -o output.xlsx
formulon dump --profile win-365-en_US --now 2026-10-09T09:30:00 --values output.xlsx
```

CLI では入力セルを変更できません。`recalc` は保存されているとおりのファイルを再計算して結果を書き出します。セルの編集は、上で書き出した `input.xlsx` のように、先に JavaScript か Python の API で行い、そのファイルを CLI に渡してください。

プロファイルと固定した時刻は実行時の状態で、出力ファイルには保存されません。読み込むたびに両方を設定し直してください。`setPinnedNow`（Python は `set_pinned_now`）は `NOW()`、`TODAY()`、相対日付フィルターが読む時刻を固定し、日付に依存する結果を再現できるようにします。`null`（Python は `None`）を渡すと固定を解除します。どちらの設定もキャッシュ済みの値は再計算しないため、変更したら `recalc()` を呼んでください。

## 保存の前に再計算する

計算モード（`CalcMode`）はファイルに保存される設定です。エンジンが再計算するのは `recalc()` を呼んだときだけで、`Auto` でも自動では計算しません。

ワークブック内のすべての数式キャッシュを最新にしてから保存するには、先に `recalc()` を実行してください。保存処理自体は再計算を行わず、ワークブックが現在保持している値を書き出します。部分再計算では、指定した依存範囲の外にある数式キャッシュが古いまま残る場合があります。Formulon がモデル化している構造は保持され、モデル化していないパートはそのまま書き戻されます。どの情報が残るかはコンテナと機能によって異なるため、[ファイル形式サポート](/ja/compatibility/file-format-support) と保存時の診断を確認してください。同じ未変更のワークブックモデルを 2 回保存すると、各アーカイブ項目に固定タイムスタンプが使われるため、同じバイト列になります。入力ファイルと出力ファイルが同一になるという意味ではありません。

## エラーを処理する

ホスト側の失敗は `FormulonError` として送出されます。`code` は `StatusCode`、`context` は `key=value` 形式の詳細です。ZIP アーカイブではないバイト列は `Workbook.load` が `StatusCode.IoZipCorrupt` で失敗させ、存在しないシート名は `StatusCode.NotFound`、解析できない数式は `setFormula` が `StatusCode.ParserUnexpectedToken` で失敗させます。`#DIV/0!` を持つセルは失敗ではなく値です。

::: code-group

```ts [JavaScript]
import { FormulonError, StatusCode } from '@libraz/formulon'

try {
  const ws = wb.sheet('Missing')
} catch (e) {
  if (e instanceof FormulonError && e.code === StatusCode.NotFound) {
    console.error(e.message, e.context) // no sheet is named "Missing" sheet_name=Missing
  } else {
    throw e
  }
}
```

```python [Python]
import formulon

try:
    ws = wb["Missing"]
except formulon.NotFoundError as e:
    print(e.code.name, e.message)  # NOT_FOUND no sheet is named 'Missing'
```

:::

型や範囲が誤った引数はプログラムの誤りとして、エンジンを呼び出す前に、JavaScript では `TypeError` または `RangeError`、Python では `TypeError` または `ValueError` を送出します。Python の `FormulonError` には `InvalidArgumentError`、`NotFoundError`、`IndexOutOfRangeError`、`WorkbookClosedError` のサブクラスがあります。それぞれ組み込みの例外（`ValueError`、`KeyError`、`IndexError`）も継承しているため、存在しないシートは `except KeyError` でも捕捉できます。

## 読み込みから保存までを試す

下のパネルは、同じ手順をブラウザ内で実行します。ワークブックを選ぶかサンプルを生成すると、バイト列を `Workbook.load()` で読み込んで再計算し、`.xlsx` のバイト列として保存したものをダウンロードできます。パネル下のシートは、保存したバイト列を埋め込みの `formulon-cell` グリッドで開き直したものです。画面の値は、元のファイルにキャッシュされていた値ではなく、エンジンが計算した値です。

<RecalcDemo />
