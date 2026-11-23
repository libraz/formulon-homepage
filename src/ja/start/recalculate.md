---
title: Excel なしで Excel ブックを再計算する
description: .xlsx のバイト列を読み込み、入力セルを変更して数式を再計算し、保存するまでを JavaScript・Python・CLI で実行する方法です。Excel は不要です。
---

# Excel なしで Excel ブックを再計算する

ワークブックファイルのバイト列を読み込み、入力を編集し、再計算された結果を読み、新しいバイト列として保存します。デスクトップアプリケーションは使いません。

<CellFeatureDemo feature="recalc-chain" />

::: tip 実ワークブックで早めに試す
単一の数式のテストで確かめられるのは、パッケージが読み込めることです。ファイル構造、数式、ロケールの前提が自分のユースケースに合うかどうかは、実際に使う想定のワークブックで確認してください。
:::

<DiagramFlow
  :steps="[
    { label: '入力バイト列', note: 'ホストが読み込んだ .xlsx', tone: 'alt' },
    { label: 'Workbook.load', note: 'Python も同じ名前' },
    { label: '入力を変更', note: 'Sheet の setValue、setFormula' },
    { label: '結果を読む', note: 'Auto では再計算待ちのセルを先に計算' },
    { label: 'save()', note: '再計算待ちのセルを計算してから書き出す' },
    { label: '出力バイト列', note: 'ホストがファイルを保存', tone: 'alt' }
  ]"
  label="ワークブックのバイト列を読み込み、入力を変更して再計算後の結果を読み、新しいバイト列として保存してホストが保管する流れ"
  caption="入力も出力もバイト列で、ファイルの扱いはホストが担います。Auto では読み取りも save() も、先に再計算待ちのセルを計算します。"
/>

## JavaScript / WASM

```js run
import { readFile, writeFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

// 入力用のワークブックを先に作るので、既存のファイルは要りません。
const source = formulon.Workbook.createDefault()
try {
  const sheet = source.sheet(0)
  sheet.setValue('B4', 100000)
  sheet.setFormula('B6', '=B4*1.1')
  await writeFile('input.xlsx', source.save())
} finally {
  source.dispose()
}

const wb = formulon.Workbook.load(await readFile('input.xlsx'))
try {
  wb.setProfileId('win-365-en_US')
  wb.setPinnedNow({ year: 2026, month: 10, day: 9, hour: 9, minute: 30, second: 0 })

  const ws = wb.sheet('Sheet1')
  ws.setValue('B4', 125000)

  console.log(ws.getValue('B6')) // 137500

  await writeFile('output.xlsx', wb.save())
} finally {
  wb.dispose()
}
```

`Workbook.load` は `Uint8Array` と `ArrayBuffer` を受け取り、`save` は `Uint8Array` を返します。ブラウザーでも、アップロードされたファイルのバイト列（`await blob.arrayBuffer()`）に同じ呼び出しが使えます。変わるのはファイルの読み書きだけです。`dispose()` はネイティブのワークブックを解放します。明示的なリソース管理に対応した実行環境（Node 24 以降）では、`using wb = formulon.Workbook.load(bytes)` と書くと、スコープの終わりで解放されます。

## Python

```python run
from datetime import datetime

from formulon import Workbook

# 入力用のワークブックを先に作るので、既存のファイルは要りません。
with Workbook.create_default() as source:
    source[0]["B4"] = 100_000
    source[0].set_formula("B6", "=B4*1.1")
    source.save("input.xlsx")

with Workbook.load("input.xlsx") as wb:
    wb.set_profile_id("win-365-en_US")
    wb.set_pinned_now(datetime(2026, 10, 9, 9, 30, 0))

    ws = wb["Sheet1"]
    ws["B4"] = 125_000

    print(ws["B6"])  # 137500.0

    wb.save("output.xlsx")
```

`Workbook.load` はバイト列やバイナリストリームも受け取ります。`save` の保存先も同じ形式で、保存先を省略するとバイト列を返します。パスの拡張子で形式が決まり、`.xlsx` と `.xlsb` を受け付けます。それ以外の拡張子は、`format=` を指定しない限り拒否されます。

## CLI

```sh
formulon recalc --profile win-365-en_US --now 2026-10-09T09:30:00 input.xlsx -o output.xlsx
formulon dump --profile win-365-en_US --now 2026-10-09T09:30:00 --view values --sheet Sheet1 --range B4:B6 output.xlsx
```

CLI では入力セルを変更できません。`recalc` は保存されているままのファイルを再計算して書き出します。セルの編集は、上で書き出した `input.xlsx` のように JavaScript か Python の API で先に行い、そのファイルを CLI に渡してください。`-o` には `.xlsx` か `.xlsb` の拡張子が必要です。別の名前にするときは `--format xlsx|xlsb` を指定します。

プロファイルと固定した時刻は実行時の状態で、どちらも出力ファイルには保存されません。読み込むたびに、プロファイルは `Workbook.load` に渡し（`{ profileId }`、Python は `profile_id=`）、時刻は固定し直してください。

`setPinnedNow`（Python は `set_pinned_now`）は、`NOW()`、`TODAY()`、相対日付フィルターが読む時刻を固定し、日付に依存する結果を再現可能にします。`Date`（`datetime`）か年月日時分秒のフィールドを渡せて、`null`（Python は `None`）を渡すと固定を解除します。固定の設定と解除はすべての数式を再計算待ちにします。Auto では次の読み取りが新しい固定時刻を使い、Manual では `recalc()` が使います。

CLI では `--profile` で Excel プロファイルを選びます。`--local` を付けない限り、数式のテキストは en-US のままです。

## 計算が行われるとき {#when-a-calculation-happens}

計算モード（`CalcMode`）はファイルに保存される設定で、既定は `Auto` です。

- **Auto。** 読み取り（`getValue`、`getValues`、`evaluateFormula` など）と `save` は、先に再計算待ちのセルを計算します。書き込みと読み取りの間に `recalc()` は要りません。ファイルを読み込むと数式は再計算待ちになるので、最初の読み取りか `save` で再計算されます。
- **Manual。** 読み取りはキャッシュ値を返し、なければ `null` を返します。`save` は、`setCalcOnSave(false)` を設定しない限り、再計算待ちのセルを計算します。
- **`recalc()`。** どちらのモードでも、再計算待ちのセルをその場で計算します。計算のタイミングを自分で決めるときや、`Manual` で読み取る前に呼びます。編集が待っているかどうかは `wb.hasDirtyCells()` で分かります。

`NOW()` や `RAND()` のような揮発性関数は、依存するセルが変わったときか `recalc()` のときに再評価されます。読み取りのたびには再評価されません。

`wb.recalcFull()` は、再計算待ちかどうかに関係なくすべての数式を計算します。保存された値のまま開いたファイルの値を新しくするにはこれを呼びます。

再計算待ちで読み込まれるファイルについて、再計算せずに保存されている値を読むには、読み込み直後に `wb.setCalcMode(CalcMode.Manual)` を呼びます。値を変えずに保存するには、さらに `wb.setCalcOnSave(false)` を呼びます。どちらも [ワークブックを開いて編集し、保存する](/ja/tasks/files#read-the-values-a-file-carries-without-recalculating) に例があります。

部分再計算では、要求した依存の範囲の外にある数式キャッシュは変わらないことがあります。

保存では、Formulon がモデル化しているワークブックの構造を保ち、モデル化していない部分はそのまま引き継ぎます。何が残るかはコンテナと機能によって変わるので、[ファイル形式サポート](/ja/compatibility/file-format-support) と保存時の診断情報を確認してください。

保存される各アーカイブのエントリには固定のタイムスタンプを使うため、変更のないメモリ上のワークブックを 2 回保存すると、同一のバイト列になります。ただし、出力のバイト列が元の入力ファイルと一致するという意味ではありません。

## エラーを処理する

ホスト側の失敗は `FormulonError` を投げます。`code` は `StatusCode`、`context` は `key=value` 形式の詳細です。ZIP ではないバイト列は `Workbook.load` が `StatusCode.IoZipCorrupt` で失敗し、存在しないシート名は `StatusCode.NotFound` で失敗します。構文として読めない数式は、`setFormula`（と、`=` で始まる文字列を渡した `setValue`）が 1000 から 1014 のパーサーステータスで失敗し、`parseError` が位置を示します。各フィールドは [数式を評価する](/ja/start/evaluate) にあります。`#DIV/0!` を持つセルは失敗ではなく値です。

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  wb.sheet('Missing')
} catch (e) {
  if (!(e instanceof formulon.FormulonError)) throw e
  console.log(e.code === formulon.StatusCode.NotFound) // true
} finally {
  wb.dispose()
}
```

```python run
import formulon

with formulon.Workbook.create_default() as wb:
    try:
        wb["Missing"]
    except formulon.NotFoundError as e:
        print(e.code.name)  # NOT_FOUND
```

型が誤った引数はプログラムの誤りとして、エンジンを呼び出す前に `TypeError` を送出します（JavaScript では小数や有限でない数に `RangeError`、Python では引数の幅を超える整数に `ValueError`）。負の位置は `IndexOutOfRange`、負の行・列・個数は `InvalidArgument` です。余分な位置引数も同様で、`TypeError: <Class>.<method> takes at most N arguments` になります。

Python の `FormulonError` には `InvalidArgumentError`、`NotFoundError`、`IndexOutOfRangeError`、`WorkbookClosedError` と、構文として読めない数式のための `FormulaSyntaxError` のサブクラスがあります。それぞれ組み込みの例外（`ValueError`、`KeyError`、`IndexError`）も継承しているため、存在しないシートは `except KeyError` でも捕捉できます。

## 読み込みから保存までを試す

下のパネルは、同じ手順をブラウザ内で実行します。ワークブックを選ぶかサンプルを生成すると、バイト列を `Workbook.load()` で読み込んで再計算し、`.xlsx` のバイト列として保存したものをダウンロードできます。パネル下のシートは、保存したバイト列を埋め込みの `formulon-cell` グリッドで開き直したものです。画面の値は、元のファイルにキャッシュされていた値ではなく、エンジンが計算した値です。

<RecalcDemo />
