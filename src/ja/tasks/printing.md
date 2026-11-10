---
description: 印刷範囲、印刷タイトル、向き、拡大縮小、余白、ヘッダーとフッター、改ページを設定し、コードや CLI でシートをページ分割する手順です。
---

# 印刷を設定してページ分割する

シートを Excel と同じように印刷できるよう設定し、プリンターや Excel なしで、何ページになるか、各ページにどのセルが入るかを調べるときの手順です。印刷のモデルは [表示、ジオメトリ、ページ分割](/ja/workbook/presentation#pagination) に、呼び出しは WASM API の [印刷設定とページ分割](/ja/api/wasm#print) と [Python API](/ja/api/python#print) にあります。

## 印刷範囲と印刷タイトルを設定する

`setPrintArea` はシートの印刷範囲（Excel の `Print_Area` 名）を保存します。A1 形式の範囲 1 つ、範囲のリスト、または削除を表す `null` を取ります。`setPrintTitles` は行、列、またはその両方を各ページで繰り返します。行は `'1'` や `'1:2'`、列は `'A'` や `'A:B'` で指定し、`null` を渡した軸は繰り返しません。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  const rows = Array.from({ length: 120 }, (_, i) => [`Item ${i + 1}`, i + 1, (i + 1) * 1.5])
  ws.setValues('A1', [['Item', 'Qty', 'Price'], ...rows])

  ws.setPrintArea('A1:C121')
  ws.setPrintTitles({ rows: '1', columns: null })

  console.log(JSON.stringify(ws.getPrintArea())) // [{"firstRow":0,"firstCol":0,"lastRow":120,"lastCol":2}]
  console.log(JSON.stringify(ws.getPrintTitles())) // {"rows":{"first":0,"last":0},"columns":null}
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import PrintTitlesInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    rows = [[f"Item {i}", i, i * 1.5] for i in range(1, 121)]
    ws.set_values("A1", [["Item", "Qty", "Price"], *rows])

    ws.set_print_area("A1:C121")
    ws.set_print_titles(PrintTitlesInput(rows="1", columns=None))

    print(ws.get_print_area())  # [CellRect(first_row=0, first_col=0, last_row=120, last_col=2)]
    print(ws.get_print_titles())  # PrintTitles(rows=Span(first=0, last=0), columns=None)
```

:::

印刷範囲がない場合、ページ分割はシートの使用範囲を対象にします。

## 向き、用紙、拡大縮小を選ぶ

`updatePageSetup(patch)` は、印刷の向き、用紙サイズ（OOXML のコード。よく使うものは `PaperSize` に名前があります）、拡大縮小を設定します。拡大縮小は、10 から 400 の固定の `scalePct` か、ページに合わせる指定のどちらかです。ページに合わせるには `fitToPage: true` とし、`fitToWidth` と `fitToHeight` にページ数を指定します。`0` はその方向を制限しません。省いたキーは現在の値を保ちます。

::: code-group

```js run [JavaScript]
import createFormulon, { PageOrientation, PaperSize } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  const rows = Array.from({ length: 120 }, (_, i) => [`Item ${i + 1}`, i + 1, (i + 1) * 1.5])
  ws.setValues('A1', [['Item', 'Qty', 'Price'], ...rows])

  ws.updatePageSetup({ orientation: PageOrientation.Landscape, paperSize: PaperSize.A4 })
  console.log(ws.getPagination().pageCount) // 4

  ws.updatePageSetup({ fitToPage: true, fitToWidth: 1, fitToHeight: 1 })
  console.log(ws.getPagination().pageCount) // 1

  ws.updatePageSetup({ fitToPage: false, scalePct: 50 })
  const pagination = ws.getPagination()
  console.log(pagination.pageCount, pagination.scalePct) // 2 50
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import PageOrientation, PaperSize, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    rows = [[f"Item {i}", i, i * 1.5] for i in range(1, 121)]
    ws.set_values("A1", [["Item", "Qty", "Price"], *rows])

    ws.update_page_setup(orientation=PageOrientation.LANDSCAPE, paper_size=PaperSize.A4)
    print(ws.get_pagination().page_count)  # 4

    ws.update_page_setup(fit_to_page=True, fit_to_width=1, fit_to_height=1)
    print(ws.get_pagination().page_count)  # 1

    ws.update_page_setup(fit_to_page=False, scale_pct=50)
    pagination = ws.get_pagination()
    print(pagination.page_count, pagination.scale_pct)  # 2 50.0
```

:::

`getPageSetup()` で設定を読み戻せます。各値には `*Stated` フラグがあり、ファイルが明示した値か Excel の既定値かを区別できます。

## 余白、ヘッダー、フッターを設定する

`updatePageMargins` は余白をインチ単位で取ります。`updateHeaderFooter` はヘッダーとフッターの各セクションを Excel のコード付きの文字列で取ります。`&L`、`&C`、`&R` が左、中央、右の部分の始まりで、`&P` はページ番号、`&N` は総ページ数です。`updatePrintOptions` は枠線と行列番号の印刷や、ページ中央への配置を有効にします。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValue('A1', 'Report')

  ws.updatePageMargins({ leftIn: 0.5, rightIn: 0.5, topIn: 0.75, bottomIn: 0.75 })
  ws.updateHeaderFooter({ oddHeader: '&CSales report', oddFooter: '&RPage &P of &N' })
  ws.updatePrintOptions({ gridLines: true, horizontalCentered: true })

  const margins = ws.getPageMargins()
  console.log(margins.leftIn, margins.topIn, margins.headerIn) // 0.5 0.75 0.3
  console.log(ws.getHeaderFooter().oddFooter) // &RPage &P of &N
  console.log(ws.getPrintOptions().gridLines) // true
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = "Report"

    ws.update_page_margins(left_in=0.5, right_in=0.5, top_in=0.75, bottom_in=0.75)
    ws.update_header_footer(odd_header="&CSales report", odd_footer="&RPage &P of &N")
    ws.update_print_options(grid_lines=True, horizontal_centered=True)

    margins = ws.get_page_margins()
    print(margins.left_in, margins.top_in, margins.header_in)  # 0.5 0.75 0.3
    print(ws.get_header_footer().odd_footer)  # &RPage &P of &N
    print(ws.get_print_options().grid_lines)  # True
```

:::

`differentFirst` と `differentOddEven` を有効にすると、先頭ページ用と偶数ページ用のセクションを別に指定できます。

## 改ページを挿入する

`setRowBreak(row, input)` は 0 始まりの `row` の前に手動の改ページを入れ、`setColumnBreak(col, input)` は列の前に入れます。空の入力はシート全体を対象にし、`null` は改ページを削除します。`listRowBreaks()` はシートに保存された手動の改ページを返し、`clearBreaks()` はすべて削除します。ページ分割では、手動の改ページごとに新しいページが始まり、ページが埋まった位置には自動の改ページが加わります。

::: code-group

```js run [JavaScript]
import createFormulon, { PageOrientation } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  const rows = Array.from({ length: 120 }, (_, i) => [`Item ${i + 1}`, i + 1, (i + 1) * 1.5])
  ws.setValues('A1', [['Item', 'Qty', 'Price'], ...rows])
  ws.updatePageSetup({ orientation: PageOrientation.Landscape })

  ws.setRowBreak(40, {})

  console.log(JSON.stringify(ws.listRowBreaks().map((b) => [b.row, b.manual]))) // [[40,true]]
  const breaks = ws.getPagination().rowBreaks
  console.log(breaks.map((b) => b.row).join()) // 33,40,73,106
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import PageBreakInput, PageOrientation, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    rows = [[f"Item {i}", i, i * 1.5] for i in range(1, 121)]
    ws.set_values("A1", [["Item", "Qty", "Price"], *rows])
    ws.update_page_setup(orientation=PageOrientation.LANDSCAPE)

    ws.set_row_break(40, PageBreakInput())

    print([(b.row, b.manual) for b in ws.list_row_breaks()])  # [(40, True)]
    breaks = ws.get_pagination().row_breaks
    print(",".join(str(b.row) for b in breaks))  # 33,40,73,106
```

:::

## シートをページ分割する

`getPagination()` は、Excel の印刷プレビューと同じ方法でシートを用紙に割り付けます。結果には `pageCount`、有効な改ページ、用紙と余白、実際の `scalePct`、繰り返すタイトル、`pages` が入ります。`pages` は印刷順に物理ページごとの要素を持ち、それぞれセルの `range` と用紙上の位置（ポイント単位）を持ちます。計算には Excel の印刷用の列幅を使うので、ページの境界は Excel と一致します。

CLI の `paginate` コマンドは、保存した `.xlsx` や `.xlsb` について同じレイアウトを出力します。

::: code-group

```js run [JavaScript]
import { writeFile } from 'node:fs/promises'
import createFormulon, { PageOrientation } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  const rows = Array.from({ length: 120 }, (_, i) => [`Item ${i + 1}`, i + 1, (i + 1) * 1.5])
  ws.setValues('A1', [['Item', 'Qty', 'Price'], ...rows])
  ws.setPrintArea('A1:C121')
  ws.setPrintTitles({ rows: '1', columns: null })
  ws.updatePageSetup({ orientation: PageOrientation.Landscape })
  ws.setRowBreak(40, {})

  const pagination = ws.getPagination()
  console.log(pagination.pageCount) // 5
  const ranges = pagination.pages.map((p) => `${p.range.firstRow + 1}-${p.range.lastRow + 1}`)
  console.log(ranges.join(' ')) // 1-28 29-40 41-68 69-96 97-121
  console.log(pagination.paper.landscape, Math.round(pagination.paper.widthPt)) // true 842

  await writeFile('report.xlsx', wb.save())
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import PageBreakInput, PageOrientation, PrintTitlesInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    rows = [[f"Item {i}", i, i * 1.5] for i in range(1, 121)]
    ws.set_values("A1", [["Item", "Qty", "Price"], *rows])
    ws.set_print_area("A1:C121")
    ws.set_print_titles(PrintTitlesInput(rows="1", columns=None))
    ws.update_page_setup(orientation=PageOrientation.LANDSCAPE)
    ws.set_row_break(40, PageBreakInput())

    pagination = ws.get_pagination()
    print(pagination.page_count)  # 5
    ranges = [f"{p.range.first_row + 1}-{p.range.last_row + 1}" for p in pagination.pages]
    print(" ".join(ranges))  # 1-28 29-40 41-68 69-96 97-121
    print(pagination.paper.landscape, round(pagination.paper.width_pt))  # True 842

    wb.save("report.xlsx")
```

```bash [CLI]
formulon paginate report.xlsx
# name=Sheet1
# pageCount=5
# printArea=A1:C121
# rowBreaks=28,40,68,96
# columnBreaks=
# pages=A1:C28,A29:C40,A41:C68,A69:C96,A97:C121

formulon paginate --json report.xlsx
```

:::

ページの `range` はそのページ自身のセルだけを含み、繰り返すタイトル行は 2 ページ目以降の各ページで上に印刷されます。印刷プレビューを描画するホストは、各ページのセルを `originXPt` / `originYPt` の位置に置き、`scalePct` で拡大縮小します。
