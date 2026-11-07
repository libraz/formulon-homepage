---
description: JavaScript と Python が共有する API の規則を説明します。範囲引数、部分更新、未知のキー、検索、エラー、列挙型、オブジェクトの寿命を扱います。
---

# API の規約

JavaScript と Python の API は同じ規則に従っています。1 つのメソッドで覚えたことは、同じ族のほかのメソッドにも、もう一方の言語にも当てはまります。Python の名前は JavaScript の名前を snake_case にしたものです（`setCellFormat` は `set_cell_format`）。Python のキーワード引数の名前は、JavaScript のオブジェクトのキーと同じです。このページでは各規則を 1 回ずつ述べます。規則に従うメソッドの一覧は [WASM API](/ja/api/wasm) と [Python API](/ja/api/python) にあります。

## 行・列・範囲

行や列を**挿入・削除**するメソッドは `(start, count)` を取ります。それ以外の行・列のスパンは、両端を含む閉区間 `(first, last)` です。どちらの形かは引数の名前でわかります。`insertRows(row, count)` と `setRowHeight(first, last, height)` を比べてください。どちらの形も、行なら `'3:5'`、列なら `'C:E'` のスパン文字列を受け付けます。

矩形の引数は `CellRect` か `'A1:B2'` のような A1 文字列を取ります。例外は、シートを含む矩形（`SheetRect`）、矩形の配列、座標から A1 テキストを作る参照フォーマッターです。

```js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.insertRows(2, 3) // start, count: 行インデックス 2 から 3 行
  ws.setRowHeight('3:5', 30) // first, last: スパン文字列で 3 行目から 5 行目
  ws.setColumnWidth('C:E', 14)
} finally {
  wb.dispose()
}
```

セルのブロックを読む方法は 3 つあります。`getValues(range)` はすべての位置に枠のある密な格子を返し、`listCells(range?)` は値か数式を持つセルだけを列挙し、`getCellsInRange(range, cursor, limit)` は大きな範囲をページングして読みます。違いは [ワークブック操作](/ja/workbook/operations) で比べています。

## set・update・パッチ

`update` と `update<X>` は、渡したキーだけを変更します。引数はパッチ（`TablePatch`、`ShapePatch` など）で、省略したキーは値が保たれます。`set<X>` は引数の型で意味が決まります。レコードを渡すと全体を置き換え、パッチを渡すと一部を変更し、入力レコードを渡すと省略した部分に既定値が入ります。

- パッチで `null`（Python は `None`）を受け付けるのは、消去できるキーだけです。読み戻したときの型に `null` が含まれるキーがそれにあたり、`null` でそのキーを消去します。ほかのキーに `null` を渡すと `TypeError` です。
- ゲッターは `null` を返しても、「ない」状態を書き戻せないキー（図形の `fillKind` と `lineKind`）は、`null` を「変更しない」として受け付けます。読み取ったレコードをそのまま渡し直せるようにするためです。
- 未知のキーは、どの深さでも `TypeError` です。`{ font: { bogus: 1 } }` のような綴りの誤りは、無視されずに失敗します。ゲッターが返すレコードのキーは既知です。レコードにあってパッチにないキー（`objectId`、`kind`、`columns`）は無視されます。

```js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setCellFormat('A1:B1', { font: { bold: true } }) // 書式のほかのキーは値が保たれる
  ws.setCellFormat('A1:B1', { font: { bold: null } }) // null で消去できるキーを消す
  console.log(ws.getCellFormat('A1').font.bold) // null
} finally {
  wb.dispose()
}
```

Python の部分更新は、既定値が `formulon.UNCHANGED` のキーワード専用引数を取ります。値を渡すと設定され、引数を省略すると保たれ、消去できるキーに `None` を渡すと消去されます。ほかの場所の `None` は `TypeError` です。`None` を「変更しない」の意味では使いません。

```python
ws.set_view(zoom_scale=125)  # 表示のほかのフィールドは値が保たれる
table.update(style_name=None)  # None でテーブルのスタイルを消去する
```

## 検索: null か NotFound か

自分のキーでレコードを探すゲッターは、一致するものがなければ `null`（Python は `None`）を返します。`wb.getDefinedName('Rate')` がそうです。ハンドルや結果を返す呼び出し（`wb.sheet('Missing')`、`wb.table('Missing')`、`ws.pivot('Missing')`、描画のハンドル、`chart.getData()`）は、代わりに `StatusCode.NotFound` の `FormulonError` を投げます。コレクションの末尾を超える位置は `StatusCode.IndexOutOfRange` です。

Python は負のインデックスを受け付けません。`wb[-1]` は最後のシートを返さず、`ValueError` を送出します。

## エラー: 誤った呼び出しと拒否された値

API が表現できない値はプログラミングの誤りで、エンジンが動く前に投げられます。型が違えば `TypeError`、整数でない値や範囲外の整数は JavaScript では `RangeError`（Python は `ValueError`）です。表現はできてもエンジンが受け付けない値は、`StatusCode.InvalidArgument` の `FormulonError` です。`recalcParallel()` で 3 つの場合がわかります。

- 引数なしは `TypeError`
- `1.5` や負の数は `RangeError`
- `9` は `InvalidArgument` の `FormulonError`。エンジンが受け付けるスレッド数は最大 8 だからです

`#DIV/0!` のような Excel エラーはどちらでもなく、読み取る値です。[数式を評価する](/ja/start/evaluate) で例を示しています。

## 列挙型

C ライブラリが値の集合を定義しているものは、数値の表です。JavaScript では対応する union 型を持つ const オブジェクト（`FillPattern.Solid`）、Python では `IntEnum`（`FillPattern.SOLID`）になります。文字列の表になるのは、テーブルの集計関数のように、C ライブラリも文字列を使うものだけです。

似て見えても、意図して別にしてある表があります。

- `ReadingOrder`（セルの配置）と `CfDataBarDirection`（データバー）は、どちらも読み方向を表すので、同じ 3 つの方向を持ちます。機能ごとの用語で読めるように、名前は別です。
- `AnchorKind` は、オブジェクトのアンカーの種類を表します。`AnchorEditAs` は、2 セルアンカーが行・列の編集にどう追随するかを表します。`ChartBlanksAs` と `SparklineEmptyCells` は、空白セルの描き方を表します。どの組も同じ数値を持ち、2 つの概念に 2 つの名前を付けて残しています。
- `DynamicFilterType.Today` と `PivotFilterType.DateToday` は、OOXML のフィルター型の名前をそのまま使っています。
- `Col` は座標と軸の短い形です（`firstCol`、`PivotAxis.Col`）。`Column` は OOXML の属性名に合わせた名前に現れます。テーブルの `showColumnStripes` とピボットテーブルスタイルの `showColStripes` が違うのは、2 つの属性名が違うからです。
- `ChartDataSource.kind` は文字列ではなく、`ChartSourceKind` の数値（`None`、`Ref`、`Literal`）です。

## 寿命 {#lifetime}

`wb.dispose()`（Python は `wb.close()` か `with` ブロック）は、呼んだ時点でワークブックを解放します。その後は、ワークブックや `Sheet` ハンドルのどの呼び出しも `StatusCode.BindingInvalidHandle`（Python は `WorkbookClosedError`）で失敗します。`dispose()` を忘れたワークブックは、どちらの npm パッケージでも、ガベージコレクターが回収したときに解放されることがあります。これはベストエフォートです。回収が遅れることも、起きないこともあるので、メモリを決まった時点で戻したいときは `dispose()` で解放してください。

## 次に読むもの

- [よくある作業](/ja/start/tasks)では、これらの規則を短いレシピで使っています。
- [アップグレード](/ja/start/upgrading)には、現在のリリースでの変更点をまとめています。
