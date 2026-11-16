---
description: セルのメモ、スレッド形式のコメント、画像、図形、テーブルのスライサー、スパークライングループを、画像データやアンカーも含めて扱う方法です。
---

# コメントと画像

ワークブックモデルは、セルノート、スレッド形式の議論、人物、描画オブジェクト（画像、グラフ、図形、テーブルスライサー）を分けて扱います。スパークライングループは描画の隣にあるワークシート拡張リストに入っているため、このページで扱います。描画オブジェクトは `Drawing` ハンドルで、`Picture`、`Chart`、`Shape`、`Slicer` がそのサブクラスです。グラフも以下のメンバーを共有します。グラフの内容は [グラフ](/ja/workbook/charts) を参照してください。API は保存済みメタデータとメディアのバイト列を公開しますが、描画は行いません。

## スレッド形式のコメントと人物

`ws.listThreadedComments()` はファイル内の順序で平坦化したリストを返します（`ws.listThreadedComments('B2')` や `(row, col)` はそのセルのスレッドだけを返し、なければ `[]` です。Python は `list_threaded_comments(cell=None)`）。各スレッドの開始コメントの直後に返信が並びます。`ThreadedComment` は `id`（波括弧付きの GUID 文字列）、アンカー `cell`（0 始まりの `CellAddress`）、`personId`、`created` の時刻（`CivilTime`。Python は `datetime`。ファイルに値がない場合と解析できない場合は `null` で、100 分の 1 秒は切り捨てられます）、`text`、`parentId`（開始コメントでは空）、`done` の解決状態、`mentions` の範囲（JavaScript では UTF-16 コード単位、Python ではコードポイント）を持ちます。オフセットは改行を 1 文字として数えます。`.xlsx` ファイルは改行を 2 文字として数えるため、読み込みと保存で相互に変換し、改行の後ろのメンションも位置を保ちます。`wb.listPeople()` はワークブックの人物リストを読み取り、`wb.addPerson(person)` で人物を追加します（`id` と `displayName` が必須で、`userId` と `providerId` の既定は `""` です）。`ws.addThreadedComment(comment)` は、`created` に `CivilTime`（UTC として読みます）、`Date`（UTC の年月日時分秒として読みます）、`null`（固定した時計、なければ現在時刻）を、`cell` に `CellAddress` か A1 形式のセル（省略すると A1）を渡せます。Python は aware な `datetime` を UTC に変換し、naive な `datetime` と `date` は UTC として読みます。`parentId` が空か省略なら `cell` にスレッドを開始し、それ以外なら `cell` を無視して返信を追加します。`ws.updateThreadedComment(id, patch)` は `text`、`mentions`、解決状態（`done`。スレッドの開始コメントにだけ指定できます）を変更し、`ws.removeThreadedComment(id)` はコメントを削除します。開始コメントを削除するとスレッド全体を削除します。コメントやメンションが参照している人物を `wb.removePerson(id)` で削除すると `StatusCode.InvalidArgument` が、存在しない ID では `StatusCode.NotFound` が投げられます。

各スレッドは Excel の従来型ノートのスタブと同期します。`.xlsx` の保存では、このノートをプロファイルのロケールの UI 言語で、改行を CRLF にした書式なしの 1 つの run として書き、Excel が保存するときと同じくスレッドの返信を作成日時、次に ID の順に並べます。スレッド自体のテキストも改行を CRLF にして書き、返信を同じ順に並べます。日本語の文言は実測したもので、ほかの言語は Excel がその UI 言語で使う文言です。行や列を挿入または削除すると、コメントのアンカーもセルと同じ規則で移動または削除されます。従来型ノートには `ws.getComment(row, col)`、`ws.listComments()`、`ws.setComment(row, col, comment)` を使います。`comment` は `{ text, author? }` で、`author` を省略するか空にすると作成者なしとなり、`null` として読み戻されます（Python は `Comment(text)` で、`author` は `None`）。ノートの削除は `ws.setComment(row, col, null)` で行い（ノートがなければ何もしません）、`setComment` に空の `text` を渡すと、削除ではなく空のノートが書き込まれます。`ws.listComments()` は値のないセルに付いたノートも返し、`getComment()` はそのセルにノートがなければ `null`（Python は `None`）を返します。ファイルから読み込んだノートは、フォントごとに分かれた書式付きの run を保存後も保ちます。API でノートのテキストを設定すると、run は書式のないテキストに置き換わります。

`ws.getCommentVisible(row, col)` は、ノートがホバーなしで表示されているかを真偽値で返し（そのセルにノートがなければ `null`）、`ws.setCommentVisible(row, col, visible)` はノートのボックスの位置情報を保ったまま表示・非表示を切り替えます。`setCommentVisible` は、そのセルにノートがない場合は `StatusCode.NotFound` で失敗します。Python では、`get_comment_visible()` はブール値を返し、ノートがなければ `None` を返します。`set_comment_visible()` は `NotFoundError` を送出します。再保存では、各ノートのボックス（`x:Anchor`）、表示状態、コメントパーツの作成者テーブルが保持され、どのノートからも参照されていない作成者も残ります。ノートの追加、削除、表示を行うと、他のノートのボックスや表示状態をリセットせずに描画を再生成し、ボックスは行・列の編集でノートに追随します。残る各ノートは、元の `<v:shape>`（塗り、線、影、テキストボックスのスタイル、フォント、サイズ）をそのまま出力し、アンカー、表示状態、セルだけを書き換えます。新しいノートには既定の図形が付きます。

C の呼び出しは `fm_sheet_get_threaded_comment_count`、`fm_sheet_get_threaded_comment_at`、`fm_sheet_add_threaded_comment`、`fm_sheet_update_threaded_comment`、`fm_sheet_remove_threaded_comment`、`fm_workbook_get_person_count`、`fm_workbook_get_person_at`、`fm_workbook_add_person`、`fm_workbook_remove_person` です。WASM と Native Node は対応する camelCase、Python は snake_case のメソッドを使います。

## 画像のバイト列と描画アンカー {#drawing-anchors}

`formulon.getImageInfo(bytes)` は PNG、JPEG、GIF、BMP のバイト列を判定し、`ImageFormat` とピクセル寸法を返します。ワークブックは読まないため `formulon` オブジェクトにあります（Python は `formulon.get_image_info(data)`）。

`ws.listDrawings()` は、画像、グラフ、図形、グループ、コネクタなど、アンカー付きオブジェクトのハンドルを列挙し、`ws.drawing(objectId)` は 1 件を返します。ハンドルは `kind` に対応するクラスのインスタンスです。シートはオブジェクト ID ごとにハンドルを 1 つだけ保持するので、同じオブジェクトを何度引いても同じオブジェクトが返ります。種類を絞るには `ws.picture(id)`、`ws.chart(id)`、`ws.shape(id)`、`ws.slicer(id)` を使い、種類ごとの一覧は `ws.listPictures()`、`listCharts()`、`listShapes()`、`listSlicers()` で得られます。存在しない ID は `StatusCode.NotFound` を、別の種類のオブジェクトは `StatusCode.InvalidArgument` を投げます。

| メンバー | 読み取る内容・動作 |
| --- | --- |
| `drawing.getDrawingProperties()` | `DrawingProperties`。`objectId`、`kind`、`name`、`description`、`hidden`、`anchor`（`DrawingAnchor`: `kind`、`editAs`、`fromRow`、`fromCol`、`toRow`、`toCol`、4 つのオフセット、`widthEmu` / `heightEmu`。EMU は English Metric Units で、1 ポイント = 12,700 EMU）。どの種類でも同じ形です |
| `picture.getProperties()` | `PictureProperties`。`{ format, widthPx, heightPx, bytes }` で、画像のメディアのコピーです。メディアのパーツがなければ `StatusCode.NotFound` で失敗します |
| `drawing.sheet`、`objectId`、`kind` | 所属するシート、描画内でのオブジェクトの ID、種類。オブジェクトを削除したあとも読めます |
| `drawing.name` | オブジェクトの現在の名前（読むたびに取得） |

`ws.addPicture(bytes, { name, description, hidden, anchor })` は 1 セルまたは 2 セルの `anchor`（`kind`、`editAs`、`fromRow`、`fromCol`、オフセット、`toRow`、`toCol`、`widthEmu`、`heightEmu`。`kind` を省略すると 1 セルの画像）を受け取り、`Picture` を返します。`bytes` は `load` が受け付けるもの（`Uint8Array`、`ArrayBuffer`、その他のビュー）です。既存の絶対位置アンカーは `getDrawingProperties` で読み取れますが、この API から絶対位置アンカーを挿入することはできません。2 セル画像が編集に追随する方法は `editAs`（`AnchorEditAs`。省略するとアンカー自身の種類）で指定します。幅または高さが 0 の場合は、判定したピクセル寸法を EMU に変換して使います。`ws.removeDrawing(objectOrId)` は他の描画オブジェクトを残して画像、グラフ、図形、スライサーのフレームを削除し、存在しない ID では `StatusCode.NotFound` を投げます。メディアを参照するオブジェクトがなくなれば、未使用のメディアも削除されます。シートの描画の最後のオブジェクトを削除すると、行や列の削除による場合も含めて、Excel と同じく描画のパーツとシートからのリンクも削除されます。1 セルおよび 2 セルの画像アンカーは、行や列の挿入・削除に追随します。セルに合わせて移動とサイズ変更をするオブジェクトは、行や列の削除がそのすべての行、またはすべての列にかかると、Excel と同じく削除されます。そのオブジェクトだけが使っていたパーツも一緒に削除されます。対象は画像、グラフ、図形、コネクタ、グループ、フォームコントロール、OLE オブジェクトで、`.xlsx` と `.xlsb` のどちらでも同じです。オブジェクトを削除すると、そのハンドルのメンバーのうち `sheet`、`objectId`、`kind` 以外はすべて `StatusCode.NotFound` を投げます。

`update(patch)` はすべての描画ハンドル（`Picture`、`Chart`、`Shape`、`Slicer`）に共通のメンバーです。キーは `name`、`description`（`null` か空文字列で削除）、`hidden`、`anchor` で、省略したキーは変更されず、他のキーは `null` を受け付けません。アンカーはキーごとにマージされます。省略したキーは現在の値を保ち、`kind` を省略するとオブジェクトの種類を保ち、`kind` を指定するとアンカーを変換します。1 セルのアンカーへの `to*` キー、または 2 セルのアンカーへのサイズは `StatusCode.InvalidArgument` を投げます。`getDrawingProperties()` が読んだアンカーはそのまま渡し直せます。2 セルのアンカーは範囲を採用してサイズを無視し、1 セルのアンカーはサイズを採用します。スライサーの名前は描画フレームとスライサーのパーツを結ぶキーなので、`slicer.update({ name })` は `StatusCode.PreconditionFailed` を投げます。`Shape.update` と `Slicer.update` はそれぞれ固有のキーも受け取り、共通のキーを先に適用します。`setZOrder(index)` と `snapshot()` は `Picture`、`Chart`、`Shape` のメンバーで、`Slicer` には `setZOrder` があり、`snapshot` はありません。Python の `update(name=, description=, hidden=, anchor=)` はアンカーを `DrawingAnchorInput` で受け取ります（`picture.update(anchor=DrawingAnchorInput(from_row=2, from_col=0))`）。`setZOrder(index)` はオブジェクトを `ws.listDrawings()` 内の位置へ移動します。`0` が背面、最後の位置が前面です。`snapshot()` は、オブジェクトのリスト位置、要素、リレーションシップ、メディアまたはグラフのパーツを含む不透明なバージョン付きバイト列を取得します。`ws.restoreDrawing(bytes)` は同じ ID のオブジェクトを記録位置へ戻してそのハンドルを返し、`{ assignNewId: true }`（Python は `assign_new_id=True`）を指定すると新しい ID のコピーを前面へ追加します。スナップショットは別のシートへ復元することもできます。解析済みの描画が必要です。XLSB から読み込んだ描画も対象で、リーダーが取り込めずに保持された XLSB 描画では `StatusCode.IoDrawingUnparseable` になります。

C の呼び出しは `fm_get_image_info`、`fm_sheet_get_drawing_object_count`、`fm_sheet_get_drawing_object_at`、`fm_sheet_get_picture`、`fm_sheet_add_picture`、`fm_sheet_remove_drawing`、`fm_sheet_update_drawing`、`fm_sheet_set_drawing_z_order`、`fm_sheet_snapshot_drawing`、`fm_sheet_restore_drawing` です。引数にはハンドルが持つシートのインデックスとオブジェクト ID を渡します。レンダリングとヒットテストはこの API の対象外です。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='), c => c.charCodeAt(0))

console.log(formulon.getImageInfo(png)) // { format: 1, widthPx: 1, heightPx: 1 }
const picture = ws.addPicture(png, { name: 'dot', anchor: { fromRow: 0, fromCol: 0 } })
console.log(picture.getProperties().bytes.length) // 68
const snapshot = picture.snapshot()
picture.update({ anchor: { fromRow: 2 } }) // other anchor keys are kept
console.log(picture.getDrawingProperties().anchor.fromRow) // 2
ws.removeDrawing(picture)
const restored = ws.restoreDrawing(snapshot) // same id, recorded position
console.log(restored.objectId === picture.objectId, restored.getDrawingProperties().anchor.fromRow) // true 0
const copy = ws.restoreDrawing(snapshot, { assignNewId: true }) // a new object on top
console.log(copy.objectId === restored.objectId, ws.listDrawings().length) // false 2
```

```python run [Python]
import formulon
from formulon import DrawingAnchorInput, DrawingPlacementInput, Workbook

png = bytes.fromhex('89504e470d0a1a0a0000000d4948445200000001000000010804000000b51c0c020000000b4944415478da6364f80f00010501012718e3660000000049454e44ae426082')
with Workbook.create_default() as wb:
    ws = wb[0]
    print(formulon.get_image_info(png))  # ImageInfo(format=<ImageFormat.PNG: 1>, width_px=1, height_px=1)
    picture = ws.add_picture(png, DrawingPlacementInput(name='dot', anchor=DrawingAnchorInput(from_row=0, from_col=0)))
    print(len(picture.get_properties().bytes))  # 68
    snapshot = picture.snapshot()
    picture.update(anchor=DrawingAnchorInput(from_row=2))  # other anchor keys are kept
    print(picture.get_drawing_properties().anchor.from_row)  # 2
    ws.remove_drawing(picture)
    restored = ws.restore_drawing(snapshot)  # same id, recorded position
    print(restored.object_id == picture.object_id, restored.get_drawing_properties().anchor.from_row)  # True 0
    copy = ws.restore_drawing(snapshot, assign_new_id=True)  # a new object on top
    print(copy.object_id == restored.object_id, len(ws.list_drawings()))  # False 2
```

:::

画像・グラフ・図形は XLSB にシートの描画として書き出します。スライサーのフレーム、SmartArt などグラフ以外のグラフィックフレームを含む描画は関連付けません。ノートとその描画、スレッドコメント、人物はシートごとに書き出し、読み込み時にも読み取ります。ノートの書式付きの run はフォントを保ちます。リビジョン ID のないノートには、Excel が割り当てるのと同じ ID を付けます。ID は、シートのタブ位置と、そのシートのノートの中での順番から決まります。API で作ったノートはリビジョン ID を持たず、読み込んだノートを編集した場合は ID を保ちます。`wb.saveWithDiagnostics(WorkbookFormat.Xlsb)` の結果の `deferredFeatureCount`（Python は `save_with_diagnostics(format=...)` の `deferred_feature_count`）で省略を報告しますが、関連付けない描画は画像ごとではなくシートごとに 1 件と数えます。XLSB から読み込んだ描画は XLSX の描画と同じく列挙・編集できます。リーダーが取り込めない描画はバイト列のまま保持し、保存時にそのまま出力します。詳しい制限は [ファイル形式](/ja/workbook/file-formats) を参照してください。従来型ノートの本文と再生成されるコメント VML のジオメトリは Excel に近似します。

### セル内の画像 {#pictures-in-cells}

Excel の「セルに配置」のようにセルに置いた画像は、値ではなくセルの属性です。`ws.getCellPicture(row, col)`（A1 形式のアドレスも可）は `CellPicture` を返します。これは画像の `PictureProperties`（`format`、`widthPx`、`heightPx`、`bytes`）に `altText` を加えたもので、セルに画像がなければ `null` です。ファイルから読み込んだ画像も、数式が返した画像も読み取れます。`ws.setCellPicture(row, col, { bytes, altText? })` で画像を置き、`ws.setCellPicture(row, col, null)` で取り除いてセルを空にします。画像を置くと、ほかの値の書き込みと同じくセルに `#VALUE!` を書きます。そのため配列数式の範囲内のセルでは拒否され、スピルを妨げることがあり、依存する数式は再計算待ちになります。PNG と JPEG は渡したとおりに保存し、ワークブックにすでにある画像と同じバイト列は、その画像を共有します。ほかの形式や空のバイト列は `StatusCode.IoImageUnsupported`、32 MiB を超える画像は `StatusCode.SecurityResourceLimit`、空の `altText` は `StatusCode.InvalidArgument`（代替テキストがない場合は `null` を渡します）で失敗し、失敗したときセルは元のままです。Python では `get_cell_picture()` と `set_cell_picture()` で、`CellPictureInput(bytes, alt_text=None)`、読み取った `CellPicture`、`None` のいずれかを渡し、フィールド名は `bytes`、`alt_text`、`format`、`width_px`、`height_px` です。数式の中では、画像のセルはキャッシュされた `#VALUE!` として評価されます。Excel では `=A1` が画像を返し、`TYPE` が 128 を返します（[残っている差分](/ja/compatibility/edge-cases#differences-that-remain)）。

## 描画の図形

`ws.listShapes()` は、シートの描画に含まれる `xdr:sp` の図形とテキストボックス、`xdr:cxnSp` の線とコネクタ、`xdr:grpSp` のグループを、背面から順に、ハンドルとして列挙します。グループの子は列挙されません。`shape.getProperties()` は `ShapeProperties` を返し、`objectId`、`kind`（`DrawingObjectKind`）、`presetGeometry`（プリセット図形。カスタム図形やグループでは `null`）、`text`（段落を `\n` で連結）、`textBox`、`fill`（`ChartFill`）、`line`（`ChartLine`。幅は `widthPt`）、`rotationDeg` を持ちます。`fill` と `line` は、図形に固有の塗りや線がなければ `null` で、図形のスタイルの塗りや線で描かれます。どちらも `color`、`transparencyPct`、明示的な塗りなし・線なしを表す `none` を持ち、`other` はレコードで表現できない塗り（グラデーション、パターン、画像）で `true` になり、読み取り専用です。名前、説明、表示状態、アンカーは、どの種類でも `getDrawingProperties()` で読みます。

`ws.addShape(spec)` は図形を最前面に追加し、その `Shape` ハンドルを返します。描画のないシートには描画が作られ、既存の描画の内容は保持されます。`shape.update(patch)` は `patch` に指定したキーだけを適用し、図形の XML の残りはそのまま保ちます。図形のキー（`presetGeometry`、`text`、`textBox`、`fill`、`line`、`rotationDeg`）と、`update` の共通キー（先に適用されます）を受け取ります。`fill` と `line` はグラフと同じ塗り・線のパッチ（`{ color, transparencyPct, none }`。線は `widthPt` と `dash` も）で、グラフの系列と同じようにマージされます。`ws.removeDrawing(shape)` は図形、コネクタ、グループを子ごと削除します。更新で省略したキーは適用されません。`fill: null` または `line: null` は図形に固有の塗りや線を削除し、ほかのキーは `null` を受け付けません。未知のキーは `TypeError` で、`objectId` と `kind` は無視されるので、`getProperties()` で読んだ値をそのまま渡し直せます。挿入は `DrawingPlacementInput` の共通キー（`name`、`description`、`hidden`、`anchor`）を受け取ります。`anchor` は `kind` で指定しない限り 2 セルで、`to*` の範囲か 0 でないサイズが必要で、絶対位置にはなりません。`presetGeometry` の既定は `rect`、`name` の既定は `Shape <id>` です。線やコネクタのジオメトリを `presetGeometry` に指定するとコネクタになり、テキストは持てず、直線コネクタは幅または高さが 0 でもかまいません。`fill` や `line` を省略するか `null` にすると、図形はスタイルの塗りや線で描かれ、`none: true` で明示的な塗りなし・線なしになります。レコードで表現できない図形は `other` の塗りや空のフィールドで列挙され、保存してもそのまま通過します。図形は画像と同様に行・列の編集に追随します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const shape = ws.addShape({
  anchor: { fromRow: 1, fromCol: 1, toRow: 4, toCol: 4 },
  presetGeometry: 'roundRect',
  text: 'Review',
  fill: { color: '#FFF2CC' },
})
shape.update({ text: 'Approved', rotationDeg: 0 })
const props = shape.getProperties()
console.log(props.text, props.fill.color.argb.toString(16)) // Approved fffff2cc
```

```python run [Python]
from formulon import ChartFill, DrawingAnchorInput, ShapeInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    shape = ws.add_shape(ShapeInput(
        anchor=DrawingAnchorInput(from_row=1, from_col=1, to_row=4, to_col=4),
        preset_geometry="roundRect",
        text="Review",
        fill=ChartFill(color="#FFF2CC"),
    ))
    shape.update(text="Approved", rotation_deg=0)
    props = shape.get_properties()
    print(props.text, hex(props.fill.color.argb))  # Approved 0xfffff2cc
```

:::

図形の色は入力では `'#RRGGBB'` 文字列か `Color`、読み出しでは `Color` です。更新で省略したキーは変更されません。

Python は `add_shape()` に `ShapeInput` を、`shape.update()` にキーワード引数（`preset_geometry`、`fill`、`line`、`anchor` など。既定値は `UNCHANGED` で、`fill=None` は図形に固有の塗りを削除します）を渡し、`list_shapes()` は `Shape` ハンドルのリストを返します。`shape.get_properties()` は `ShapeProperties` を返します。C の呼び出しは `fm_sheet_get_drawing_object_count` と `_at`（全種類の列挙）、`fm_sheet_get_shape`、`fm_sheet_add_shape`（`fm_drawing_anchor_t` を埋め込んだ `fm_shape_spec_t`）、`fm_sheet_update_shape`（`fm_shape_patch_t`）、共通フィールド用の `fm_sheet_update_drawing`、`fm_sheet_remove_drawing` で、読み出しのレコードは `fm_shape_info_t` です。

## テーブルスライサー

`ws.listSlicers()` は、シートが持つテーブルスライサーのハンドルを列挙し、`slicer.getProperties()` は `SlicerProperties` を返します。これは `caption`、スライサーキャッシュ（`cacheName`）、`tableName` と `columnName`、`styleName`（スタイルがなければ `null`）、`columnCount`、`rowHeightPt`（ポイント）、`sortOrder`（`SlicerSortOrder`）、`crossFilter`（`SlicerCrossFilter`）、そしてシートの描画内のフレームの ID である `objectId` を持ちます。名前とアンカーは `getDrawingProperties()` で読みます。スライサーはこの `objectId` で指定し、`ws.slicer(objectId)` がハンドルを返します。選択状態はスライサーではなくテーブルの AutoFilter に保存されます。ピボットキャッシュに接続したスライサーは、保存時にそのまま通過し、列挙されません。

`ws.addSlicer(table, column, spec)` は、テーブル（`Table`、テーブル名、またはワークブック全体で数えたテーブル番号。`wb.listTables()` を参照）の列に対するスライサーを作成し、その `Slicer` ハンドルを返します。`column` は 0 始まりの位置か列名（大文字小文字を区別しません）です。テーブルは別のシートにあってもかまいません。スライサーとキャッシュのパーツ、リレーションシップ、コンテンツタイプ、`Slicer_*` の定義名、描画フレームがまとめて作られます。`spec` には 2 セルの `anchor`（`fromRow`、`fromCol`、`toRow`、`toCol`、または 0 でないサイズ。オフセットは省略でき、既定は 0 です）が必要で、`name` と `caption` の既定は列名、`rowHeightPt` の既定は 19 ポイント、`columnCount` の既定は 1 です。`slicer.update(patch)` はキャプション、`styleName`（`null` で削除）、項目の列数（`columnCount`）、行の高さ（`rowHeightPt`）、並べ替え順、クロスフィルターを変更し、`update` の共通キー（`description`、`hidden`、`anchor`）も受け取りますが、名前は変更できません。パッチの `objectId`、`cacheName`、`tableName`、`columnName` は無視されるので、`getProperties()` のレコードをそのまま渡し直せます。未知のキーは `TypeError` で、`styleName` と `description` 以外のキーの `null` も `TypeError` です。空の `styleName` は `StatusCode.InvalidArgument` です。`ws.removeDrawing(slicer)` はスライサーをフレームごと削除し、それを使うスライサーがなくなればキャッシュも削除します。最後の描画オブジェクトだった場合は、シートの描画も削除します。テーブルやシートの削除、スライサーのフレームの下にある行・列の削除でも、それに結び付いたスライサーが同じように削除されます。読み込んだスライサーは、すべてのパーツとともに再保存で保持され、フレームは行・列の編集に追随します。`.xlsx` から読み込んだテーブルスライサーは `.xlsb` に書き出されず、`deferredFeatureCount` に計上されます。

Python では `list_slicers()`、`add_slicer(table, column, SlicerInput(...))`（`anchor` は必須の `DrawingAnchorInput` です）、`slicer.update()`、`remove_drawing()` を使います。C の呼び出しは `fm_sheet_get_slicer`、`fm_sheet_add_slicer`（`fm_slicer_spec_t`）、`fm_sheet_update_slicer`（`fm_slicer_patch_t`）、`fm_sheet_remove_drawing` で、読み出しのレコードは `fm_slicer_info_t` です。スライサーは `fm_sheet_get_drawing_object_count` と `_at` で列挙します。

## スパークライングループ

`ws.listSparklineGroups()` は、シートのワークシート拡張リストにある `x14:sparklineGroups` を、文書内の順序で列挙します。`SparklineGroup` は、`type`（`SparklineType`: `Line`、`Column`、`Stacked`）、系列・負の値・軸・マーカー・先頭・末尾・最高・最低の各色、対応する `markers`、`high`、`low`、`first`、`last`、`negative` の切り替え、`displayXAxis`、`displayHidden`、軸のスケール（`minAxisType`、`maxAxisType`、`manualMin`、`manualMax`）、日付軸（`dateAxis`、`dateAxisRange`）、`lineWidthPt`（線の太さ。単位はポイント）、`emptyCellsAs`（`BlanksAs` の `Zero`、`Gap`、`Span`。属性がなければ `Zero`）、`sparklines` を持ちます。各 `Sparkline` は、データの `source`（`SheetRect`。保存された範囲のテキストを解析できない場合は `null` で、往復のために保存テキストは保持されます）と、それを表示する `location` セル（`CellAddress`）です。入力では `source` に `SheetRect` かシート修飾付きの A1 形式の範囲（修飾のないものは受け取るシートで解決されます）、`location` に `CellAddress` か A1 形式のセルを渡します。`dateAxisRange` は `SheetRect` で、グループに日付範囲がない場合や保存テキストを解析できない場合は `null` です。入力は `SheetRect`、A1 形式の範囲、`null` を受け取ります。`addSparklineGroup` と `updateSparklineGroup` は、1 つの参照または定義名でない `source` や `dateAxisRange`（和集合、構造化参照、式、シート修飾付きの `#REF!`）を、Excel がそのようなブックを拒否するのと同じく `StatusCode.InvalidArgument` で拒否します。3-D 参照とブックをまたぐ範囲は受け付け、`#REF!` は参照元のないスパークラインとして保存します。`kind` が `ColorKind.None` の色は未設定で、境界値が設定されていない `manualMin` / `manualMax` は `null` です。

`ws.addSparklineGroup(spec)` はグループを末尾に追加してその ID（`SparklineGroupId`）を返します。`spec.sparklines` には 1 つ以上のスパークラインが必要で、省略した他のフィールドは新規の折れ線グループの既定値になります。`ws.updateSparklineGroup(group, patch)` は部分更新です（`group` は ID か位置）。省略したキーは値が保たれ、`null` で消去できるのは `manualMin`、`manualMax`、`dateAxisRange` と 8 つの色だけで（ほかのキーは `TypeError`）、`listSparklineGroups()` のレコードをそのまま渡し直せます。モデル化された属性、色、日付範囲を書き換え、グループのスパークラインと、モデル化されていない属性や子要素（`uid`、未知の拡張）を保持します。`rightToLeft` は最初の点を右端に描く設定で、`.xlsx` と `.xlsb` で読み書きします。`spec.sparklines` を指定するとグループのスパークラインを置き換えます（空にはできず、省略すると保持されます）。`ws.removeSparklineGroup(group)` はグループを削除します。グループの `id` は不透明で、ワークブックを開いている間は、追加や削除、行の移動があっても有効で、読み込みのたびに振り直されます。数値は位置で、グループを追加・削除すると後ろの番号がずれます。未知の ID は `StatusCode.NotFound` を投げます。Python では `list_sparkline_groups()`、`add_sparkline_group()`、`update_sparkline_group()`（キーワード専用で既定値は `UNCHANGED`）、`remove_sparkline_group()` を使います。C の呼び出しは `fm_sheet_get_sparkline_group_count`、`fm_sheet_get_sparkline_group_at`、`fm_sheet_get_sparkline_group`（ID で取得）、`fm_sheet_get_sparkline_at`、`fm_sheet_add_sparkline_group`、`fm_sheet_update_sparkline_group`（`items` 引数がスパークラインを置き換え、`NULL` なら保持します）、`fm_sheet_remove_sparkline_group` です。スパークラインの `source` とグループの `dateAxisRange` は、Excel と同じく 1 つの参照か定義済みの名前です。3-D の範囲、別のブックの範囲、`#REF!` は受け付け、和集合、構造化参照、式は `StatusCode.InvalidArgument` で失敗します。`null`、空の文字列、`#REF!` はデータ範囲のないスパークラインとして保存します。スパークライングループは `.xlsb` にも書き出されます。`.xlsx` から読んだグループで、データ範囲が `.xlsb` に保存できない形のものがあると、保存は `StatusCode.IoFeatureNotWritable` で失敗します。
