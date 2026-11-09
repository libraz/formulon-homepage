---
description: セルのメモ、スレッド形式のコメント、画像、図形、テーブルのスライサー、スパークライングループを、画像データやアンカーも含めて扱う方法です。
---

# コメントと画像

ワークブックモデルは、セルノート、スレッド形式の議論、人物、描画オブジェクト（画像、グラフ、図形、テーブルスライサー）を分けて扱います。スパークライングループは描画の隣にあるワークシート拡張リストに入っているため、このページで扱います。描画オブジェクトは `Drawing` ハンドルで、`Picture`、`Chart`、`Shape`、`Slicer` がそのサブクラスです。グラフも以下のメンバーを共有します。グラフの内容は[グラフ](/ja/workbook/charts)を参照してください。API は保存済みメタデータとメディアのバイト列を公開しますが、描画は行いません。

## スレッド形式のコメントと人物

`ws.listThreadedComments()` はファイル内の順序で平坦化したリストを返します（`ws.listThreadedComments('B2')` や `(row, col)` はそのセルのスレッドだけを返し、なければ `[]` です。Python は `list_threaded_comments(cell=None)`）。各スレッドの開始コメントの直後に返信が並びます。`ThreadedComment` は `id`（波括弧付きの GUID 文字列）、アンカー `cell`（0 始まりの `CellAddress`）、`personId`、`created` の時刻（`CivilTime`。Python は `datetime`。ファイルに値がない場合と解析できない場合は `null` で、100 分の 1 秒は切り捨てられます）、`text`、`parentId`（開始コメントでは空）、`done` の解決状態、UTF-16 単位の `mentions` の範囲を持ちます。`wb.listPeople()` はワークブックの人物リストを読み取り、`wb.addPerson(person)` で人物を追加します（`id` と `displayName` が必須で、`userId` と `providerId` の既定は `""` です）。`ws.addThreadedComment(comment)` は、`created` に `CivilTime`、`Date`（ローカルの年月日時分秒として読みます）、`null` を、`cell` に `CellAddress` か A1 形式のセル（省略すると A1）を渡せます。`parentId` が空か省略なら `cell` にスレッドを開始し、それ以外なら `cell` を無視して返信を追加します。`ws.updateThreadedComment(id, patch)` は `text`、`mentions`、解決状態（`done`。スレッドの開始コメントにだけ指定できます）を変更し、`ws.removeThreadedComment(id)` はコメントを削除します。開始コメントを削除するとスレッド全体を削除します。コメントやメンションが参照している人物を `wb.removePerson(id)` で削除すると `StatusCode.ThreadedCommentInvalid` が、存在しない ID では `StatusCode.NotFound` が投げられます。

各スレッドは Excel の従来型ノートのスタブと同期します。行や列を挿入または削除すると、コメントのアンカーもセルと同じ規則で移動または削除されます。従来型ノートには `ws.getComment(row, col)`、`ws.listComments()`、`ws.setComment(row, col, comment)` を使います。`comment` は `{ text, author? }` で、`author` を省略すると `''` です（Python は `Comment(text, author="")`）。ノートの削除は `ws.removeComment(row, col)` で行い、`setComment` に空の `text` を渡すと、削除ではなく空のノートが書き込まれます。`ws.listComments()` は値のないセルに付いたノートも返し、`getComment()` はそのセルにノートがなければ `null`（Python は `None`）を返します。

`ws.getCommentVisible(row, col)` は、ノートがホバーなしで表示されているかを真偽値で返し（そのセルにノートがなければ `null`）、`ws.setCommentVisible(row, col, visible)` はノートのボックスの位置情報を保ったまま表示・非表示を切り替えます。`setCommentVisible` は、そのセルにノートがない場合は `StatusCode.NotFound` で失敗します。Python では、`get_comment_visible()` はブール値を返し、ノートがなければ `None` を返します。`set_comment_visible()` は `NotFoundError` を送出します。再保存では、各ノートのボックス（`x:Anchor`）、表示状態、コメントパーツの作成者テーブルが保持され、どのノートからも参照されていない作成者も残ります。ノートの追加、削除、表示を行うと、他のノートのボックスや表示状態をリセットせずに描画を再生成し、ボックスは行・列の編集でノートに追随します。残る各ノートは、元の `<v:shape>`（塗り、線、影、テキストボックスのスタイル、フォント、サイズ）をそのまま出力し、アンカー、表示状態、セルだけを書き換えます。新しいノートには既定の図形が付きます。

C の呼び出しは `fm_sheet_get_threaded_comment_count`、`fm_sheet_get_threaded_comment_at`、`fm_sheet_add_threaded_comment`、`fm_sheet_update_threaded_comment`、`fm_sheet_remove_threaded_comment`、`fm_workbook_get_person_count`、`fm_workbook_get_person_at`、`fm_workbook_add_person`、`fm_workbook_remove_person` です。WASM と Native Node は対応する camelCase、Python は snake_case のメソッドを使います。

## 画像のバイト列と描画アンカー {#drawing-anchors}

`formulon.getImageInfo(bytes)` は PNG、JPEG、GIF、BMP のバイト列を判定し、`ImageFormat` とピクセル寸法を返します。ワークブックは読まないため `formulon` オブジェクトにあります（Python は `formulon.get_image_info(data)`）。

`ws.listDrawings()` は、画像、グラフ、図形、グループ、コネクタなど、アンカー付きオブジェクトのハンドルを列挙し、`ws.drawing(objectId)` は 1 件を返します。ハンドルは `kind` に対応するクラスのインスタンスです。シートはオブジェクト ID ごとにハンドルを 1 つだけ保持するので、同じオブジェクトを何度引いても同じオブジェクトが返ります。種類を絞るには `ws.picture(id)`、`ws.chart(id)`、`ws.shape(id)`、`ws.slicer(id)` を使い、種類ごとの一覧は `ws.listPictures()`、`listCharts()`、`listShapes()`、`listSlicers()` で得られます。存在しない ID は `StatusCode.NotFound` を、別の種類のオブジェクトは `StatusCode.InvalidArgument` を投げます。

| メンバー | 読み取る内容・動作 |
| --- | --- |
| `drawing.getDrawingProperties()` | `DrawingProperties`。`objectId`、`kind`、アンカー種別、`AnchorEditAs`、セル座標、EMU（English Metric Units。1 ポイント = 12,700 EMU）単位のオフセットと寸法、`name`、`description`、`mediaPath`、`imageFormat` |
| `picture.getProperties()` | `PictureProperties`。`{ format, widthPx, heightPx, bytes }` で、画像のメディアのコピーです。メディアのパーツがなければ `StatusCode.NotFound` で失敗します |
| `drawing.sheet`、`objectId`、`kind` | 所属するシート、描画内でのオブジェクトの ID、種類。オブジェクトを削除したあとも読めます |

`ws.addPicture(bytes, { name, description, anchor })` は 1 セルまたは 2 セルの `anchor`（`anchorKind`、`editAs`、`row`、`col`、オフセット、`widthEmu`、`heightEmu`）を受け取り、`Picture` を返します。既存の絶対位置アンカーは `getDrawingProperties` で読み取れますが、この API から絶対位置アンカーを挿入することはできません。2 セル画像が編集に追随する方法は `AnchorEditAs` で指定します。幅または高さが 0 の場合は、判定したピクセル寸法を EMU に変換して使います。`ws.removeDrawing(objectOrId)` は他の描画オブジェクトを残して画像、グラフ、図形、スライサーのフレームを削除し、存在しない ID では `StatusCode.NotFound` を投げます。メディアを参照するオブジェクトがなくなれば、未使用のメディアも削除されます。1 セルおよび 2 セルの画像アンカーは、行や列の挿入・削除に追随します。オブジェクトを削除すると、そのハンドルのメンバーのうち `sheet`、`objectId`、`kind` 以外はすべて `StatusCode.NotFound` を投げます。

`rename(name)`、`setAnchor(anchor)`、`setZOrder(index)`、`snapshot()` は `Picture` と `Chart` のメンバーです。`Shape` にも `rename`、`setZOrder`、`snapshot` があり（アンカーの変更は `shape.update` で行います）、`Slicer` には `setZOrder` があります。スライサーに `rename` と `snapshot` はありません。スライサーの名前は描画フレームとスライサーのパーツを結ぶキーなので、変更できないためです。Python ではアンカーを `DrawingAnchor` で渡します（`picture.set_anchor(DrawingAnchor(row=2, col=0))`）。`setAnchor` は、ID、名前、その他の要素（画像ならクロップ、回転、反転）を保ったままオブジェクトを移動・サイズ変更します。1 セルまたは 2 セルの配置に対応し、幅または高さが 0 の場合は現在のサイズを保ちます。`setZOrder(index)` はオブジェクトを `ws.listDrawings()` 内の位置へ移動します。`0` が背面、最後の位置が前面です。`snapshot()` は、オブジェクトのリスト位置、要素、リレーションシップ、メディアまたはグラフのパーツを含む不透明なバージョン付きバイト列を取得します。`ws.restoreDrawing(bytes)` は同じ ID のオブジェクトを記録位置へ戻してそのハンドルを返し、`{ newId: true }` を指定すると新しい ID のコピーを前面へ追加します。スナップショットは別のシートへ復元することもできます。解析済みの描画が必要です。XLSB から読み込んだ描画も対象で、リーダーが取り込めずに保持された XLSB 描画では `StatusCode.IoDrawingUnparseable` になります。

C の呼び出しは `fm_get_image_info`、`fm_sheet_get_drawing_object_count`、`fm_sheet_get_drawing_object_at`、`fm_sheet_get_picture`、`fm_sheet_add_picture`、`fm_sheet_remove_drawing`、`fm_sheet_set_drawing_anchor`、`fm_sheet_set_drawing_z_order`、`fm_sheet_snapshot_drawing`、`fm_sheet_restore_drawing` です。引数にはハンドルが持つシートのインデックスとオブジェクト ID を渡します。レンダリングとヒットテストはこの API の対象外です。

::: code-group

```js [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='), c => c.charCodeAt(0))

console.log(formulon.getImageInfo(png)) // { format: 1, widthPx: 1, heightPx: 1 }
const picture = ws.addPicture(png, { name: 'dot', anchor: { row: 0, col: 0 } })
console.log(ws.listDrawings().map((d) => d.getDrawingProperties().name))
console.log(picture.getProperties().bytes.length)
const snapshot = picture.snapshot()
picture.setAnchor({ row: 2, col: 0 })
picture.setZOrder(0)
ws.removeDrawing(picture)
const restored = ws.restoreDrawing(snapshot) // same id, same position
ws.removeDrawing(restored)
console.log(ws.listThreadedComments().length, wb.listPeople().length) // 0 0
```

```python [Python]
import formulon
from formulon import DrawingAnchor, Workbook

png = bytes.fromhex('89504e470d0a1a0a0000000d4948445200000001000000010804000000b51c0c020000000b4944415478da6364f80f00010501012718e3660000000049454e44ae426082')
with Workbook.create_default() as wb:
    ws = wb[0]
    print(formulon.get_image_info(png))
    picture = ws.add_picture(png, name='dot', anchor=DrawingAnchor(row=0, col=0))
    print([d.get_drawing_properties().name for d in ws.list_drawings()])
    print(len(picture.get_properties().bytes))
    snapshot = picture.snapshot()
    picture.set_anchor(DrawingAnchor(row=2, col=0))
    picture.set_z_order(0)
    ws.remove_drawing(picture)
    restored = ws.restore_drawing(snapshot)
    ws.remove_drawing(restored)
    print(len(ws.list_threaded_comments()), len(wb.list_people()))
```

:::

画像・グラフ・図形は XLSB にシートの描画として書き出します。スライサーのフレーム、SmartArt などグラフ以外のグラフィックフレームを含む描画は関連付けません。従来型ノートとスレッドコメントは省略します。`wb.saveWithDiagnostics(WorkbookFormat.Xlsb)` の結果の `deferredFeatureCount`（Python は `save_with_diagnostics(format=...)` の `deferred_feature_count`）で省略を報告しますが、関連付けない描画は画像ごとではなくシートごとに 1 件と数えます。XLSB から読み込んだ描画は XLSX の描画と同じく列挙・編集できます。リーダーが取り込めない描画はバイト列のまま保持し、保存時にそのまま出力します。詳しい制限は [ファイル形式](/ja/workbook/file-formats) を参照してください。従来型ノートの本文と再生成されるコメント VML のジオメトリは Excel に近似します。

## 描画の図形

`ws.listShapes()` は、シートの描画に含まれる `xdr:sp` の図形とテキストボックス、`xdr:cxnSp` の線とコネクタ、`xdr:grpSp` のグループを、背面から順に、ハンドルとして列挙します。グループの子は列挙されません。`shape.getProperties()` は `ShapeProperties` を返し、`objectId`、`kind`（`DrawingObjectKind`）、`getDrawingProperties` と同じ形式で読むアンカーのフィールド、`name`、`presetGeometry`（プリセット図形。カスタム図形やグループでは空）、`text`（段落を `\n` で連結）、`textBox`、`fillKind` と `lineKind`（`ShapePaint`）、`fillColor` と `lineColor`（種別が `Solid` のとき `Color`、それ以外は `null`）、`lineWidthEmu`（幅がなければ 0）、60000 分の 1 度単位の `rotation`、`hidden` を持ちます。

`ws.addShape(spec)` は図形を最前面に追加し、その `Shape` ハンドルを返します。描画のないシートには描画が作られ、既存の描画の内容は保持されます。`shape.update(patch)` は `patch` に指定したキーだけを適用し、図形の XML の残りはそのまま保ちます。`ws.removeDrawing(shape)` は図形、コネクタ、グループを子ごと削除します。更新で省略したキーは適用されません。`fillKind` と `lineKind` は `null`（変更なし）も受け付けるので、`getProperties()` で読んだ値をそのまま渡し直せます。それ以外のキーの `null`、未知のキー、`anchorKind` を伴わないアンカーのキー（`editAs`、`from*`、`to*`、`widthEmu`、`heightEmu`）は `TypeError` です。`objectId` と `kind` は無視されます。挿入には `anchorKind` が必要で、`presetGeometry` の既定は `rect`、`name` の既定は `Shape <id>` です。線やコネクタのジオメトリを `presetGeometry` に指定するとコネクタになり、テキストは持てません。`anchorKind` を指定するとアンカー全体（`editAs`、`from*`、`to*`、`widthEmu`、`heightEmu`）が適用され、更新ではアンカー種別を変更できません。入力の `fillKind` と `lineKind` は `Solid` か `None` にする必要があります。レコードで表現できない図形は `ShapePaint.Other` または空のフィールドで列挙され、保存してもそのまま通過します。図形は画像と同様に行・列の編集に追随します。

::: code-group

```js [JavaScript]
import createFormulon, { AnchorKind, ShapePaint } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const shape = ws.addShape({
  anchorKind: AnchorKind.TwoCell,
  fromRow: 1, fromCol: 1, toRow: 4, toCol: 4,
  presetGeometry: 'roundRect',
  text: 'Review',
  fillKind: ShapePaint.Solid, fillColor: '#FFF2CC',
})
shape.update({ text: 'Approved', rotationDeg: 0 })
const props = shape.getProperties()
console.log(props.text, props.fillColor.rgb.toString(16)) // Approved fffff2cc
```

```python [Python]
from formulon import AnchorKind, ShapePaint, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    shape = ws.add_shape(
        anchor_kind=AnchorKind.TWO_CELL,
        from_row=1, from_col=1, to_row=4, to_col=4,
        preset_geometry="roundRect",
        text="Review",
        fill_kind=ShapePaint.SOLID, fill_color="#FFF2CC",
    )
    shape.update(text="Approved", rotation_deg=0)
    props = shape.get_properties()
    print(props.text, hex(props.fill_color.rgb))  # Approved 0xfffff2cc
```

:::

図形の色は入力では `'#RRGGBB'` 文字列か `Color`、読み出しでは `Color` です。更新で `fillColor`、`lineColor`、`fillKind`、`lineKind` を `null` にするとその塗りを消去し、省略したキーは変更されません。

Python では `add_shape()` と `shape.update()` に同じフィールドをキーワード引数（`anchor_kind`、`from_row`、`preset_geometry`、`fill_kind`、`fill_color` など。`update()` の引数の既定値は `UNCHANGED` で、`None` は `fill_kind`、`line_kind`、`fill_color`、`line_color` を消去します）で渡し、`list_shapes()` は `Shape` ハンドルのリストを返します。`shape.get_properties()` は `ShapeProperties` を返します。C の呼び出しは `fm_sheet_get_shape_count`、`fm_sheet_get_shape_at`、`fm_sheet_add_shape`、`fm_sheet_update_shape`、`fm_sheet_remove_shape` で、読み出しのレコードは `fm_shape_info_t`、`fm_sheet_add_shape` と `fm_sheet_update_shape` が受け取るのは `fm_shape_patch_t` です。

## テーブルスライサー

`ws.listSlicers()` は、シートが持つテーブルスライサーのハンドルを列挙し、`slicer.getProperties()` は `SlicerProperties` を返します。これは `name`、`caption`、スライサーキャッシュ（`cacheName`）、`tableName` と `columnName`、`style`、`columnCount`、`rowHeightEmu`、`sortOrder`（`SlicerSortOrder`）、`crossFilter`（`SlicerCrossFilter`）、アンカー、そしてシートの描画内のフレームの ID である `objectId` を持ちます。スライサーはこの `objectId` で指定し、`ws.slicer(objectId)` がハンドルを返します。選択状態はスライサーではなくテーブルの AutoFilter に保存されます。ピボットキャッシュに接続したスライサーは、保存時にそのまま通過し、列挙されません。

`ws.addSlicer(table, column, spec)` は、ワークブック全体で数えたテーブル番号（`wb.listTables()` を参照）の 0 始まりの列に対するスライサーを作成し、その `Slicer` ハンドルを返します。テーブルは別のシートにあってもかまいません。スライサーとキャッシュのパーツ、リレーションシップ、コンテンツタイプ、`Slicer_*` の定義名、描画フレームがまとめて作られます。`spec` には 2 セルアンカーの `fromRow`、`fromCol`、`toRow`、`toCol` が必要で（4 つのオフセットは省略でき、既定は 0 です）、`name` と `caption` の既定は列名、`rowHeightEmu` の既定は 241300 EMU、`columnCount` の既定は 1 です。`slicer.update(patch)` はキャプション、スタイル（`null` で削除）、項目の列数、行の高さ、並べ替え順、クロスフィルター、アンカーを変更しますが、名前は変更できません。パッチの `name`、`objectId`、`cacheName`、`tableName`、`columnName`、`anchorKind` は無視されるので、`getProperties()` のレコードをそのまま渡し直せます。未知のキーは `TypeError`、`style` 以外のキーの `null` は `StatusCode.InvalidArgument` です。`ws.removeDrawing(slicer)` はスライサーをフレームごと削除し、それを使うスライサーがなくなればキャッシュも削除します。最後の描画オブジェクトだった場合は、シートの描画も削除します。テーブルやシートの削除、スライサーのフレームの下にある行・列の削除でも、それに結び付いたスライサーが同じように削除されます。読み込んだスライサーは、すべてのパーツとともに再保存で保持され、フレームは行・列の編集に追随します。`.xlsx` から読み込んだテーブルスライサーは `.xlsb` に書き出されず、`deferredFeatureCount` に計上されます。

Python では `list_slicers()`、`add_slicer(table, column, SlicerInput(...))`（アンカーは必須の `from_row`、`from_col`、`to_row`、`to_col` です）、`slicer.update()`、`remove_drawing()` を使います。C の呼び出しは `fm_sheet_get_slicer_count`、`fm_sheet_get_slicer_at`、`fm_sheet_add_slicer`、`fm_sheet_update_slicer`、`fm_sheet_remove_slicer` で、読み出しのレコードは `fm_slicer_info_t`、追加と更新は `fm_slicer_patch_t` です。

## スパークライングループ

`ws.listSparklineGroups()` は、シートのワークシート拡張リストにある `x14:sparklineGroups` を、文書内の順序で列挙します。`SparklineGroup` は、`type`（`SparklineType`: `Line`、`Column`、`Stacked`）、系列・負の値・軸・マーカー・先頭・末尾・最高・最低の各色、対応する `markers`、`high`、`low`、`first`、`last`、`negative` の切り替え、`displayXAxis`、`displayHidden`、軸のスケール（`minAxisType`、`maxAxisType`、`manualMin`、`manualMax`）、日付軸（`dateAxis`、`dateAxisRange`）、`lineWeight`、`emptyCellsAs`（`BlanksAs` の `Zero`、`Gap`、`Span`。属性がなければ `Zero`）、`sparklines` を持ちます。各 `Sparkline` は、データの `source`（`SheetRect`。保存された範囲のテキストを解析できない場合は `null` で、往復のために保存テキストは保持されます）と、それを表示する `location` セル（`CellAddress`）です。入力では `source` に `SheetRect` かシート修飾付きの A1 形式の範囲（修飾のないものは受け取るシートで解決されます）、`location` に `CellAddress` か A1 形式のセルを渡します。`dateAxisRange` は `SheetRect` で、グループに日付範囲がない場合や保存テキストを解析できない場合は `null` です。入力は `SheetRect`、A1 形式の範囲、`null` を受け取ります。`kind` が `ColorKind.None` の色は未設定で、境界値が設定されていない `manualMin` / `manualMax` は `null` です。

`ws.addSparklineGroup(spec)` はグループを末尾に追加してそのインデックスを返します。`spec.sparklines` には 1 つ以上のスパークラインが必要で、省略した他のフィールドは新規の折れ線グループの既定値になります。`ws.updateSparklineGroup(index, patch)` は部分更新です。省略したキーは値が保たれ、`null` で消去できるのは `manualMin`、`manualMax`、`dateAxisRange` だけで、`listSparklineGroups()` のレコードをそのまま渡し直せます。モデル化された属性、色、日付範囲を書き換え、グループのスパークラインと、モデル化されていない属性や子要素（`rightToLeft`、`uid`、未知の拡張）を保持します。`spec.sparklines` を指定するとグループのスパークラインを置き換えます（空にはできず、省略すると保持されます）。`ws.removeSparklineGroup(index)` はグループを削除します。グループは位置で指定し、追加や削除をすると後ろの番号がずれます。Python では `list_sparkline_groups()`、`add_sparkline_group()`、`update_sparkline_group()`（キーワード専用で既定値は `UNCHANGED`）、`remove_sparkline_group()` を使います。C の呼び出しは `fm_sheet_get_sparkline_group_count`、`fm_sheet_get_sparkline_group_at`、`fm_sheet_get_sparkline_at`、`fm_sheet_add_sparkline_group`、`fm_sheet_update_sparkline_group`（`items` 引数がスパークラインを置き換え、`NULL` なら保持します）、`fm_sheet_remove_sparkline_group` です。スパークライングループは `.xlsb` にも書き出されますが、参照をエンコードできないグループは書き出されず、`deferredFeatureCount` に計上されます。
