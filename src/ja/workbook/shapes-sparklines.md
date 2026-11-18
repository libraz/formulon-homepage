---
description: ワークシート上の図形、テキストボックス、コネクタの描画と編集、テーブルスライサーの作成、スパークライングループの管理を扱う方法です。
---

# 図形・スライサー・スパークライン

図形、テーブルスライサー、スパークライングループは、画像やグラフの隣に置かれるワークシート上のオブジェクトで、セルの値を持ちません。このページでは、それぞれのハンドルとメンバーを説明します。描画に共通するメンバーと画像のバイト列は [コメントと画像](/ja/workbook/comments-images) を参照してください。

## 描画の図形 {#drawing-shapes}

`ws.listShapes()` は、シートの描画に含まれる `xdr:sp` の図形とテキストボックス、`xdr:cxnSp` の線とコネクタ、`xdr:grpSp` のグループを、背面から順に、ハンドルとして列挙します。グループの子は列挙されません。`shape.getProperties()` は `ShapeProperties` を返し、`objectId`、`kind`（`DrawingObjectKind`）、`presetGeometry`（プリセット図形。カスタム図形やグループでは `null`）、`text`（段落を `\n` で連結）、`textBox`、`fill`（`ChartFill`）、`line`（`ChartLine`。幅は `widthPt`）、`rotationDeg`、`flipH` と `flipV`、`adjustValues`、`textVert`、`startConnection` と `endConnection` を持ちます。回転は保存されている値のまま読むので、360 は 360、-90 は -90 と読みます。Excel の反転コマンドは反転のフラグを切り替え、回転を (360 − r) mod 360 にします。`adjustValues` は、図形が指定する調整ハンドル（`adj` など）の名前から DrawingML の生の値への対応で、なければ `{}` です。プリセットが定義する調整ハンドルだけを 1 回ずつ並べるので、保存で残るものと一致します。それ以外の調整ハンドルは保存時に省かれます。`textVert` は `ShapeTextVert`（`Horz`、`Vert`、`Vert270`、`EaVert`、`WordArtVert`、`WordArtVertRtl`、`MongolianVert`）で、図形が指定していなければ `null` になり、Excel は横書きで描きます。コネクタの `startConnection` と `endConnection` は `{ objectId, siteIndex }` で、その端が接続している同じ描画内の図形と、0 から数えた接続ポイントを表します。接続していない端や、コネクタ以外のオブジェクトでは `null` です。`fill` と `line` は、図形に固有の塗りや線がなければ `null` で、図形のスタイルの塗りや線で描かれます。どちらも[グラフの塗りと線のレコード](/ja/workbook/charts#paint)で、変換と Excel が描く色を含む `DrawingColor` として読む `color`、`transparencyPct`、明示的な塗りなし・線なしを表す `none` を持ち、線は端の飾りも持ちます。`other` はレコードで表現できない塗り（グラデーション、パターン、画像）で `true` になり、読み取り専用です。名前、説明、表示状態、アンカーは、どの種類でも `getDrawingProperties()` で読みます。

`ws.addShape(spec)` は図形を最前面に追加し、その `Shape` ハンドルを返します。描画のないシートには描画が作られ、既存の描画の内容は保持されます。`shape.update(patch)` は `patch` に指定したキーだけを適用し、図形の XML の残りはそのまま保ちます。図形のキー（`presetGeometry`、`text`、`textBox`、`fill`、`line`、`rotationDeg`、`flipH`、`flipV`、`adjustValues`、`textVert`）と、`update` の共通キー（先に適用されます）を受け取ります。`rotationDeg` は 1/60000 度の精度で渡したとおりに保存し、`0` で回転を取り除きます。有限でない値や、およそ ±35791 度を超える値は `StatusCode.InvalidArgument` で失敗します。`flipH: false` や `flipV: false` は反転を取り除きます。Excel と同じく、コネクタの変形を変える反転や回転と、コネクタの移動は、両端を接続先の図形から切り離します。左上の角を動かさないサイズ変更では接続は保たれ、移動とサイズ変更を 1 つのパッチで行うと移動として扱います。図形、それを含むグループ、それがある行を削除すると、その図形に接続していたコネクタの端はすべて切り離されます。コネクタの形ともう一方の端はそのまま残ります。図形や画像の位置、サイズ、回転、反転、プリセット、調整値、またはそのグループのアンカーを変えて、コネクタが接続している接続点が動くと、Excel と同じくコネクタも動きます。両端が接続された直線のコネクタは 2 つの接続点の間に引き直され、反転は向きに合わせて設定されます。両端が接続されたカギ線と曲線のコネクタは、Excel と同じく 2 つの図形の回転前の枠を回り込むように引き直されます。最初の曲がり角は始点と終点側の図形の中ほどに来て、折り返す必要がある場合は図形から 18 pt 外側を通ります。長さ 0 の辺は 1 pt として扱います。線分の数（2〜5）と調整値は、2 つの接続点が図形から出る向きで決まります。2 つの図形が重なっている場合、経路は両方の向こう側を通り、離れる図形と入る図形だけを避けます。出ていく経路や戻る経路をふさぐ図形があると、5 本の線分で回り込みます。図形の接続点の一覧にない番号の接続点に付いた端は、どちらの図形が動いても位置を保ちますが、コネクタは引き直されます。その端は右向きに出て、回り込む図形はないものとして扱われます。もう一方の端が実在する接続点に付いていれば、その接続点に付いて動きます。そのため `bentConnector4` のようなカギ線コネクタが、3 本の線分の `bentConnector3` になることがあります。範囲外の番号は書かれたとおりに保存されます。片端だけが接続されたコネクタは、その端の移動量だけ、もう一方の端も含めて移動し、プリセットと調整値を保ちます。`adjustValues` は調整ハンドルの名前ごとにマージされます。数値はその値を設定し、`null` は削除してプリセットの既定値に戻し、指定しなかったものは保たれます。`presetGeometry` を変えるとすべての調整値が消え、そのあとでパッチの `adjustValues` が適用されます。追加と更新のどちらでも、不正な名前、図形のプリセットが定義していない名前（`rect` のように調整ハンドルを持たないプリセットではすべての名前）、プリセット図形でない図形への指定は `StatusCode.InvalidArgument` で失敗します。Excel はそのようなガイドを含むファイルを開かないためです。65 個以上の指定は `StatusCode.SecurityResourceLimit` で失敗します。`textVert` は文字の方向を設定し、`null` で削除します。`fill` と `line` はグラフと同じ塗り・線のパッチ（`{ color, transparencyPct, none }`。線は `widthPt`、`dash`、`headEnd`、`tailEnd` も）で、グラフの系列と同じようにマージされます。`ws.removeDrawing(shape)` は図形、コネクタ、グループを子ごと削除します。更新で省略したキーは適用されません。`fill: null` または `line: null` は図形に固有の塗りや線を削除し、`textVert: null` は文字の方向を削除します。ほかのキーは `null` を受け付けません。未知のキーは `TypeError` で、`objectId`、`kind`、`startConnection`、`endConnection` は無視されるので、`getProperties()` で読んだ値をそのまま渡し直せます。挿入は `DrawingPlacementInput` の共通キー（`name`、`description`、`hidden`、`anchor`）を受け取ります。`anchor` は `kind` で指定しない限り 2 セルで、`to*` の範囲か 0 でないサイズが必要で、絶対位置にはなりません。`presetGeometry` の既定は `rect`、`name` の既定は `Shape <id>` です。線やコネクタのジオメトリを `presetGeometry` に指定するとコネクタになり、テキストは持てず、直線コネクタは幅または高さが 0 でもかまいません。`fill` や `line` を省略するか `null` にすると、図形はスタイルの塗りや線で描かれ、`none: true` で明示的な塗りなし・線なしになります。レコードで表現できない図形は `other` の塗りや空のフィールドで列挙され、保存してもそのまま通過します。図形は画像と同様に行・列の編集に追随します。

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
console.log(props.text, props.fill.color.base.argb.toString(16)) // Approved fffff2cc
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
    print(props.text, hex(props.fill.color.base.argb))  # Approved 0xfffff2cc
```

:::

図形の色はグラフの色と同じく、入力では `'#RRGGBB'` 文字列、`Color`、または変換付きの基本色を受け取り、読み出しでは `DrawingColor` です。更新で省略したキーは変更されません。

Python は `add_shape()` に `ShapeInput` を、`shape.update()` にキーワード引数（`preset_geometry`、`fill`、`line`、`adjust_values`、`text_vert`、`anchor` など。既定値は `UNCHANGED` で、`fill=None` は図形に固有の塗りを削除します）を渡し、`list_shapes()` は `Shape` ハンドルのリストを返します。`shape.get_properties()` は `ShapeProperties` を返します。C の呼び出しは `fm_sheet_get_drawing_object_count` と `_at`（全種類の列挙）、`fm_sheet_get_shape`、`fm_sheet_add_shape`（`fm_drawing_anchor_t` を埋め込んだ `fm_shape_spec_t`）、`fm_sheet_update_shape`（`fm_shape_patch_t`）、共通フィールド用の `fm_sheet_update_drawing`、`fm_sheet_remove_drawing` で、読み出しのレコードは `fm_shape_info_t` です。

## テーブルスライサー {#table-slicers}

`ws.listSlicers()` は、シートが持つテーブルスライサーのハンドルを列挙し、`slicer.getProperties()` は `SlicerProperties` を返します。これは `caption`、スライサーキャッシュ（`cacheName`）、`tableName` と `columnName`、`styleName`（スタイルがなければ `null`）、`columnCount`、`rowHeightPt`（ポイント）、`sortOrder`（`SlicerSortOrder`）、`crossFilter`（`SlicerCrossFilter`）、そしてシートの描画内のフレームの ID である `objectId` を持ちます。名前とアンカーは `getDrawingProperties()` で読みます。スライサーはこの `objectId` で指定し、`ws.slicer(objectId)` がハンドルを返します。選択状態はスライサーではなくテーブルの AutoFilter に保存されます。ピボットキャッシュに接続したスライサーは、保存時にそのまま通過し、列挙されません。

`ws.addSlicer(table, column, spec)` は、テーブル（`Table`、テーブル名、またはワークブック全体で数えたテーブル番号。`wb.listTables()` を参照）の列に対するスライサーを作成し、その `Slicer` ハンドルを返します。`column` は 0 始まりの位置か列名です。列名は[名前と同じ規則](/ja/workbook/operations#names-merges-hyperlinks-and-outlines)で解決します。テーブルは別のシートにあってもかまいません。スライサーとキャッシュのパーツ、リレーションシップ、コンテンツタイプ、`Slicer_*` の定義名、描画フレームがまとめて作られます。`spec` には 2 セルの `anchor`（`fromRow`、`fromCol`、`toRow`、`toCol`、または 0 でないサイズ。オフセットは省略でき、既定は 0 です）が必要で、`name` と `caption` の既定は列名、`rowHeightPt` の既定は 19 ポイント、`columnCount` の既定は 1 です。`slicer.update(patch)` はキャプション、`styleName`（`null` で削除）、項目の列数（`columnCount`）、行の高さ（`rowHeightPt`）、並べ替え順、クロスフィルターを変更し、`update` の共通キー（`description`、`hidden`、`anchor`）も受け取りますが、名前は変更できません。パッチの `objectId`、`cacheName`、`tableName`、`columnName` は無視されるので、`getProperties()` のレコードをそのまま渡し直せます。未知のキーは `TypeError` で、`styleName` と `description` 以外のキーの `null` も `TypeError` です。空の `styleName` は `StatusCode.InvalidArgument` です。`ws.removeDrawing(slicer)` はスライサーをフレームごと削除し、それを使うスライサーがなくなればキャッシュも削除します。最後の描画オブジェクトだった場合は、シートの描画も削除します。テーブルやシートの削除、スライサーのフレームの下にある行・列の削除でも、それに結び付いたスライサーが同じように削除されます。読み込んだスライサーは、すべてのパーツとともに再保存で保持され、フレームは行・列の編集に追随します。移動のみでサイズを変えないフレームは高さと幅を保ち、上端を含む行や列を削除すると Excel と同じく削除した先頭の位置へ移ります。絶対位置のフレームは動きません。`.xlsx` から読み込んだテーブルスライサーは `.xlsb` に書き出されず、`deferredFeatureCount` に計上されます。

Python では `list_slicers()`、`add_slicer(table, column, SlicerInput(...))`（`anchor` は必須の `DrawingAnchorInput` です）、`slicer.update()`、`remove_drawing()` を使います。C の呼び出しは `fm_sheet_get_slicer`、`fm_sheet_add_slicer`（`fm_slicer_spec_t`）、`fm_sheet_update_slicer`（`fm_slicer_patch_t`）、`fm_sheet_remove_drawing` で、読み出しのレコードは `fm_slicer_info_t` です。スライサーは `fm_sheet_get_drawing_object_count` と `_at` で列挙します。

## スパークライングループ {#sparkline-groups}

`ws.listSparklineGroups()` は、シートのワークシート拡張リストにある `x14:sparklineGroups` を、文書内の順序で列挙します。`SparklineGroup` は、`type`（`SparklineType`: `Line`、`Column`、`Stacked`）、系列・負の値・軸・マーカー・先頭・末尾・最高・最低の各色、対応する `markers`、`high`、`low`、`first`、`last`、`negative` の切り替え、`displayXAxis`、`displayHidden`、軸のスケール（`minAxisType`、`maxAxisType`、`manualMin`、`manualMax`）、日付軸（`dateAxis`、`dateAxisRange`）、`lineWidthPt`（線の太さ。単位はポイント）、`emptyCellsAs`（`BlanksAs` の `Zero`、`Gap`、`Span`。属性がなければ `Zero`）、`sparklines` を持ちます。各 `Sparkline` は、データの `source`（`SheetRect`。保存された範囲のテキストを解析できない場合は `null` で、往復のために保存テキストは保持されます）と、それを表示する `location` セル（`CellAddress`）です。入力では `source` に `SheetRect` かシート修飾付きの A1 形式の範囲（修飾のないものは受け取るシートで解決されます）、`location` に `CellAddress` か A1 形式のセルを渡します。`dateAxisRange` は `SheetRect` で、グループに日付範囲がない場合や保存テキストを解析できない場合は `null` です。入力は `SheetRect`、A1 形式の範囲、`null` を受け取ります。`addSparklineGroup` と `updateSparklineGroup` は、1 つの参照または定義名でない `source` や `dateAxisRange`（和集合、構造化参照、式、シート修飾付きの `#REF!`）を、Excel がそのようなブックを拒否するのと同じく `StatusCode.InvalidArgument` で拒否します。3-D 参照とブックをまたぐ範囲は受け付け、`#REF!` は参照元のないスパークラインとして保存します。`kind` が `ColorKind.None` の色は未設定で、境界値が設定されていない `manualMin` / `manualMax` は `null` です。

`ws.addSparklineGroup(spec)` はグループを末尾に追加してその ID（`SparklineGroupId`）を返します。`spec.sparklines` には 1 つ以上のスパークラインが必要で、省略した他のフィールドは新規の折れ線グループの既定値になります。`ws.updateSparklineGroup(group, patch)` は部分更新です（`group` は ID か位置）。省略したキーは値が保たれ、`null` で消去できるのは `manualMin`、`manualMax`、`dateAxisRange` と 8 つの色だけで（ほかのキーは `TypeError`）、`listSparklineGroups()` のレコードをそのまま渡し直せます。モデル化された属性、色、日付範囲を書き換え、グループのスパークラインと、モデル化されていない属性や子要素（`uid`、未知の拡張）を保持します。`rightToLeft` は最初の点を右端に描く設定で、`.xlsx` と `.xlsb` で読み書きします。`spec.sparklines` を指定するとグループのスパークラインを置き換えます（空にはできず、省略すると保持されます）。`ws.removeSparklineGroup(group)` はグループを削除します。グループの `id` は不透明で、ワークブックを開いている間は、追加や削除、行の移動があっても有効で、読み込みのたびに振り直されます。数値は位置で、グループを追加・削除すると後ろの番号がずれます。未知の ID は `StatusCode.NotFound` を投げます。Python では `list_sparkline_groups()`、`add_sparkline_group()`、`update_sparkline_group()`（キーワード専用で既定値は `UNCHANGED`）、`remove_sparkline_group()` を使います。C の呼び出しは `fm_sheet_get_sparkline_group_count`、`fm_sheet_get_sparkline_group_at`、`fm_sheet_get_sparkline_group`（ID で取得）、`fm_sheet_get_sparkline_at`、`fm_sheet_add_sparkline_group`、`fm_sheet_update_sparkline_group`（`items` 引数がスパークラインを置き換え、`NULL` なら保持します）、`fm_sheet_remove_sparkline_group` です。スパークラインの `source` とグループの `dateAxisRange` は、Excel と同じく 1 つの参照か定義済みの名前です。3-D の範囲、別のブックの範囲、`#REF!` は受け付け、和集合、構造化参照、式は `StatusCode.InvalidArgument` で失敗します。`null` と `#REF!` はデータ範囲のないスパークラインとして保存し、空の文字列は `StatusCode.InvalidArgument` で失敗します。スパークライングループは `.xlsb` にも書き出されます。`.xlsx` から読んだグループで、データ範囲が `.xlsb` に保存できない形のものがあると、保存は `StatusCode.IoFeatureNotWritable` で失敗します。

## 次に読むもの

- [コメントと画像](/ja/workbook/comments-images) ─ スレッドコメント、人物、画像のバイト列、描画アンカー
- [グラフ](/ja/workbook/charts) ─ グラフの読み取り、作成、編集と、系列のセル値への解決
- [テーブルと AutoFilter](/ja/workbook/tables-autofilter) ─ スライサーが絞り込むテーブル
