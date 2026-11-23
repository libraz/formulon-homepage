---
description: セルのメモ、スレッド形式のコメント、画像を、画像データやアンカーも含めて扱う方法です。
---

# コメントと画像

ワークブックモデルは、セルノート、スレッド形式の議論、人物、描画オブジェクト（画像、グラフ、図形、テーブルスライサー）を分けて扱います。このページではメモ、スレッド形式のコメント、画像を扱い、図形、テーブルスライサー、スパークライングループは [図形・スライサー・スパークライン](/ja/workbook/shapes-sparklines) で扱います。

<CellFeatureDemo feature="comments" />

## できること

- スレッド形式のコメントと返信を読み取る: [スレッドの読み取り](#スレッドの読み取り)
- コメントを追加、更新、削除する: [コメントの追加・更新・削除](#コメントの追加・更新・削除)
- 従来のノートを扱い、ポインターを合わせなくてもノートを表示・非表示にする: [ノート](#ノート)、[ノートの表示](#ノートの表示)
- シートに画像を追加する: [画像の追加](#画像の追加)
- セル内に画像を配置する: [セル内の画像](#pictures-in-cells)
- 描画を削除または更新する: [描画の削除](#描画の削除)、[描画の更新](#描画の更新)

## スレッド形式のコメントと人物

### スレッドの読み取り

`ws.listThreadedComments()` はファイル内の順序で平坦化したリストを返します。各スレッドの開始コメントの直後に返信が並びます。`ws.listThreadedComments('B2')` や `(row, col)` はそのセルのスレッドだけを返し、なければ `[]` です。Python は `list_threaded_comments(cell=None)` と書きます。

`ThreadedComment` は次のフィールドを持ちます。

| フィールド | 意味 |
| --- | --- |
| `id` | 波括弧付きの GUID 文字列 |
| `cell` | アンカー。0 始まりの `CellAddress` |
| `personId` | 人物の ID |
| `created` | 時刻。`CivilTime`（Python は `datetime`）で、ファイルに値がない場合と解析できない場合は `null`。100 分の 1 秒は切り捨てられます |
| `text` | コメントの本文 |
| `parentId` | 開始コメントでは空 |
| `done` | 解決状態 |
| `mentions` | メンションの範囲。JavaScript では UTF-16 コード単位、Python ではコードポイント |

オフセットは改行を 1 文字として数えます。`.xlsx` ファイルは改行を 2 文字として数えるため、読み込みと保存で相互に変換し、改行の後ろのメンションも位置を保ちます。

### コメントの追加・更新・削除

`ws.addThreadedComment(comment)` は、`parentId` が空か省略なら `cell` にスレッドを開始します。それ以外なら `cell` を無視して返信を追加します。次の 2 つのキーは複数の形を受け付けます。

| キー | 受け付ける値 |
| --- | --- |
| `created` | `CivilTime`（UTC として読みます）、`Date`（UTC の年月日時分秒として読みます）、`null`（固定した時計、なければ現在時刻）。Python は aware な `datetime` を UTC に変換し、naive な `datetime` と `date` は UTC として読みます |
| `cell` | `CellAddress` か A1 形式のセル（省略すると A1） |

`ws.updateThreadedComment(id, patch)` は `text`、`mentions`、解決状態を変更します。`done` はスレッドの開始コメントにだけ指定できます。

`ws.removeThreadedComment(id)` はコメントを削除します。開始コメントを削除するとスレッド全体を削除します。

### 人物

`wb.listPeople()` はワークブックの人物リストを読み取り、`wb.addPerson(person)` で人物を追加します。人物のフィールドは次のとおりです。

| フィールド | 動作 |
| --- | --- |
| `displayName` | 必須 |
| `id` | 省略すると GUID が生成されます |
| `userId`、`providerId` | 省略すると `null` |

空の `id` と `providerId` は `StatusCode.InvalidArgument` で失敗します。

`wb.removePerson(id)` は次の場合に失敗します。

| 条件 | 結果 |
| --- | --- |
| コメントやメンションがその人物をまだ参照している | `StatusCode.InvalidArgument` |
| 存在しない ID | `StatusCode.NotFound` |

### スレッドの保存

各スレッドは Excel の従来型ノートのスタブと同期します。`.xlsx` の保存では、このノートをプロファイルのロケールの UI 言語で、改行を CRLF にした書式なしの 1 つの run として書きます。Excel が保存するときと同じく、スレッドの返信を作成日時、次に ID の順に並べます。

スレッド自体のテキストも改行を CRLF にして書き、返信を同じ順に並べます。日本語の文言は実測したもので、ほかの言語は Excel がその UI 言語で使う文言です。行や列を挿入または削除すると、コメントのアンカーもセルと同じ規則で移動または削除されます。

### ノート

従来型ノートには次のメンバーを使います。

| メンバー | 動作 |
| --- | --- |
| `ws.getComment(row, col)` | ノートを返します。そのセルにノートがなければ `null`（Python は `None`） |
| `ws.listComments()` | ノートを列挙します。値のないセルに付いたノートも含みます |
| `ws.setComment(row, col, comment)` | ノートを設定します。`comment` は `{ text, author? }` |
| `ws.setComment(row, col, null)` | ノートを削除します。ノートがなければ何もしません |

`author` を省略するか空にすると作成者なしとなり、`null` として読み戻されます。Python は `Comment(text)` と書き、`author` は `None` です。`setComment` に空の `text` を渡すと、削除ではなく空のノートが書き込まれます。

ファイルから読み込んだノートは、フォントごとに分かれた書式付きの run を保存後も保ちます。API でノートのテキストを設定すると、run は書式のないテキストに置き換わります。

### ノートの表示

`ws.getCommentVisible(row, col)` は、ノートがホバーなしで表示されているかを真偽値で返します。そのセルにノートがなければ `null` です。`ws.setCommentVisible(row, col, visible)` は、ノートのボックスの位置情報を保ったまま表示・非表示を切り替えます。

| 条件 | JavaScript | Python |
| --- | --- | --- |
| ノートがないセルへの `setCommentVisible` | `StatusCode.NotFound` で失敗 | `set_comment_visible()` が `NotFoundError` を送出 |
| ノートがないセルへの `getCommentVisible` | `null` | `get_comment_visible()` が `None` を返す（ノートがあればブール値） |

<CommentNotesDemo />

### ノートの再保存

再保存では、各ノートのボックス（`x:Anchor`）、表示状態、コメントパーツの作成者テーブルが保持され、どのノートからも参照されていない作成者も残ります。ノートの追加、削除、表示を行うと、他のノートのボックスや表示状態をリセットせずに描画を再生成し、ボックスは行・列の編集でノートに追随します。

残る各ノートは、元の `<v:shape>`（塗り、線、影、テキストボックスのスタイル、フォント、サイズ）をそのまま出力し、アンカー、表示状態、セルだけを書き換えます。新しいノートには既定の図形が付きます。

各スレッドは Excel の従来型ノートのスタブと同期します。`.xlsx` の保存では、このノートをプロファイルのロケールの UI 言語で、改行を CRLF にした書式なしの 1 つの run として書き、Excel が保存するときと同じくスレッドの返信を作成日時、次に ID の順に並べます。スレッド自体のテキストも改行を CRLF にして書き、返信を同じ順に並べます。日本語の文言は実測したもので、ほかの言語は Excel がその UI 言語で使う文言です。行や列を挿入または削除すると、コメントのアンカーもセルと同じ規則で移動または削除されます。従来型ノートには `ws.getComment(row, col)`、`ws.listComments()`、`ws.setComment(row, col, comment)` を使います。`comment` は `{ text, author? }` で、`author` を省略するか空にすると作成者なしとなり、`null` として読み戻されます（Python は `Comment(text)` で、`author` は `None`）。ノートの削除は `ws.setComment(row, col, null)` で行い（ノートがなければ何もしません）、`setComment` に空の `text` を渡すと、削除ではなく空のノートが書き込まれます。`ws.listComments()` は値のないセルに付いたノートも返し、`getComment()` はそのセルにノートがなければ `null`（Python は `None`）を返します。ファイルから読み込んだノートは、フォントごとに分かれた書式付きの run を保存後も保ちます。API でノートのテキストを設定すると、run は書式のないテキストに置き換わります。

`ws.getCommentVisible(row, col)` は、ノートがホバーなしで表示されているかを真偽値で返し（そのセルにノートがなければ `null`）、`ws.setCommentVisible(row, col, visible)` はノートのボックスの位置情報を保ったまま表示・非表示を切り替えます。`setCommentVisible` は、そのセルにノートがない場合は `StatusCode.NotFound` で失敗します。Python では、`get_comment_visible()` はブール値を返し、ノートがなければ `None` を返します。`set_comment_visible()` は `NotFoundError` を送出します。再保存では、各ノートのボックス（`x:Anchor`）、表示状態、コメントパーツの作成者テーブルが保持され、どのノートからも参照されていない作成者も残ります。ノートの追加、削除、表示を行うと、他のノートのボックスや表示状態をリセットせずに描画を再生成し、ボックスは行・列の編集でノートに追随します。残る各ノートは、元の `<v:shape>`（塗り、線、影、テキストボックスのスタイル、フォント、サイズ）をそのまま出力し、アンカー、表示状態、セルだけを書き換えます。新しいノートには既定の図形が付きます。

### スレッドコメントと人物のバインディング

C の呼び出しは `fm_sheet_get_threaded_comment_count`、`fm_sheet_get_threaded_comment_at`、`fm_sheet_add_threaded_comment`、`fm_sheet_update_threaded_comment`、`fm_sheet_remove_threaded_comment`、`fm_workbook_get_person_count`、`fm_workbook_get_person_at`、`fm_workbook_add_person`、`fm_workbook_remove_person` です。WASM と Native Node は対応する camelCase、Python は snake_case のメソッドを使います。

## 画像のバイト列と描画アンカー {#drawing-anchors}

描画オブジェクトは `Drawing` ハンドルで、`Picture`、`Chart`、`Shape`、`Slicer` がそのサブクラスです。グラフも以下のメンバーを共有します。グラフの内容は [グラフ](/ja/workbook/charts) を参照してください。API は保存済みメタデータとメディアのバイト列を公開しますが、描画は行いません。

### 画像情報

`formulon.getImageInfo(bytes)` は PNG、JPEG、GIF、BMP のバイト列を判定し、`ImageFormat` とピクセル寸法を返します。ワークブックは読まないため `formulon` オブジェクトにあります（Python は `formulon.get_image_info(data)`）。

### 描画の検索

`ws.listDrawings()` は、画像、グラフ、図形、グループ、コネクタなど、アンカー付きオブジェクトのハンドルを列挙し、`ws.drawing(objectId)` は 1 件を返します。ハンドルは `kind` に対応するクラスのインスタンスです。シートはオブジェクト ID ごとにハンドルを 1 つだけ保持するので、同じオブジェクトを何度引いても同じオブジェクトが返ります。

種類を絞るには次を使います。

| 目的 | 呼び出し |
| --- | --- |
| 1 件を引く | `ws.picture(id)`、`ws.chart(id)`、`ws.shape(id)`、`ws.slicer(id)` |
| 種類ごとの一覧 | `ws.listPictures()`、`listCharts()`、`listShapes()`、`listSlicers()` |

検索は次の場合に失敗します。

| 条件 | 結果 |
| --- | --- |
| 存在しない ID | `StatusCode.NotFound` |
| 別の種類のオブジェクト | `StatusCode.InvalidArgument` |

### 描画の読み取り

| メンバー | 読み取る内容・動作 |
| --- | --- |
| `drawing.getDrawingProperties()` | `DrawingProperties`。`objectId`、`kind`、`name`、`description`、`hidden`、`anchor`（`DrawingAnchor`: `kind`、`editAs`、`fromRow`、`fromCol`、`toRow`、`toCol`、4 つのオフセット、`widthEmu` / `heightEmu`。EMU は English Metric Units で、1 ポイント = 12,700 EMU）。どの種類でも同じ形です |
| `picture.getProperties()` | `PictureProperties`。`{ format, widthPx, heightPx, bytes, rotationDeg, flipH, flipV }` で、画像のメディアのコピーと回転・反転です。回転は保存されている値のまま読み、-90 は -90 と読みます。メディアのパーツがなければ `StatusCode.NotFound` で失敗します |
| `drawing.sheet`、`objectId`、`kind` | 所属するシート、描画内でのオブジェクトの ID、種類。オブジェクトを削除したあとも読めます |
| `drawing.name` | オブジェクトの現在の名前（読むたびに取得） |

### 画像の追加

`ws.addPicture(bytes, { name, description, hidden, anchor })` は `Picture` を返します。`bytes` は `load` が受け付けるもの（`Uint8Array`、`ArrayBuffer`、その他のビュー）です。

`anchor` は 1 セルまたは 2 セルのアンカーで、キーは `kind`、`editAs`、`fromRow`、`fromCol`、オフセット、`toRow`、`toCol`、`widthEmu`、`heightEmu` です。`kind` を省略すると 1 セルの画像になります。既存の絶対位置アンカーは `getDrawingProperties` で読み取れますが、この API から絶対位置アンカーを挿入することはできません。

2 セル画像が編集に追随する方法は `editAs`（`AnchorEditAs`。省略するとアンカー自身の種類）で指定します。幅または高さが 0 の場合は、判定したピクセル寸法を EMU に変換して使います。

<DrawingAnchorDemo />

### 描画の削除

`ws.removeDrawing(objectOrId)` は他の描画オブジェクトを残して画像、グラフ、図形、スライサーのフレームを削除し、存在しない ID では `StatusCode.NotFound` を投げます。メディアを参照するオブジェクトがなくなれば、未使用のメディアも削除されます。

シートの描画の最後のオブジェクトを削除すると、行や列の削除による場合も含めて、Excel と同じく描画のパーツとシートからのリンクも削除されます。

1 セルおよび 2 セルの画像アンカーは、行や列の挿入・削除に追随します。セルに合わせて移動とサイズ変更をするオブジェクトは、行や列の削除がそのすべての行、またはすべての列にかかると、Excel と同じく削除されます。そのオブジェクトだけが使っていたパーツも一緒に削除されます。対象は画像、グラフ、図形、コネクタ、グループ、フォームコントロール、OLE オブジェクトで、`.xlsx` と `.xlsb` のどちらでも同じです。

オブジェクトを削除すると、そのハンドルのメンバーのうち `sheet`、`objectId`、`kind` 以外はすべて `StatusCode.NotFound` を投げます。

### 描画の更新

`update(patch)` はすべての描画ハンドル（`Picture`、`Chart`、`Shape`、`Slicer`）に共通のメンバーです。キーは次のとおりです。

| キー | 効果 |
| --- | --- |
| `name` | オブジェクトの名前を変更します |
| `description` | `null` か空文字列で削除します |
| `hidden` | オブジェクトを隠す、または表示します |
| `anchor` | 次のとおり、キーごとにマージします |

省略したキーは変更されず、他のキーは `null` を受け付けません。

アンカーはキーごとにマージされます。省略したキーは現在の値を保ち、`kind` を省略するとオブジェクトの種類を保ち、`kind` を指定するとアンカーを変換します。絶対アンカーで保存されたオブジェクトは、パッチで `kind: AnchorKind.Absolute` を指定してもしなくても絶対アンカーのままです。絶対アンカーでは、オフセットが A1 からの位置、サイズが大きさになり、`.xlsx` と `.xlsb` の両方で使えます。1 セルか 2 セルの `kind` を指定すると、そのアンカーに変換されます。

`getDrawingProperties()` が読んだアンカーはそのまま渡し直せます。2 セルのアンカーは範囲を採用してサイズを無視し、1 セルのアンカーはサイズを採用します。

更新は次の場合に失敗します。

| 条件 | 結果 |
| --- | --- |
| 絶対アンカーに 0 以外の `fromRow` や `fromCol` を指定 | `StatusCode.InvalidArgument`。何も変更しません |
| ほかのアンカーに絶対の `kind` を指定 | `StatusCode.InvalidArgument`。何も変更しません |
| 1 セルのアンカーへの `to*` キー | `StatusCode.InvalidArgument` |
| 2 セルのアンカーへのサイズ | `StatusCode.InvalidArgument` |
| `slicer.update({ name })` | `StatusCode.PreconditionFailed`。スライサーの名前は描画フレームとスライサーのパーツを結ぶキーだからです |

`Picture.update`、`Shape.update`、`Slicer.update` はそれぞれ固有のキーも受け取り、共通のキーを先に適用します。画像固有のキーは次のとおりです。

| キー | 効果 |
| --- | --- |
| `rotationDeg` | 1/60000 度の精度で渡したとおりに保存し、`0` で回転を取り除きます |
| `flipH`、`flipV` | `false` で反転を取り除きます |

有限でない回転や、およそ ±35791 度を超える回転は `StatusCode.InvalidArgument` で失敗します。回転だけを変えてもアンカーは動きません。Python ではキーを `rotation_deg`、`flip_h`、`flip_v` と書きます。

Python の `update(name=, description=, hidden=, anchor=)` はアンカーを `DrawingAnchorInput` で受け取ります（`picture.update(anchor=DrawingAnchorInput(from_row=2, from_col=0))`）。

### Z オーダーとスナップショット

`setZOrder(index)` と `snapshot()` は `Picture`、`Chart`、`Shape` のメンバーです。`Slicer` には `setZOrder` があり、`snapshot` はありません。

`setZOrder(index)` はオブジェクトを `ws.listDrawings()` 内の位置へ移動します。`0` が背面、最後の位置が前面です。

`snapshot()` は、オブジェクトのリスト位置、要素、リレーションシップ、メディアまたはグラフのパーツを含む不透明なバージョン付きバイト列を取得します。`ws.restoreDrawing(bytes)` は同じ ID のオブジェクトを記録位置へ戻してそのハンドルを返します。`{ assignNewId: true }`（Python は `assign_new_id=True`）を指定すると、新しい ID のコピーを前面へ追加します。スナップショットは別のシートへ復元することもできます。

解析済みの描画が必要です。XLSB から読み込んだ描画も対象で、リーダーが取り込めずに保持された XLSB 描画では `StatusCode.IoDrawingUnparseable` になります。

### 描画のバインディング

C の呼び出しは `fm_get_image_info`、`fm_sheet_get_drawing_object_count`、`fm_sheet_get_drawing_object_at`、`fm_sheet_get_picture`、`fm_sheet_add_picture`、`fm_sheet_remove_drawing`、`fm_sheet_update_drawing`、`fm_sheet_set_drawing_z_order`、`fm_sheet_snapshot_drawing`、`fm_sheet_restore_drawing` です。引数にはハンドルが持つシートのインデックスとオブジェクト ID を渡します。レンダリングとヒットテストはこの API の対象外です。

### 例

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

### XLSB への保存

画像・グラフ・図形は XLSB にシートの描画として書き出します。スライサーのフレーム、SmartArt などグラフ以外のグラフィックフレームを含む描画は関連付けません。

ノートとその描画、スレッドコメント、人物はシートごとに書き出し、読み込み時にも読み取ります。ノートの書式付きの run はフォントを保ちます。リビジョン ID のないノートには、Excel が割り当てるのと同じ ID を付けます。ID は、シートのタブ位置と、そのシートのノートの中での順番から決まります。API で作ったノートはリビジョン ID を持たず、読み込んだノートを編集した場合は ID を保ちます。

`wb.saveWithDiagnostics(WorkbookFormat.Xlsb)` の結果の `deferredFeatureCount`（Python は `save_with_diagnostics(format=...)` の `deferred_feature_count`）で省略を報告します。関連付けない描画は画像ごとではなくシートごとに 1 件と数えます。

XLSB から読み込んだ描画は XLSX の描画と同じく列挙・編集できます。リーダーが取り込めない描画はバイト列のまま保持し、保存時にそのまま出力します。詳しい制限は [ファイル形式](/ja/workbook/file-formats) を参照してください。従来型ノートの本文と再生成されるコメント VML のジオメトリは Excel に近似します。

### セル内の画像 {#pictures-in-cells}

Excel の「セルに配置」のようにセルに置いた画像は、専用の種類の値です。種類は `ValueKind.Picture`（Python は `ValueKind.PICTURE`、C は `FM_VALUE_KIND_PICTURE`）です。すべての `ValueKind` で分岐するコードには、`Picture` の分岐が必要です。

#### セル内の画像の読み取り

| 呼び出し | 返す値 |
| --- | --- |
| 型付きの読み取り | 画像を指す `pictureId` を持つ `PictureValue`（Python は `Value.picture_id`、C は `fm_value_t.u.picture_id`） |
| `ws.getValue`、`toNative` | `ExcelPicture`（Python は `to_native`）。文字列にすると `[picture]` です |
| `wb.getCellPicture(pictureId)` | その ID の `CellPicture`。ワークブックにその画像がなければ `null`（Python は `Workbook.get_cell_picture`、C は `fm_workbook_get_cell_picture`） |
| `ws.getCellPicture(row, col)`（A1 形式のアドレスも可） | セルの画像を直接読み取ります。数式が返した画像やスピル先のセルの画像も読み取れます |

`CellPicture` は画像の `ImageProperties`（`format`、`widthPx`、`heightPx`、`bytes`）に `altText` を加えたもので、代替テキストがなければ `altText` は `null` です。ID は 1 つのワークブックの中だけで有効です。その画像を持つ最後のセルをクリアしても、ID は画像を指し続けます。

#### 画像の配置

`ws.setCellPicture(row, col, { bytes, altText? })` は画像を置きます。`ws.setValue(cell, picture)` に `ExcelPicture` か `PictureValue` を渡すと、ID が指す画像を置くので、画像を別のセルへコピーできます。どちらの書き込みも、セルの数式を置き換えます。

`ws.setCellPicture(row, col, null)` は、置いた画像を取り除いてセルを空にします。結果が画像である数式セルやスピル先のセルには何もしません。

スピルの範囲に画像を置くか、配列数式の範囲のうちアンカー以外のセルに画像を置くと、その数式は妨げられ、アンカーは `#SPILL!` を返します。

PNG と JPEG は渡したとおりに保存し、ワークブックにすでにある画像と同じバイト列は、その画像を共有します。`altText` の末尾の空白は取り除かれ、省略、`null`、空文字列はどれも代替テキストなしを表します。

書き込みは次の場合に失敗します。

| 条件 | 結果 |
| --- | --- |
| ワークブックにない画像の ID | `StatusCode.NotFound` |
| ほかの形式や空のバイト列 | `StatusCode.IoImageUnsupported` |
| 32 MiB を超える画像 | `StatusCode.SecurityResourceLimit` |
| リッチ値を保存されていたとおりに保つワークブック（[ファイル形式](/ja/workbook/file-formats)）への `setCellPicture` | `StatusCode.IoFeatureNotWritable`。その構成に新しい画像を入れられないためです |

失敗したときセルは元のままです。

Python では `get_cell_picture()` と `set_cell_picture()` で、`CellPictureInput(bytes, alt_text=None)`、読み取った `CellPicture`、`None` のいずれかを渡し、フィールド名は `bytes`、`alt_text`、`format`、`width_px`、`height_px` です。

#### 数式と保存

数式は画像のセルを読むと画像を返します。画像のセルに対する `=A1` や、画像を含む評価結果は、この種類の値になります。`TYPE` は 128、`ISERROR` は `FALSE` を返し、`COUNTA` はそのセルを数えます。`A1&"x"` のように数値やテキストを必要とする式は `#VALUE!` になります。

`.xlsx` と `.xlsb` は、置いた画像と数式の結果の画像を、代替テキストとともに保存します。メディアパーツが欠けた画像は、通常の `#VALUE!` のセルとして保存されます。Excel との残りの差分は [残っている差分](/ja/compatibility/edge-cases/differences) にあります。
