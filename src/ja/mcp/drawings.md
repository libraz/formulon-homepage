---
description: MCP セッションで、画像の挿入・確認・移動、図形・テキストボックス・コネクタの描画、テーマの適用と保存を行う方法です。
---

# 画像・図形・テーマ

開いているセッションのセルまわりのオブジェクトと配色は、3 つのツールで変更します。画像には `formulon_image_operation`、図形・テキストボックス・コネクタには `formulon_shape_operation`、ワークブックのテーマには `formulon_theme_operation` を使います。セルのレイアウトとプレビューは [レイアウトとプレビュー](/ja/mcp/layout-preview) を参照してください。

## 画像を挿入・確認する {#images}

先にセッションを開き、20 MiB 以下の既存の PNG、JPEG、GIF、BMP ファイルを用意します。`formulon_image_operation` は選択したシートの、シート名を付けないセル参照へ画像を挿入します。寸法とオフセット（`width`、`height`、`offsetX`、`offsetY`）は `{size,unit?}` で指定し、単位は既定 `pt`、または `px`、`mm` です。片方の寸法だけを指定すると縦横比を保ち、両方省略すると画像のピクセル寸法を 96 DPI で使います。`anchorKind` は `oneCell` または `twoCell` で、`twoCell` は行・列のサイズ変更に追従して伸縮します。挿入では省略すると `oneCell` になります。

挿入結果には `objectId`、元画像の寸法、配置が入ります。`name` を指定しない場合、シートに最初に置いた画像の名前は `Picture 1` で、`description` を省略するとエンジンの既定値になります。一覧は画像、グラフ、図形などを含みます。取得は画像のバイト列を返し、移動、並べ替え、削除は画像とグラフが対象です。図形には専用のツールがあり、[後述](#shapes)します。下の `2` は、応答で返された画像 ID に置き換えてください。取得は既知の形式なら画像コンテンツ、続いて JSON メタデータを返します。`outputPath` を指定すると、画像のバイト列をそのファイルにも書き出します。

#### `formulon_image_operation`: insert

```json
{
  "sessionId": "form-layout",
  "sheet": "Sheet1",
  "operation": "insert",
  "path": "/tmp/logo.png",
  "anchor": "B2",
  "width": { "size": 96, "unit": "px" },
  "name": "Logo",
  "description": "Company logo"
}
```

#### `formulon_image_operation`: list

```json
{ "sessionId": "form-layout", "operation": "list" }
```

#### `formulon_image_operation`: get

```json
{ "sessionId": "form-layout", "operation": "get", "objectId": 2, "outputPath": "/tmp/extracted-logo.png" }
```

#### `formulon_image_operation`: remove

```json
{ "sessionId": "form-layout", "operation": "remove", "objectId": 2 }
```

`move` は、指定した `anchor`、`offsetX`、`offsetY`、`width`、`height`、`anchorKind` だけを変更します。省略した項目は現在の値を保ち、幅か高さの片方だけを指定したときはオブジェクトの縦横比を保ちます。オブジェクトの ID、名前、代替テキストは変わらず、画像ではトリミングと回転も変わりません。結果は `{session,sheet,objectId,placed}` です。

#### `formulon_image_operation`: move

```json
{
  "sessionId": "form-layout",
  "operation": "move",
  "objectId": 2,
  "anchor": "D4",
  "width": { "size": 120, "unit": "px" }
}
```

`reorder` は `objectId` と、一覧順での移動先 `index` を取ります。一覧順は背面から前面の順なので、`0` が最背面です。結果は `{session,sheet,objectId,index,order}` で、`order` に新しい順序のオブジェクト ID が入ります。

#### `formulon_image_operation`: reorder

```json
{ "sessionId": "form-layout", "operation": "reorder", "objectId": 2, "index": 0 }
```

挿入、移動、並べ替え、削除はセッションを変更ありにし、他の描画オブジェクトは保持します。対象範囲のプレビューで配置を確認し、XLSX を明示して保存してください。XLSB 保存では画像をシートの描画として書き出します。スライサーのフレームや SmartArt を含む描画は関連付けず、損失として報告します。詳しくは[XLSB](/ja/workbook/xlsb)を参照してください。プレビュー自体は画像を挿入・削除しません。

### セル内の画像 {#in-cell-images}

`insertInCell`、`getInCell`、`removeInCell` は、Excel の「セル内に配置」と同じく、セル自体が保持する PNG または JPEG の画像を扱います。画像はセルに合わせて大きさが変わります。`anchor` は対象のセルで、`insertInCell` には `path` が必須です。配置するとセルの元の内容は数式も含めて置き換わり、そのセルを参照する数式は画像を値として受け取り、`TYPE` は 128、`ISERROR` は FALSE を返します。

#### `formulon_image_operation`: insertInCell

```json
{ "sessionId": "form-layout", "sheet": "Sheet1", "operation": "insertInCell", "path": "/tmp/logo.png", "anchor": "B2" }
```

結果は `{session,sheet,anchor,source}` です。`getInCell` は画像に続けて、`format`、`pxWidth`、`pxHeight`、`altText`、`byteLength` と、`outputPath` を指定した場合は書き出した先のパスを含む JSON を返します。画像のないセルでは `NotFound: no picture in cell B2` で失敗します。

#### `formulon_image_operation`: getInCell

```json
{ "sessionId": "form-layout", "sheet": "Sheet1", "operation": "getInCell", "anchor": "B2", "outputPath": "/tmp/cell-logo.png" }
```

`removeInCell` はセルを空にして `removed: true` を返します。セルに画像がなければ `removed: false` です。

#### `formulon_image_operation`: removeInCell

```json
{ "sessionId": "form-layout", "sheet": "Sheet1", "operation": "removeInCell", "anchor": "B2" }
```

## 図形・テキストボックス・コネクタを描く {#shapes}

`formulon_shape_operation` は、図形、テキストボックス、線や矢印などのコネクタを一覧、挿入、更新、削除します。挿入にはシート名を付けないセル参照 `anchor` が必要です。`width` と `height` を指定するとサイズを保つ 1 セルアンカーの図形に、`to`（右下のセル）を指定すると行・列に追従して伸縮する 2 セルアンカーの図形になります。`geometry` は DrawingML のプリセットで、既定は `rect`、ほかに `roundRect`、`ellipse`、`rightArrow`、`line`、`straightConnector1` などがあります。線とコネクタのジオメトリはテキストを持てません。`fill` と `line` には不透明な `#RRGGBB` または `none` を指定します。

挿入した図形は、Excel の挿入コマンドで作る図形と同じものになります。Excel の図形スタイルを持つため、`fill` や `line` を指定せずに挿入した図形はテーマのアクセントの塗りと枠線で描かれ、テキストボックスは白い塗りと灰色の枠線になります。何も描かないようにするには `fill: "none"` や `line: "none"` を渡します。`name` を指定せずに挿入した図形には、ブックのロケールで Excel が使う呼び名とオブジェクト ID から 1 を引いた番号が付きます（`Rectangle 1`、`TextBox 2`、`Straight Arrow Connector 3` など）。図形は挿入が返す `objectId` で探すか、`name` を渡してください（[既定の名前](/ja/workbook/shapes#既定の名前)）。

テキストフレームには、`textAnchor`（`top`、`center`、`bottom`、`justify`、`distributed`）、`textAlign`（`left`、`center`、`right`、`justify`、`distributed`、`justifyLow`、`thaiDistributed`）、長さで指定する 4 つの余白 `textInsetLeft`、`textInsetTop`、`textInsetRight`、`textInsetBottom`、ポイント単位の `fontSize`、`#RRGGBB` の `fontColor` を指定できます。指定しないキーは Excel の既定で描かれます。上揃え、左揃え、左右 7.2 pt と上下 3.6 pt の余白、スタイルの色の 11 pt の文字です。

#### `formulon_shape_operation`: insert

```json
{
  "sessionId": "form-layout",
  "sheet": "Sheet1",
  "operation": "insert",
  "anchor": "F2",
  "width": { "size": 160, "unit": "px" },
  "height": { "size": 48, "unit": "px" },
  "geometry": "roundRect",
  "text": "Approved",
  "fill": "#DDEEDD",
  "line": "#336633"
}
```

応答には新しい `objectId` と、`list` と同じ形で図形を表す `placed` が入ります。各図形は図形自身が指定している値を返し、`effective` には、スタイルをテーマで解決したあとに実際に描かれる `fill`、`line`、`lineWidth`、`fontColor`、`fontSize`、`fontScheme` が入ります。グループには `effective` がありません。更新は指定したフィールドだけを変更してアンカーの種類を保ち、配置のフィールドを指定すると図形を移動またはリサイズします。`null` は `fill`、`line`、`lineWidth` をスタイルの塗りや線に、テキストフレームのキーを Excel の既定に戻し、`none` は塗りや線がないことを指定します。`line: null` と `lineWidth` を同時に指定すると拒否されます。

#### `formulon_shape_operation`: update

```json
{ "sessionId": "form-layout", "sheet": "Sheet1", "operation": "update", "objectId": 3, "text": "Rejected", "fill": "#EEDDDD", "textAnchor": "center", "textAlign": "center", "fontSize": 14 }
```

図形には重なり順の操作がありません。画像とグラフの順序は引き続き `formulon_image_operation` を使います。図形の編集はセッションを変更ありにし、XLSB 保存では画像と同様に図形もシートの描画として書き出されます。

## テーマを適用・保存する {#theme}

`formulon_theme_operation` は `sessionId`、`operation`（`apply` または `save`）、`path` を取ります。`apply` は `.thmx` ファイルを読み、ワークブックのテーマの色とフォントをそのファイルの既定テーマで置き換えます。テーマに連動するフォントはプロファイルのスクリプトに対する新しいテーマの書体になり、列幅、行の高さ、グラフはそのままです。`save` はワークブックのテーマを `.thmx` として書き出します。適用を取り消すには、先に保存しておいたファイルをあとで適用し直します。テーマでないファイルはワークブックを変えずに失敗し、たとえば `IoZipCorrupt: Workbook.applyTheme the data is not a valid ZIP archive` になります。

#### `formulon_theme_operation`: save

```json
{ "sessionId": "brand-source", "operation": "save", "path": "/tmp/brand.thmx" }
```

#### `formulon_theme_operation`: apply

```json
{ "sessionId": "form-layout", "operation": "apply", "path": "/tmp/brand.thmx" }
```

どちらの操作も `operation`、`path`、`colors` を返します。`colors` は `source` と `colors` を持ちます。`source` は、ワークブックがテーマパートを持つなら `0`、既定テーマが有効なら `1` です。内側の `colors` は、dk1、lt1、dk2、lt2、accent1 から accent6、hlink、folHlink の順に並べた 12 個のスキーム色（`0xAARRGGBB` の数値）です。テーマを適用するとセッションは変更あり（dirty）になります。
