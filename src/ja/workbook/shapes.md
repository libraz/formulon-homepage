---
description: ワークシート上の図形、テキストボックス、コネクタの描画と編集を扱う方法です。
---

# 図形 {#drawing-shapes}

図形、テキストボックス、コネクタ、グループは、画像やグラフの隣に置かれるワークシート上のオブジェクトで、セルの値を持ちません。このページでは、そのハンドルとメンバーを説明します。描画に共通するメンバーと画像のバイト列は [画像と描画](/ja/workbook/images) を参照してください。

<CellFeatureDemo feature="shapes-sparklines" />

## できること

- シート上の図形、テキストボックス、コネクタ、グループを一覧する: [図形の読み取り](#図形の読み取り)
- 図形が実際に描かれる塗り、線、フォントを読む: [描画に使われるスタイル](#描画に使われるスタイル)
- 図形を追加、更新、削除する: [図形の追加](#図形の追加)、[図形の更新](#図形の更新)、[図形の削除](#図形の削除)

## 図形の読み取り

`ws.listShapes()` は、シートの描画に含まれる `xdr:sp` の図形とテキストボックス、`xdr:cxnSp` の線とコネクタ、`xdr:grpSp` のグループを、背面から順に、ハンドルとして列挙します。グループの子は列挙されません。

`shape.getProperties()` は `ShapeProperties` を返します。

| フィールド | 意味 |
| --- | --- |
| `objectId` | オブジェクトの ID |
| `kind` | `DrawingObjectKind` |
| `presetGeometry` | プリセット図形。カスタム図形やグループでは `null` |
| `text` | 段落を `\n` で連結したもの |
| `textBox` | テキストボックスの状態 |
| `fill`、`line` | `ChartFill` と `ChartLine`（幅は `widthPt`）。図形に固有の塗りや線がなければ `null` で、図形のスタイルの塗りや線で描かれます |
| `rotationDeg`、`flipH`、`flipV` | 回転と反転 |
| `adjustValues` | 調整ハンドル |
| `textVert` | 文字の方向 |
| `textAnchor`、`textAlign` | 文字の垂直方向の位置と、最初の段落の配置 |
| `textInsetLeftPt`、`textInsetTopPt`、`textInsetRightPt`、`textInsetBottomPt` | 文字の余白（ポイント） |
| `fontSizePt`、`fontColor` | 最初の文字列の文字サイズと文字色 |
| `startConnection`、`endConnection` | コネクタの接続 |

回転は保存されている値のまま読むので、360 は 360、-90 は -90 と読みます。Excel の反転コマンドは反転のフラグを切り替え、回転を (360 − r) mod 360 にします。

`adjustValues` は、図形が指定する調整ハンドル（`adj` など）の名前から DrawingML の生の値への対応で、なければ `{}` です。プリセットが定義する調整ハンドルだけを 1 回ずつ並べるので、保存で残るものと一致します。それ以外の調整ハンドルは保存時に省かれます。

`textVert` は `ShapeTextVert`（`Horz`、`Vert`、`Vert270`、`EaVert`、`WordArtVert`、`WordArtVertRtl`、`MongolianVert`）で、図形が指定していなければ `null` になり、Excel は横書きで描きます。

テキストフレームのフィールドは、図形が指定していなければ `null` になり、Excel は既定の値で描きます。

| フィールド | 値 | `null` のときの描画 |
| --- | --- | --- |
| `textAnchor` | `ShapeTextAnchor`（`Top`、`Center`、`Bottom`、`Justify`、`Distributed`） | 上 |
| `textAlign` | `ShapeTextAlign`（`Left`、`Center`、`Right`、`Justify`、`Distributed`、`JustifyLow`、`ThaiDistributed`） | 左 |
| `textInsetLeftPt`、`textInsetRightPt` | ポイント | 7.2 |
| `textInsetTopPt`、`textInsetBottomPt` | ポイント | 3.6 |
| `fontSizePt` | ポイント | 11 |
| `fontColor` | `DrawingColor` | スタイルの色 |

`fontSizePt` と `fontColor` は最初の文字列から読み、最初の段落に文字列がなければその段落記号から読みます。単色以外で塗られた文字の `fontColor` も `null` です。コネクタとグループではテキストフレームのフィールドがすべて `null` になり、`textAnchor` と `textAlign` は列挙型にない値のときも `null` になります。

コネクタの `startConnection` と `endConnection` は `{ objectId, siteIndex }` で、その端が接続している同じ描画内の図形と、0 から数えた接続ポイントを表します。接続していない端や、コネクタ以外のオブジェクトでは `null` です。

塗りと線は[グラフの塗りと線のレコード](/ja/workbook/charts#paint)で、変換と Excel が描く色を含む `DrawingColor` として読む `color`、`transparencyPct`、明示的な塗りなし・線なしを表す `none` を持ち、線は端の飾りも持ちます。`other` はレコードで表現できない塗り（グラデーション、パターン、画像）で `true` になり、読み取り専用です。

名前、説明、表示状態、アンカーは、どの種類でも `getDrawingProperties()` で読みます。

### 描画に使われるスタイル

`ShapeProperties` の `fill` と `line` は図形に固有の塗りと線なので、スタイルの塗りと線で描かれる挿入直後の図形では、どちらも `null` です。`shape.getEffectiveStyle()` は `ShapeEffectiveStyle` を返します。図形のスタイル参照をブックの現在のテーマで解決した、実際に描かれる塗り、線、フォントです。未指定を表すメンバーはありません。

| フィールド | 意味 |
| --- | --- |
| `fill` | `ChartFill`。塗りなしは `none: true`、グラデーション、パターン、画像、グループの塗りは `other: true`、それ以外は単色 |
| `line` | 幅（図形もスタイルも指定していなければ 0.75 pt）、破線、端の飾りを持つ `ChartLine`。`none` が `true` なら `widthPt` は `null` |
| `fontScheme` | スタイルが参照するフォントスキーム。スタイルのフォントがなければ `FontScheme.None` |
| `fontColor` | 最初の文字列の単色。なければスタイルの文字色、それもなければ黒 |
| `fontSizePt` | 最初の文字列の文字サイズ。なければ 11 |

書式スキームを持たないテーマは、Excel の既定の書式スキームで解決します。グループや、すでに存在しないオブジェクトでは `getEffectiveStyle()` は `null` を返します。

## 図形の追加

`ws.addShape(spec)` は図形を最前面に追加し、その `Shape` ハンドルを返します。描画のないシートには描画が作られ、既存の描画の内容は保持されます。

挿入は `DrawingPlacementInput` の共通キー（`name`、`description`、`hidden`、`anchor`）を受け取ります。`anchor` は `kind` で指定しない限り 2 セルで、`to*` の範囲か 0 でないサイズが必要で、絶対位置にはなりません。既定値は次のとおりです。

| キー | 既定値・規則 |
| --- | --- |
| `presetGeometry` | `rect` |
| `name` | ロケールでの図形の呼び名とオブジェクト ID から 1 を引いた番号。[既定の名前](#既定の名前)を参照 |
| `fill`、`line` | 省略するか `null` にすると、図形はスタイルの塗りや線で描かれます。`none: true` で明示的な塗りなし・線なしになります |

線やコネクタのジオメトリを `presetGeometry` に指定するとコネクタになり、テキストは持てず、直線コネクタは幅または高さが 0 でもかまいません。

### 挿入で書き込まれるもの

挿入した図形は、Excel の挿入コマンドで作る図形と同じものになります。スタイル参照と Excel の既定のテキスト本体を持ち、その段落記号の言語はブックのプロファイルのロケールから決まります。コネクタはテキスト本体を持ちません。

| 図形 | スタイル |
| --- | --- |
| `rect` や `roundRect` などの閉じたプリセット | テーマのアクセントの塗り、それより暗い枠線、明るい文字 |
| 開いたプリセット（`arc`、かっこと中かっこのプリセット） | 枠線だけで、文字は暗い色 |
| コネクタ | アクセントの線 |
| テキストボックス | 簡素なスタイルに、図形自身の白い塗りと灰色の枠線。`textVert` は `Horz` と読みます |

スタイルは `fill` や `line` を指定しても書き込まれ、指定した塗りや線はその要素だけを置き換えます。塗りだけを指定して挿入した図形は、線をスタイルから描きます。何も描かないようにするには `fill: { none: true }` や `line: { none: true }` を渡します。読み込んだ図形と、以前のバージョンで挿入した図形は、そのまま変わりません。

[図形の更新](#図形の更新)のテキストフレームのキーは挿入時にも指定できます。省略や `null` は指定なしです。

### 既定の名前

`name` を指定せずに挿入した図形には、ブックのプロファイルのロケールで Excel がその図形に使う呼び名、空白、オブジェクト ID から 1 を引いた番号を並べた名前が付きます。対象はテキストボックス、コネクタ、Excel の図形ギャラリーにあるすべてのプリセットです。既定のプロファイルでは次のとおりです。

| 図形 | 新しいシートで最初に付く名前 |
| --- | --- |
| `rect` | `Rectangle 1` |
| `ellipse` | `Oval 1` |
| テキストボックス | `TextBox 1` |
| `straightConnector1` | `Straight Arrow Connector 1` |

日本語のプロファイルでは長方形は `正方形/長方形 1` です。同じロケールの `win-*` と `mac-*` のプロファイルは同じ呼び名を使います。アクションボタンや歯車など、ギャラリーにないプリセットは `Shape <id>` のままで、ID もそのままです。`name` を指定すれば、その名前がそのまま使われます。

名前が既定のままの図形を貼り付けたり複製したりすると、コピーには Excel と同じく呼び名とコピー自身の番号が付きます。Excel で保存したブックの図形も同様です。`Shape <id>` の形の名前はそのままコピーされます。

呼び名は日本語、英語、ドイツ語の Excel for Mac と照合しています。ほかのロケールや Windows のプロファイルでは、個々の呼び名が Excel と異なる場合があります。

レコードで表現できない図形は `other` の塗りや空のフィールドで列挙され、保存してもそのまま通過します。図形は画像と同様に行・列の編集に追随します。

## 図形の更新

`shape.update(patch)` は `patch` に指定したキーだけを適用し、図形の XML の残りはそのまま保ちます。図形のキー（`presetGeometry`、`text`、`textBox`、`fill`、`line`、`rotationDeg`、`flipH`、`flipV`、`adjustValues`、`textVert`、テキストフレームのキー `textAnchor`、`textAlign`、`textInsetLeftPt`、`textInsetTopPt`、`textInsetRightPt`、`textInsetBottomPt`、`fontSizePt`、`fontColor`）と、`update` の共通キー（先に適用されます）を受け取ります。

| キー | 効果 |
| --- | --- |
| `rotationDeg` | 1/60000 度の精度で渡したとおりに保存し、`0` で回転を取り除きます |
| `flipH`、`flipV` | `false` で反転を取り除きます |
| `textVert` | 文字の方向を設定し、`null` で削除します |
| `fill`、`line` | グラフと同じ塗り・線のパッチ（`{ color, transparencyPct, none }`。線は `widthPt`、`dash`、`headEnd`、`tailEnd` も）で、グラフの系列と同じようにマージされます。`null` で図形に固有の塗りや線を削除します |
| `adjustValues` | 次のとおり、調整ハンドルの名前ごとにマージされます |
| `textAnchor` | `ShapeTextAnchor` |
| `textAlign` | `ShapeTextAlign`。すべての段落に書き込みます |
| `textInsetLeftPt` … `textInsetBottomPt` | 有限のポイント値（負の値も可）で、EMU に丸めた値が int32 に収まるもの |
| `fontSizePt` | 1〜4000 ポイント、0.01 ポイント単位。すべての文字列と、存在する段落記号に書き込みます |
| `fontColor` | 色の文字列、`Color`、`DrawingColorInput`。すべての文字列と、存在する段落記号に書き込みます。図形から読んだ `DrawingColor` はそのまま渡せます |

有限でない `rotationDeg` や、およそ ±35791 度を超える値は `StatusCode.InvalidArgument` で失敗します。上の範囲を外れたテキストフレームの値、列挙型にない `textAnchor` や `textAlign`、インデックス色や自動の `fontColor` も同じです。

更新で省略したキーは適用されません。`fill: null` または `line: null` は図形に固有の塗りや線を削除し、`textVert: null` は文字の方向を削除し、テキストフレームのキーの `null` はその指定を削除して Excel の既定で描かれるようにします。ほかのキーは `null` を受け付けません。未知のキーは `TypeError` です。`objectId`、`kind`、`startConnection`、`endConnection` は無視されます。

### テキストの更新

- はじめてテキストを持つ図形には、Excel の既定のテキスト本体が付きます。
- テキストを置き換えても、最後の段落記号の書式は保たれます。
- `getProperties()` で読める値と同じ `text`、`textBox`、`textVert`、テキストフレームのキーは何も書き込みません。図形のプロパティをそのまま渡し直す `shape.update(shape.getProperties())` はどの図形も変えず、読み込んだ図形の文字列の書式もそのまま残ります。
- コネクタとグループは、変わらない値のキーは受け付け、読める値と異なるテキストのキーは `StatusCode.InvalidArgument` で拒否します。

## 調整値

`adjustValues` は調整ハンドルの名前ごとにマージされます。数値はその値を設定し、`null` は削除してプリセットの既定値に戻し、指定しなかったものは保たれます。`presetGeometry` を変えるとすべての調整値が消え、そのあとでパッチの `adjustValues` が適用されます。

追加と更新のどちらでも、次の場合は失敗します。

| 条件 | 結果 |
| --- | --- |
| 不正な名前 | `StatusCode.InvalidArgument` |
| 図形のプリセットが定義していない名前（`rect` のように調整ハンドルを持たないプリセットではすべての名前） | `StatusCode.InvalidArgument` |
| プリセット図形でない図形への指定 | `StatusCode.InvalidArgument` |
| 65 個以上の指定 | `StatusCode.SecurityResourceLimit` |

名前を検査するのは、Excel がそのようなガイドを含むファイルを開かないためです。

## コネクタ

編集によるコネクタの切り離しと引き直しは次のとおりです。

| 編集 | コネクタへの影響 |
| --- | --- |
| コネクタの変形を変える反転や回転、コネクタの移動 | Excel と同じく、両端を接続先の図形から切り離します |
| 左上の角を動かさないサイズ変更 | 接続は保たれます |
| 移動とサイズ変更を 1 つのパッチで行う | 移動として扱います |
| 図形、それを含むグループ、それがある行の削除 | その図形に接続していたコネクタの端はすべて切り離されます。コネクタの形ともう一方の端はそのまま残ります |
| 図形や画像の位置、サイズ、回転、反転、プリセット、調整値、またはそのグループのアンカーを変えて、コネクタが接続している接続点が動く | Excel と同じくコネクタも動きます |

両端が接続された直線のコネクタは 2 つの接続点の間に引き直され、反転は向きに合わせて設定されます。

両端が接続されたカギ線と曲線のコネクタは、Excel と同じく 2 つの図形の回転前の枠を回り込むように引き直されます。

- 最初の曲がり角は始点と終点側の図形の中ほどに来て、折り返す必要がある場合は図形から 18 pt 外側を通ります。
- 長さ 0 の辺は 1 pt として扱います。
- 線分の数（2〜5）と調整値は、2 つの接続点が図形から出る向きで決まります。
- 2 つの図形が重なっている場合、経路は両方の向こう側を通り、離れる図形と入る図形だけを避けます。
- 出ていく経路や戻る経路をふさぐ図形があると、5 本の線分で回り込みます。

図形の接続点の一覧にない番号の接続点に付いた端は、どちらの図形が動いても位置を保ちますが、コネクタは引き直されます。その端は右向きに出て、回り込む図形はないものとして扱われます。もう一方の端が実在する接続点に付いていれば、その接続点に付いて動きます。そのため `bentConnector4` のようなカギ線コネクタが、3 本の線分の `bentConnector3` になることがあります。範囲外の番号は書かれたとおりに保存されます。

片端だけが接続されたコネクタは、その端の移動量だけ、もう一方の端も含めて移動し、プリセットと調整値を保ちます。

## 図形の削除

`ws.removeDrawing(shape)` は図形、コネクタ、グループを子ごと削除します。

## 例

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
shape.update({ text: 'Approved', rotationDeg: 0, fontSizePt: 14 })
const props = shape.getProperties()
console.log(shape.getDrawingProperties().name) // Rounded Rectangle 1
console.log(props.text, props.fill.color.base.argb.toString(16), props.fontSizePt) // Approved fffff2cc 14
console.log(props.line, shape.getEffectiveStyle().line.widthPt) // null 1.5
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
    shape.update(text="Approved", rotation_deg=0, font_size_pt=14)
    props = shape.get_properties()
    print(shape.get_drawing_properties().name)  # Rounded Rectangle 1
    print(props.text, hex(props.fill.color.base.argb), props.font_size_pt)  # Approved 0xfffff2cc 14.0
    print(props.line, shape.get_effective_style().line.width_pt)  # None 1.5
```

:::

## 図形の色

図形の色はグラフの色と同じく、入力では `'#RRGGBB'` 文字列、`Color`、または変換付きの基本色を受け取り、読み出しでは `DrawingColor` です。更新で省略したキーは変更されません。

## 図形のバインディング

Python は `add_shape()` に `ShapeInput` を、`shape.update()` にキーワード引数（`preset_geometry`、`fill`、`line`、`adjust_values`、`text_vert`、`text_anchor`、`text_align`、`text_inset_left_pt` … `text_inset_bottom_pt`、`font_size_pt`、`font_color`、`anchor` など）を渡します。キーワード引数の既定値は `UNCHANGED` で、`fill=None` は図形に固有の塗りを削除します。`ChartFill(none=True)` と `ChartLine(none=True)` は塗りなし・線なしで描きます。列挙型は `ShapeTextAnchor`（`TOP` など）と `ShapeTextAlign`（`LEFT` など）です。`list_shapes()` は `Shape` ハンドルのリストを返し、`shape.get_properties()` は `ShapeProperties` を、`shape.get_effective_style()` は `ShapeEffectiveStyle` を返します。グループや削除済みのオブジェクトでは `None` です。

C の呼び出しは次のとおりです。

- `fm_sheet_get_drawing_object_count` と `_at`（全種類の列挙）
- `fm_sheet_get_shape`
- `fm_sheet_add_shape`（`fm_drawing_anchor_t` を埋め込んだ `fm_shape_spec_t`）
- `fm_sheet_update_shape`（`fm_shape_patch_t`）
- `fm_sheet_get_shape_effective_style`（`fm_shape_effective_style_info_t` に書き込みます）
- 共通フィールド用の `fm_sheet_update_drawing`
- `fm_sheet_remove_drawing`

読み出しのレコードは `fm_shape_info_t` です。文字の位置と配置は `fm_shape_text_anchor_t` と `fm_shape_text_align_t` で、図形が指定していなければ `FM_SHAPE_TEXT_ANCHOR_ABSENT` と `FM_SHAPE_TEXT_ALIGN_ABSENT` を読みます。

## 次に読むもの

- [スライサー](/ja/workbook/slicers) ─ テーブルスライサーと、それが絞り込むテーブル
- [スパークライン](/ja/workbook/sparklines) ─ スパークライングループとその参照元
- [画像と描画](/ja/workbook/images) ─ すべての種類に共通する描画のメンバーと画像のバイト列
- [グラフ](/ja/workbook/charts) ─ グラフの読み取り、作成、編集と、系列のセル値への解決
