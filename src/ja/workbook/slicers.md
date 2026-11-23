---
description: ワークシート上のテーブルスライサーの一覧、作成、更新、削除を扱う方法です。
---

# スライサー {#table-slicers}

テーブルスライサーは、画像やグラフの隣に置かれるワークシート上のオブジェクトで、セルの値を持ちません。このページでは、そのハンドルとメンバーを説明します。描画に共通するメンバーは [画像と描画](/ja/workbook/images) を参照してください。

<CellFeatureDemo feature="slicers" />

上のシートでは、formulon-cell がスライサーのパネルを描画し、選択をテーブルのオートフィルターに書き込みます。エンジンはスライサーを保存しますが、描画はしません。

## できること

- シートのスライサーを一覧し、プロパティを読み取る: [スライサーの一覧](#スライサーの一覧)
- テーブルスライサーを作成、更新、削除する: [スライサーの作成](#スライサーの作成)、[スライサーの更新](#スライサーの更新)、[スライサーの削除](#スライサーの削除)

## スライサーの一覧

`ws.listSlicers()` は、シートが持つテーブルスライサーのハンドルを列挙します。スライサーはシートの描画内のフレームの ID である `objectId` で指定し、`ws.slicer(objectId)` がハンドルを返します。

`slicer.getProperties()` は `SlicerProperties` を返します。

| フィールド | 意味 |
| --- | --- |
| `caption` | スライサーのキャプション |
| `cacheName` | スライサーキャッシュ |
| `tableName`、`columnName` | テーブルと列 |
| `styleName` | スタイルがなければ `null` |
| `columnCount` | 項目の列数 |
| `rowHeightPt` | 行の高さ（ポイント） |
| `sortOrder` | `SlicerSortOrder` |
| `crossFilter` | `SlicerCrossFilter` |
| `objectId` | シートの描画内のフレームの ID |

名前とアンカーは `getDrawingProperties()` で読みます。

選択状態はスライサーではなくテーブルの AutoFilter に保存されます。ピボットキャッシュに接続したスライサーは、保存時にそのまま通過し、列挙されません。

## スライサーの作成

`ws.addSlicer(table, column, spec)` は、テーブル（`Table` のハンドルまたはテーブル名）の列に対するスライサーを作成し、その `Slicer` ハンドルを返します。`column` は 0 始まりの位置か列名です。列名は[名前と同じ規則](/ja/workbook/names-links)で解決します。テーブルは別のシートにあってもかまいません。スライサーとキャッシュのパーツ、リレーションシップ、コンテンツタイプ、`Slicer_*` の定義名、描画フレームがまとめて作られます。

`spec` には 2 セルの `anchor`（`fromRow`、`fromCol`、`toRow`、`toCol`、または 0 でないサイズ。オフセットは省略でき、既定は 0 です）が必要です。ほかのキーの既定値は次のとおりです。

| キー | 既定値 |
| --- | --- |
| `name`、`caption` | 列名 |
| `rowHeightPt` | 19 ポイント |
| `columnCount` | 1 |

## スライサーの更新

`slicer.update(patch)` は次を変更します。

| キー | 変更する内容 |
| --- | --- |
| `caption` | キャプション |
| `styleName` | スタイル。`null` で削除します |
| `columnCount` | 項目の列数 |
| `rowHeightPt` | 行の高さ |
| 並べ替え順、クロスフィルター | 並べ替え順とクロスフィルター |
| `description`、`hidden`、`anchor` | `update` の共通キー |

名前は変更できません。パッチの `objectId`、`cacheName`、`tableName`、`columnName` は無視されるので、`getProperties()` のレコードをそのまま渡し直せます。

更新は次の場合に失敗します。

| 条件 | 結果 |
| --- | --- |
| 未知のキー | `TypeError` |
| `styleName` と `description` 以外のキーの `null` | `TypeError` |
| 空の `styleName` | `StatusCode.InvalidArgument` |

## スライサーの削除

`ws.removeDrawing(slicer)` はスライサーをフレームごと削除し、それを使うスライサーがなくなればキャッシュも削除します。最後の描画オブジェクトだった場合は、シートの描画も削除します。テーブルやシートの削除、スライサーのフレームの下にある行・列の削除でも、それに結び付いたスライサーが同じように削除されます。

読み込んだスライサーは、すべてのパーツとともに再保存で保持され、フレームは行・列の編集に追随します。移動のみでサイズを変えないフレームは高さと幅を保ち、上端を含む行や列を削除すると Excel と同じく削除した先頭の位置へ移ります。絶対位置のフレームは動きません。

## スライサーの保存とバインディング

`.xlsx` から読み込んだテーブルスライサーは `.xlsb` に書き出されず、`deferredFeatureCount` に計上されます。

Python では `list_slicers()`、`add_slicer(table, column, SlicerInput(...))`（`anchor` は必須の `DrawingAnchorInput` です）、`slicer.update()`、`remove_drawing()` を使います。

C の呼び出しは次のとおりです。

- `fm_sheet_get_slicer`
- `fm_sheet_add_slicer`（`fm_slicer_spec_t`）
- `fm_sheet_update_slicer`（`fm_slicer_patch_t`）
- `fm_sheet_remove_drawing`

読み出しのレコードは `fm_slicer_info_t` です。スライサーは `fm_sheet_get_drawing_object_count` と `_at` で列挙します。

## 次に読むもの

- [テーブルと AutoFilter](/ja/workbook/tables-autofilter) ─ スライサーが絞り込むテーブル
- [図形](/ja/workbook/shapes) ─ 描画の図形、テキストボックス、コネクタ
- [スパークライン](/ja/workbook/sparklines) ─ スパークライングループとその参照元
- [画像と描画](/ja/workbook/images) ─ すべての種類に共通する描画のメンバー
