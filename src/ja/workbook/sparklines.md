---
description: ワークシート上のスパークライングループとその参照元の読み取り、追加、更新、削除を扱う方法です。
---

# スパークライン {#sparkline-groups}

スパークライングループは、セル内に小さなグラフを表示するワークシート上のオブジェクトで、セルの値を持ちません。このページでは、グループのフィールド、参照元、メンバーを説明します。

## できること

- スパークライングループとその参照元を読み取る: [スパークライングループの読み取り](#スパークライングループの読み取り)、[参照元の指定](#参照元の指定)
- スパークライングループを追加、更新、削除する: [グループの追加・更新・削除](#グループの追加・更新・削除)

## スパークライングループの読み取り

`ws.listSparklineGroups()` は、シートのワークシート拡張リストにある `x14:sparklineGroups` を、文書内の順序で列挙します。`SparklineGroup` は次のフィールドを持ちます。

| フィールド | 意味 |
| --- | --- |
| `type` | `SparklineType`: `Line`、`Column`、`Stacked` |
| 色 | 系列・負の値・軸・マーカー・先頭・末尾・最高・最低の各色 |
| 切り替え | 対応する `markers`、`high`、`low`、`first`、`last`、`negative` の切り替え |
| `displayXAxis`、`displayHidden` | 軸と非表示セルの表示 |
| `minAxisType`、`maxAxisType`、`manualMin`、`manualMax` | 軸のスケール |
| `dateAxis`、`dateAxisRange` | 日付軸 |
| `lineWidthPt` | 線の太さ。単位はポイント |
| `emptyCellsAs` | `BlanksAs` の `Zero`、`Gap`、`Span`。属性がなければ `Zero` |
| `sparklines` | グループのスパークライン |

`kind` が `ColorKind.None` の色は未設定で、境界値が設定されていない `manualMin` / `manualMax` は `null` です。

各 `Sparkline` は、データの `source` と、それを表示する `location` セルです。読み取りと入力は次のように異なります。

| フィールド | 読み取り | 入力で受け取る値 |
| --- | --- | --- |
| `source` | `SheetRect`。保存された範囲のテキストを解析できない場合は `null` で、往復のために保存テキストは保持されます | `SheetRect` かシート修飾付きの A1 形式の範囲（修飾のないものは受け取るシートで解決されます） |
| `location` | `CellAddress` | `CellAddress` か A1 形式のセル |
| `dateAxisRange` | `SheetRect`。グループに日付範囲がない場合や保存テキストを解析できない場合は `null` | `SheetRect`、A1 形式の範囲、`null` |

## 参照元の指定

スパークラインの `source` とグループの `dateAxisRange` は、Excel と同じく 1 つの参照か定義済みの名前です。`addSparklineGroup` と `updateSparklineGroup` は次のように扱い、拒否する形を含むブックは Excel も拒否します。

| 入力 | 結果 |
| --- | --- |
| 1 つの参照または定義名 | 受け付けます |
| 3-D 参照、別のブックの範囲 | 受け付けます |
| `#REF!` | 受け付け、参照元のないスパークラインとして保存します |
| `null` | データ範囲のないスパークラインとして保存します |
| 和集合、構造化参照、式、シート修飾付きの `#REF!` | `StatusCode.InvalidArgument` |
| 空の文字列 | `StatusCode.InvalidArgument` |

## グループの追加・更新・削除

`ws.addSparklineGroup(spec)` はグループを末尾に追加してその ID（`SparklineGroupId`）を返します。`spec.sparklines` には 1 つ以上のスパークラインが必要で、省略した他のフィールドは新規の折れ線グループの既定値になります。

`ws.updateSparklineGroup(group, patch)` は部分更新です。`group` は ID か位置です。省略したキーは値が保たれ、`null` で消去できるのは `manualMin`、`manualMax`、`dateAxisRange` と 8 つの色だけです（ほかのキーは `TypeError`）。`listSparklineGroups()` のレコードをそのまま渡し直せます。

更新は、モデル化された属性、色、日付範囲を書き換え、モデル化されていない属性や子要素（`uid`、未知の拡張）を保持します。`rightToLeft` は最初の点を右端に描く設定で、`.xlsx` と `.xlsb` で読み書きします。`spec.sparklines` を指定するとグループのスパークラインを置き換えます（空にはできず、省略すると保持されます）。

`ws.removeSparklineGroup(group)` はグループを削除します。

グループの `id` は不透明で、ワークブックを開いている間は、追加や削除、行の移動があっても有効で、読み込みのたびに振り直されます。数値は位置で、グループを追加・削除すると後ろの番号がずれます。未知の ID は `StatusCode.NotFound` を投げます。

下のシートで、スパークライングループの種類を切り替え、図形のプリセットと文字を変えてみてください。

<CellFeatureDemo feature="sparkline-types" />

## スパークラインの保存とバインディング

スパークライングループは `.xlsb` にも書き出されます。`.xlsx` から読んだグループで、データ範囲が `.xlsb` に保存できない形のものがあると、保存は `StatusCode.IoFeatureNotWritable` で失敗します。

Python では `list_sparkline_groups()`、`add_sparkline_group()`、`update_sparkline_group()`（キーワード専用で既定値は `UNCHANGED`）、`remove_sparkline_group()` を使います。

C の呼び出しは次のとおりです。

- `fm_sheet_get_sparkline_group_count`
- `fm_sheet_get_sparkline_group_at`
- `fm_sheet_get_sparkline_group`（ID で取得）
- `fm_sheet_get_sparkline_at`
- `fm_sheet_add_sparkline_group`
- `fm_sheet_update_sparkline_group`（`items` 引数がスパークラインを置き換え、`NULL` なら保持します）
- `fm_sheet_remove_sparkline_group`

## 次に読むもの

- [図形](/ja/workbook/shapes) ─ 描画の図形、テキストボックス、コネクタ
- [スライサー](/ja/workbook/slicers) ─ テーブルスライサーと、それが絞り込むテーブル
- [グラフ](/ja/workbook/charts) ─ グラフの読み取り、作成、編集と、系列のセル値への解決
