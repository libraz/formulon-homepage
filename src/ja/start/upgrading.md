---
description: 1.0 より前の Formulon のバージョン方針と、JavaScript・Python のコードを 0.19 リリースへ移行する手順、変更されたメンバーをまとめます。
---

# アップグレード

## バージョン方針

Formulon は 1.0 より前の段階です。マイナーリリース（0.18 から 0.19 など）では API が非互換に変わることがあります。パッチリリース（0.19.0 から 0.19.1 など）では変わりません。破壊的な変更はすべて [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) の BREAKING に載り、旧名と現在の名前の対応表が付きます。正確なバージョンを指定してインストールし、移行の前に、今のバージョンから新しいバージョンまでの CHANGELOG を読んでください。

## 0.19 への移行

0.19 リリースには、2 組の破壊的な変更があります。1 組目は、新しい命名、`Sheet` ハンドルのクラス、状態を返す代わりに例外を投げる呼び出しで、CHANGELOG の Name migration と Sheet handles に書かれています。2 組目は、パッチ、部分更新、引数の形を JavaScript と Python でそろえるもので、このページが扱います。背景の規則は [API の規約](/ja/start/api-rules) にあります。削除された形に別名は残していません。

1. 新しいバージョンを指定してインストールします。
2. TypeScript ではコンパイラーを実行します。下の表のキーや型の名前の変更は、ほとんどがコンパイルエラーになります。
3. 型のない JavaScript と Python では、表のパターンをコード内で検索します。実行時にだけ失敗する変更もあります。未知のキーは `TypeError` になり、旧名のキーワード引数を渡した呼び出しも `TypeError` です。
4. テストを実行します。

### JavaScript

| 変更前 | 現在 |
| --- | --- |
| `table.update({ rect, ... })`（型は `TableUpdateInput`） | `table.update({ range, ... })`（型は `TablePatch`）。`range` は A1 文字列か、テーブル自身のシートの `SheetRect` |
| `TableProperties.headerRowCount`、`totalsRowCount`（数値） | `headerRow`、`totalsRow`（真偽値）。`TableInput` と同じ名前 |
| `updateSparklineGroup(index, spec)` と `updateProtectedRange(ref, spec)` は、省略したフィールドを既定値に戻していた | 部分更新。省略したキーは値が保たれ、`ranges` や `sparklines` を省略すると保存済みのものが残る。空の配列は `InvalidArgument` |
| パッチの未知のキーは無視されていた | 未知のキーは、どの深さでも `TypeError` |
| 消去できないキーへの `null`（`Shape.update` は無視していた） | `TypeError`。`null` を受け付けるのは消去できるキーだけで、`fillKind` と `lineKind` では「変更なし」の意味 |
| `anchorKind`（または `fromRow`）なしでアンカーのキーを渡した `Shape.update` と `Slicer.update` は、何も適用しなかった | `TypeError` |
| `slicer.update({ name })` は `InvalidArgument` だった | `name` と、更新できないほかのキーは無視される。読み取ったレコードをそのまま渡し直せる |
| `ChartDataSource.kind` は文字列だった | `ChartSourceKind` の数値。`None` は 0、`Ref` は 1、`Literal` は 2 |
| `pivot.addFieldSharedItem(field, cacheIndex, false)` | `pivot.addFieldSharedItem(field, cacheIndex, { visible: false })` |
| `cache.setWorksheetSource({ present: true, ref, sheet })` と `{ present: false }` | `cache.setWorksheetSource({ ref, sheet })` と `cache.setWorksheetSource(null)` |
| `pivot.setAnchor(rect)` | 引数名が `range` になった。型は変わらない |

```js
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ ref: 'A1:C10', sheet: 'Sheet1' })
  cache.setWorksheetSource(null) // ソースを消去する
} finally {
  wb.dispose()
}
```

### Python

| 変更前 | 現在 |
| --- | --- |
| `shape.update(...)` と `slicer.update(...)` は `None` を「変更なし」に使っていた | 引数の既定値は `formulon.UNCHANGED`。`None` は `Slicer.update(style=None)` では消去、`fill_kind` と `line_kind` では変更なし、それ以外では `TypeError` |
| 引き金になるキーなしでアンカーのキーを渡すと、何も適用されなかった | `TypeError` |
| `picture.set_anchor(row=2, col=0)`、`add_picture(..., row=0, col=0)`、`add_chart(..., row=14, col=0)` | `DrawingAnchor` を渡す。`picture.set_anchor(DrawingAnchor(row=2, col=0))`、`add_picture(data, anchor=DrawingAnchor(row=0, col=0))` |
| データクラスの `ThemeColorsInput`、`ThemeScriptFontInput`、`PhoneticPropertiesInput`、`ChartPreviewOverridesInput` | キーワード引数。`set_theme_colors(colors=...)`、`set_theme_script_font(major=..., script=..., typeface=...)`、`set_cell_phonetic_properties(row, col, font_id=..., type=..., alignment=...)`、`chart.get_preview(source=..., ...)` |
| `set_selection(SheetSelection(...))` | `set_selection(active_row=..., active_col=..., ranges=...)` |
| `cache.set_worksheet_source(PivotWorksheetSource(...))` | `cache.set_worksheet_source(ref=..., sheet=..., name=...)`。`set_worksheet_source(None)` で消去 |
| `set_field_date_group(field, periods, calendar, ...)` の位置引数 | `field_index` より後の引数はキーワード専用 |
| `update_sparkline_group(...)` と `update_protected_range(...)` | 既定値が `UNCHANGED` のキーワード専用の部分更新。`ranges=()` は `InvalidArgument`、`ranges=UNCHANGED` は保存済みの範囲を残す |
| 矩形の引数をキーワードで渡すときの名前がまちまちだった | `range`（`get_values(range)`、`add_merge(range)`、`set_cell_format(range, ...)` など）か、`add_data_table(rect, ...)` のように JavaScript のフィールド名。壊れるのは、その引数をキーワードで渡している呼び出しだけ |
| `TableProperties.header_row_count`、`totals_row_count` | `header_row`、`totals_row`（真偽値） |
| `ChartDataSource.kind` が `"none"`、`"ref"`、`"literal"` | `IntEnum` の `ChartSourceKind` |
| `ProtectedRange` の文字列フィールド（`password`、`algorithm_name`、`hash_value`、`salt_value`、`security_descriptor`）は、ない場合 `None` だった | JavaScript と同じ `""` |
| `formulon.LIB` | パッケージ直下の名前空間から削除。パッケージの関数を使う |

## 追加されたもの

- `FormulonOptions.wasm` は、モジュールのバイト列か `WebAssembly.Module` を受け取ります。Worker など、`formulon.wasm` の場所を指定できない環境向けです。
- `convertCivilToSerial` と `convertSerialToCivil`（Python は `convert_civil_to_serial` と `convert_serial_to_civil`）は、暦の日付時刻と Excel のシリアル値を、どちらの日付システムでも相互変換します。
- `Shape` に `rename`、`setZOrder`、`snapshot` が、`Slicer` に `setZOrder` が加わりました。
- `getCellRectPt` と `getWidthModel` は、省略可能な `mode` を取ります。既定は `GeometryMode.Display` です。
- dispose し忘れた WASM の `Workbook` は、ネイティブパッケージと同じく、ガベージコレクションで解放されることがあります。[API の規約](/ja/start/api-rules#lifetime) を参照してください。
