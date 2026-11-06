---
description: Excel のピボットテーブルをピボットキャッシュから作成して設定し、getPivotLayout() で投影結果を読み取り、定義を読み戻す方法を説明します。
---

# PivotTable

ピボットテーブルは、元データの列とレコードを保持する **ピボットキャッシュ** と、それらをシート上で分類・集計する **ピボットテーブル** から構成されます。最初にキャッシュを作成し、ワークシートソースを設定してからピボットテーブルを作成・設定してください。

Formulon は、設定済みのキャッシュをワークシートのセルへ投影します。ピボットの作成時や編集時に、レポートが起点のセルへ書き込まれ、`ws.getPivotLayout(pivot)` は同じ投影結果をセルの一覧として返します。キャッシュやそのレコードを変更すると、ピボットは保留状態になります（`ws.isPivotProjectionPending(pivot)`）。`ws.projectPivot(pivot)` でレポートを書き込み直します。`pivot` を取るメソッドはどれも、ピボットの番号（`ws.listPivots()` での位置）か名前を受け取るので、`ws.getPivotLayout('SalesSummary')` と書けます。同名のピボットがあれば最初のものが使われ、存在しない名前は `StatusCode.NotFound` を投げます。元シートからピボットキャッシュを再構築したり、外部接続を実行したりはしません。新規キャッシュの内容は明示的に設定し、宣言したワークシートソースは元データと一致させます。

ピボット項目のグループ化、ラベル、順序は、ワークブックで選択した Excel 互換性プロファイルを使います。Mac プロファイルは各ロケールの実測照合順序を使い、Windows プロファイルは Windows Excel 365 ja-JP で実測した Windows の単語順を使います。プロファイルは実行時の状態で、ワークブックには保存されません。詳しくは [テキスト照合](/ja/compatibility/text-collation) を参照してください。

キャプションフィルター（`LabelContains`、`LabelBeginsWith`、および保存された begins / ends / contains 条件とその否定条件）は、実行中のプロファイルの compare 照合順序で SEARCH と同じワイルドカード照合を行います。大文字・小文字、幅、かなは 1 文字ずつ折りたたみ、`*` は任意の連続、`?` は 1 文字、`~` は次のワイルドカードを文字どおり扱うエスケープです。読み込んだピボットは更新時に保存済みのワイルドカードパターンを照合し、API で設定したラベルフィルターも同じ規則を使います。

## 単純な集計を作成する

この例では、`Region` / `Product` / `Sales` のキャッシュを作り、行の階層と合計値を `E1` を起点に設定します。ワークシートソースとキャッシュレコードに同じ見出しとデータ行を入れるため、Excel で更新してもソースが食い違いません。エンジンは投影したレポートを起点からシートへ書き込むので `E1` は `Row Labels` になり、`getPivotLayout()` は同じセルを種別と階層の深さつきで、ホストでの表示用に返します。C ABI を直接使う場合、`PivotAxis.Row` は `0`、`PivotAxis.Value` は `2`、`PivotAggregation.Sum` は `0` です。

::: code-group

```ts [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)

const cacheId = wb.addPivotCache()
wb.setPivotCacheWorksheetSource(cacheId, { present: true, ref: 'A1:C3', sheet: 'Sheet1' })
ws.setValues('A1', [
  ['Region', 'Product', 'Sales'],
  ['East', 'Widget', 10],
  ['West', 'Gadget', 30],
])
wb.addPivotCacheField(cacheId, 'Region')
wb.addPivotCacheField(cacheId, 'Product')
wb.addPivotCacheField(cacheId, 'Sales')

const rows = [
  ['East', 'Widget', 10], ['West', 'Gadget', 30],
]
for (const [region, product, sales] of rows) {
  const record = wb.addPivotCacheRecord(cacheId)
  wb.setPivotCacheRecordValue(cacheId, record, 0, region)
  wb.setPivotCacheRecordValue(cacheId, record, 1, product)
  wb.setPivotCacheRecordValue(cacheId, record, 2, sales)
}

const pivot = ws.addPivot({ name: 'SalesSummary', cacheId, anchorRow: 0, anchorCol: 4 })
const regionField = ws.addPivotField(pivot, { sourceName: 'Region', axis: PivotAxis.Row })
const productField = ws.addPivotField(pivot, { sourceName: 'Product', axis: PivotAxis.Row })
const salesField = ws.addPivotField(pivot, { sourceName: 'Sales', axis: PivotAxis.Value })
ws.setPivotRowFieldOrder(pivot, [regionField, productField])
const fmt = wb.addNumFmt('#,##0.00')
ws.addPivotDataField(pivot, {
  name: 'Sum of Sales', fieldIndex: salesField, aggregation: PivotAggregation.Sum,
  numberFormat: String(fmt),
})
ws.updatePivotField(pivot, salesField, { numberFormat: String(fmt) })

const layout = ws.getPivotLayout(pivot)
const labels = layout.cells.map((cell) => cell.value.text).filter(Boolean)
if (!labels.includes('East') || !labels.includes('West')) throw new Error('Pivot row labels are missing')
console.log(labels, ws.getValue('E1').text) // E1 holds the projected header
```

```python [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotFieldInput,
    PivotWorksheetSource, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    cache_id = wb.add_pivot_cache()
    wb.set_pivot_cache_worksheet_source(cache_id, PivotWorksheetSource(ref='A1:C3', sheet='Sheet1'))
    ws.set_values('A1', [
        ['Region', 'Product', 'Sales'],
        ['East', 'Widget', 10],
        ['West', 'Gadget', 30],
    ])
    wb.add_pivot_cache_field(cache_id, 'Region')
    wb.add_pivot_cache_field(cache_id, 'Product')
    wb.add_pivot_cache_field(cache_id, 'Sales')

    for region, product, sales in [('East', 'Widget', 10), ('West', 'Gadget', 30)]:
        record = wb.add_pivot_cache_record(cache_id)
        wb.set_pivot_cache_record_value(cache_id, record, 0, region)
        wb.set_pivot_cache_record_value(cache_id, record, 1, product)
        wb.set_pivot_cache_record_value(cache_id, record, 2, sales)

    pivot = ws.add_pivot(name='SalesSummary', cache_id=cache_id, anchor_row=0, anchor_col=4)
    region_field = ws.add_pivot_field(pivot, PivotFieldInput(source_name='Region', axis=PivotAxis.ROW))
    product_field = ws.add_pivot_field(pivot, PivotFieldInput(source_name='Product', axis=PivotAxis.ROW))
    sales_field = ws.add_pivot_field(pivot, PivotFieldInput(source_name='Sales', axis=PivotAxis.VALUE))
    ws.set_pivot_row_field_order(pivot, [region_field, product_field])
    fmt_id = wb.add_num_fmt('#,##0.00')
    ws.add_pivot_data_field(pivot, PivotDataFieldInput(
        name='Sum of Sales', field_index=sales_field, aggregation=PivotAggregation.SUM,
        number_format=str(fmt_id),
    ))
    ws.update_pivot_field(pivot, sales_field, number_format=str(fmt_id))

    layout = ws.get_pivot_layout(pivot)
    labels = [cell.value.text for cell in layout.cells if cell.value.text]
    if 'East' not in labels or 'West' not in labels:
        raise RuntimeError('Pivot row labels are missing')
    print(labels, ws.get_value('E1').text)
```

:::

ワークブックの座標はすべて 0 始まりです。キャッシュの値は、セルごとに 1 回の `setPivotCacheRecordValue`（Python は `set_pivot_cache_record_value`）で書きます。`value` の型（`number`、`string`、`boolean`、`null`、`ErrorValue`）から型別の書き込みを選び、`{ date: true }` は数値を日付のシリアル値として扱います（ほかの型では `TypeError`）。共有アイテムの `addPivotCacheFieldSharedItem(cacheId, field, value, { date })` も同じ形です。そのためピボットの起点 `anchorRow: 0, anchorCol: 4` は `E1` です。新規ピボットを保存するにはキャッシュソースの設定が必要です。設定なしでは Excel が修復を提案するパッケージになるため、`save()` は失敗します。起点は投影したレポートの位置を示し、エンジンはそのレポートを `E1` とその周辺のセルへ書き込みます。保存するとピボットテーブルの定義とキャッシュが保持され、Excel が表示と更新を行えます。

以下の短いコードは続きとして実行する例です。上の完全な例のセットアップの後、ワークブックを開いたまま挿入するか、新しいワークブックでセットアップを繰り返してください。

### キャッシュ項目をインデックスで指定する

手動フィルターをキャッシュの共有項目インデックスに結び付ける場合は、`ws.addPivotFieldSharedItem()` / `add_pivot_field_shared_item()` を使います。空白の項目を指定できるのはこの形式です。`ws.addPivotFieldItem()` に空のラベルを渡しても文字列との比較になるため、空白項目は指定できません。インデックスは OOXML のピボット項目 `x` 属性と同じ 0 始まりです。まだ解決できないインデックスも受け付けますが、その項目ではフィルターされません。評価前にキャッシュを構築しておくと、意図した項目に一致します。

::: code-group

```ts [JavaScript]
ws.addPivotFieldSharedItem(pivot, /*fieldIndex*/ 0, /*cacheIndex*/ 2, false)
```

```python [Python]
ws.add_pivot_field_shared_item(pivot, 0, 2, visible=False)  # field_index=0、cache_index=2
```

:::

## 試してみる

下の小さな売上表でピボットを試せます。元の行は読み取り専用の `formulon-cell` グリッドに表示し、同じ行をピボットキャッシュに読み込んでいます。行フィールド、任意の列フィールド、集計方法を選ぶとピボットを組み直し、エンジンが返すレイアウトのセルを表示します。結果はページが描画したもので、シートには書き込まれません。

<PivotDemo />

## 投影結果を調べる

`ws.getPivotLayout(pivot)` / `get_pivot_layout()` は、投影した `rect`（なければ `null`）と `cells` を返します。各セルは `row`、`col`、`value`、`kind`（`PivotCellKind`）、`depth`、`fieldName`、`numberFormat` を持ちます。ピボットを評価するだけで、何も書き込みません。エンジンはピボットの作成時や編集時にレポートをワークシートのセルへ書き込みます。キャッシュやレコードを変更すると `ws.isPivotProjectionPending(pivot)` が `true` になり、`ws.projectPivot(pivot)` を実行するまでシートのセルは古いままです。保存するとピボットテーブルの定義とキャッシュが保持され、Excel が表示と更新を行えます。

投影結果のコードも同じライフサイクル規則に従います。ワークブックを開いたまま実行するか、新しいワークブックでセットアップを繰り返してください。

::: code-group

```ts [JavaScript]
const layout = ws.getPivotLayout(pivot)
for (const cell of layout.cells) console.log(cell.row, cell.col, cell.value)
```

```python [Python]
layout = ws.get_pivot_layout(pivot)
for cell in layout.cells:
    print(cell.row, cell.col, cell.value)
```

:::

## 既存のピボットを設定する

構造を変える設定ごとに、ピボットを持つ `Sheet` ハンドルの個別のメソッドがあり、`(pivot, …)` を受け取ります。`pivot` は番号か名前です。フィールドやアイテムのプロパティは、パッチを取る `updatePivotField` と `updatePivotItem` の 1 回の呼び出しで変更します。省略したキーは値を保ち、`null` は消去できるキーを消去します。表に別名がない限り、Python では snake_case の名前を使います。

| 作業 | JavaScript（`ws`） |
| --- | --- |
| コンパクト・表形式・アウトライン形式 | `setPivotReportLayout`、`getPivotReportLayout`（Python は `set_pivot_report_layout`） |
| 総計、名前、配置先 | `setPivotGrandTotals`、`setPivotName`、`setPivotAnchor` |
| フィールドの配置と順序 | `setPivotFieldAxis`、`setPivotRowFieldOrder`、`setPivotColumnFieldOrder` |
| 並べ替え | `setPivotFieldSort` |
| 小計 | `addPivotFieldSubtotalFn`、`clearPivotFieldSubtotalFns`、`updatePivotField({ subtotalTop })` |
| フィールドのプロパティ | `updatePivotField(pivot, field, { customName, numberFormat, defaultSubtotal, insertBlankRow, fillDownLabels, showAll, subtotalTop })`（Python は `update_pivot_field(pivot, field, custom_name=…)`） |
| アイテムの表示・非表示 | `addPivotFieldItem`、`addPivotFieldSharedItem`、`updatePivotItem(pivot, field, item, { visible, showDetail, caption })`、`clearPivotFieldItems` |
| 値フィールド | `addPivotDataField`、`setPivotDataField`、`clearPivotDataFields` |
| ラベルフィルターと値フィルター | `addPivotFilter`、`listPivotFilters`、`removePivotFilter`、`clearPivotFilters` |
| 日付のグループ化 | `setPivotFieldDateGroup`、`clearPivotFieldDateGroup` |

### 定義を読み戻す

ピボットの定義は、セッション内で作ったものでもファイルから読み込んだものでも読み戻せます。ゲッターはいずれも `Sheet` ハンドルのメソッドで `pivot`（番号か名前）を受け取り、Python は snake_case を使います。

| 読み取る内容 | JavaScript（`ws`） | Python |
| --- | --- | --- |
| シート上のピボット、名前、キャッシュ ID | `listPivots`（各要素は `{ name, cacheId }`）、`getPivotName`、`getPivotCacheId` | `list_pivots`、`get_pivot_name`、`get_pivot_cache_id` |
| 総計 | `getPivotGrandTotals`（`rows`、`columns`） | `get_pivot_grand_totals` |
| テーブルスタイル | `getPivotStyleInfo` | `get_pivot_style_info` |
| 軸の順序 | `getPivotRowFieldOrder`、`getPivotColumnFieldOrder` | `get_pivot_row_field_order`、`get_pivot_column_field_order` |
| フィールドとアイテム | `listPivotFields`、`listPivotFieldItems`、`getPivotFieldItem` | `list_pivot_fields`、`list_pivot_field_items`、`get_pivot_field_item` |
| データフィールド | `listPivotDataFields` | `list_pivot_data_fields` |
| フィルター | `listPivotFilters` | `list_pivot_filters` |

`listPivotFields()` は、各フィールドの `axis`（どの軸にも置かれていなければ `null`）、並べ替え、表示形式、日付グループ、小計を返します。`defaultSubtotal` / `default_subtotal` は自動小計を表示するかどうかで、カスタムの集計関数があるときは常に `false` です。`subtotalFns` / `subtotal_fns` はそれらの関数を `PivotAggregation` の昇順で並べたものです。`listPivotDataFields()` は `PivotDataFieldInput` と同じメンバーを返し、未設定の `showAsBaseField` / `showAsBaseItem` は `null` です。

`ws.setPivotStyleInfo(pivot, patch)` / `set_pivot_style_info()` は、テーブルスタイル名と、行見出し・列見出し・縞模様（行）・縞模様（列）・最後の列の各トグルを設定します。省略したキーは値を保ちます。新しいピボットは、行見出し・列見出し・最後の列をオンにした `PivotStyleLight16` で始まります。定義にスタイル要素がない場合、`getPivotStyleInfo()` は `null`（Python は `None`）を返します。

名前を指定せずに追加または置換したデータフィールドには、プロファイルのピボット用語から名前が付きます。英語のプロファイルでは `Sum of Sales`、`ja_JP` では `合計 / Sales` です。

`ws.setPivotFieldSort(pivot, fieldIndex, order, { byField })`（Python は `set_pivot_field_sort(pivot, field_index, order, by_field=None)`、C は `fm_sheet_set_pivot_field_sort`）は `PivotSortOrder` を受け取ります。`Descending`（`0`）、`Ascending`（`1`）、`Manual`（`2`）のいずれかで、Python では `PivotSortOrder.DESCENDING` / `ASCENDING` / `MANUAL`、C では `FM_PIVOT_SORT_DESCENDING` / `_ASCENDING` / `_MANUAL` です。それ以外の値は拒否されます。`Manual` はフィールドのアイテムを `addPivotFieldItem()` で追加した順に保ち、by-field キーは取りません。保存時は `sortType="manual"` になります。それ以外の順序では、by-field キーが空ならラベルで並べ替えます。ラベルで追加したアイテムはキャッシュの共有アイテムのうち同じラベルのものに結び付くため、保存される `<item x>` はキャッシュと一致します。

`addPivotField()` と `setPivotFieldAxis()` は、行フィールドと列フィールドの順序をフィールドの配置先に合わせて保ちます。行軸や列軸に追加したフィールドは、順序を別に設定しなくても表示されます。ピボットのフィールドはキャッシュのフィールドと位置で対応するため、`addPivotField()` が返すインデックスはキャッシュフィールドの位置で、同じ元の名前を再び追加するとそのフィールドを更新します。`setPivotRowFieldOrder()` / `setPivotColumnFieldOrder()` は軸のメンバー全体を設定し、リストに含めなかったフィールドは軸から外れ、重複するインデックスは拒否されます。`clearPivotFields()` は両方の順序を空にし、フィールドを削除します。

`subtotalTop` は Python、Node、WASM のバインディングで、Excel と同じく `true` が既定です。グループの小計はそのグループの見出し行に置かれます。`false` にすると、コンパクト形式とアウトライン形式ではグループをラベルだけの行で始め、ロケールに合わせた表記の「<アイテム> Total」行で閉じます。カスタム小計関数を持つフィールドでは、各小計行に UI ロケールの表記で関数名が付き（例: `East Max`）、行の順序は Excel の固定の関数順に従います。関数が 2 つ以上あるときは、`subtotalTop` の値にかかわらず小計はグループの下に置かれます。

`PivotDataFieldInput.showAs` / `show_as` は `PercentOf`、`PercentOfRunningTotal`、`RankAscending`、`RankDescending` にも対応します。基準アイテムが必要なモードでは `showAsBaseField` / `show_as_base_field` と `showAsBaseItem` / `show_as_base_item` を指定します。総計を非表示にしている場合、「総計に対する比率」と「インデックス」はテーブル全体の集計値で割ります。読み込んだ x14 `pivotShowAs` の値と `subtotalHiddenItems` は保存時に保持されます。

::: warning フィルターの設定と往復保存
`ws.addPivotFilter()` で追加したフィルターは `getPivotLayout()` と `GETPIVOTDATA` に効き、`save()` で書き出され、再読み込み後も `listPivotFilters()` に現れます。フィルターには、保持する値の種類として `valueKind`（`Int`、`Double`、`Text`）が必要で、指定がないと拒否されます。読み込んだ `<filters>` ブロックは、`valueEqual`、`valueNotEqual`、`valueGreaterThan`、`valueGreaterThanOrEqual`、`valueLessThan`、`valueLessThanOrEqual`、`valueBetween`、`valueNotBetween` の 8 種類すべてを保存時に保持します。
:::

### 日付を明示した日数単位でグループ化する

`ws.setPivotFieldDateGroup(pivot, fieldIndex, { periods, calendar, intervalDays, start, end })` は、Excel の「グループ化」コマンドと同じように日付フィールドをグループ化します。`periods` は `PivotDatePeriod` のビット（`Seconds`、`Minutes`、`Hours`、`Days`、`Months`、`Quarters`、`Years`）の組み合わせで、各期間はグループ用のフィールドとしてピボットキャッシュの末尾に細かい順に追加されます。`PivotDatePeriod.Days` で `intervalDays` を 1 より大きくすると、Excel の日数間隔によるグループ化です。週専用の粒度はないため、7 日単位なら `intervalDays: 7` / `interval_days=7` を使います。以下のコードは、`OrderDate` フィールドを持つ別のピボットを前提にしています。`dateField` には、そのフィールドを追加したときに返されたインデックスを渡します。`calendar` の既定は `PivotCalendar.Gregorian`、`intervalDays` は `1`、`start` / `end` は `NaN` で、`NaN` ならフィールドのデータ最小値を開始値、データ最大値に 1 日を加えた値を終了値として自動設定します。`start` / `end` を明示する場合は Excel のシリアル値です。ラベルは単位区間の日付範囲になり、明示した範囲より前後の値は `<start` / `>end` と表示されます。単位が 0、`Days` 以外の期間と組み合わせた 1 より大きい日数間隔、開始値が終了値より後、空または未知のマスク、日付以外を含むフィールドは `StatusCode.InvalidArgument` で拒否されます。

日付フィールドのインデックスには `addPivotField()` / `add_pivot_field()` の戻り値を使います。

::: code-group

```ts [JavaScript]
ws.setPivotFieldDateGroup(pivot, dateField, {
  periods: PivotDatePeriod.Days,
  calendar: PivotCalendar.Gregorian,
  intervalDays: 7,
})
```

```python [Python]
ws.set_pivot_field_date_group(
    pivot, date_field, PivotDatePeriod.DAYS, PivotCalendar.GREGORIAN,
    interval_days=7,
)
```

:::

ピボットフィールドとデータフィールドの表示形式は書式コードではなく、10 進数の `numFmtId` 文字列で指定します。組み込み ID、または先に `wb.addNumFmt()` / `add_num_fmt()` で登録した書式コードの ID を使ってください。その他の空でない文字列は拒否され、ID はピボットパーツに書き込まれます。上の例はその登録と設定を示しています。

## フィールド名、範囲、再計算

フィールド名は 1 つのピボットフィールドに一意に解決できなければなりません。同じ名前が異なるフィールドに使われている場合、フィルターの設定は曖昧な名前を既存のフィルターを変更せずに拒否します。値フィルターで未知のフィールド名を指定した場合も設定時に拒否されます。`GETPIVOTDATA` は、フィールド名が曖昧な場合に `#REF!` を返します。

ピボットの起点と描画範囲はワークシートのグリッド内に収める必要があるため、新しい範囲外の起点は拒否されます。行または列の挿入によってピボットテーブル全体がグリッド外へ押し出された場合、エンジンはそのピボットを削除します。削除されたピボットを読む `GETPIVOTDATA` は、再計算後に `#REF!` を返します。

キャッシュレコード、フィールド、レイアウト、フィルター、データフィールドの変更、ピボットの追加・削除などの作成操作は、ピボット結果に依存する数式セルを再計算待ちにし、派生レイアウトを無効化します。`recalc()` の後は `GETPIVOTDATA` が変更後の結果を読み取ります。削除したピボットを同じ起点に作り直すと、依存する数式が再計算待ちに戻り、次の再計算で値を回復できます。

## 境界

- 新規キャッシュは、宣言したワークシート範囲から自動でデータを取り込みません。フィールドとレコードを明示的に追加します。
- ソース範囲は有効なワークブックを保存するためのメタデータであり、キャッシュ更新を予約するものではありません。
- 外部接続とピボットキャッシュの再計算は、Formulon のローカル計算モデルの対象外です。
- 既存のピボットテーブルは読み取り・変更・投影・保持ができます。XLSB の `pivotCacheDefinition`、`pivotCacheRecords`、ピボットテーブルのパーツは、レコード形式が対応済みであれば評価します。未計測の形式は推測せずスキップします。文書化されたモデルの外にある機能を含むファイルでは、元のワークブックとの互換性検査を続けてください。

## 次に読むもの

- [ワークブック操作](/ja/workbook/operations) ─ より広いワークブック編集 API
- [ファイル形式](/ja/workbook/file-formats) ─ ピボットテーブル / ピボットキャッシュの保持境界
- [対象外の機能](/ja/compatibility/non-goals) ─ 外部接続とローカルエンジンの範囲
