---
description: Excel のピボットテーブルをピボットキャッシュから作成して設定し、pivot.getLayout() で投影結果を読み取り、定義を読み戻す方法を説明します。
---

# PivotTable

ピボットテーブルは、元データの列とレコードを保持する **ピボットキャッシュ** と、それらをシート上で分類・集計する **ピボットテーブル** から構成されます。最初にキャッシュを作成し、ワークシートソースを設定してからピボットテーブルを作成・設定してください。

Formulon は、設定済みのキャッシュをワークシートのセルへ投影します。ピボットの作成時や編集時に、レポートが起点のセルへ書き込まれ、`pivot.getLayout()` は同じ投影結果をセルの一覧として返します。キャッシュやそのレコードを変更すると、ピボットは保留状態になります（`pivot.isProjectionPending()`）。`pivot.project()` でレポートを書き込み直します。`ws.addPivot(input)` は `Pivot` ハンドルを返し、既存のピボットは `ws.pivot(ref)` または `ws.listPivots()` で同じハンドルが得られます。`ref` はピボットの番号（`ws.listPivots()` での位置）、名前、または `Pivot` なので、`ws.pivot('SalesSummary').getLayout()` と書けます。同名のピボットがあれば最初のものが使われ、存在しない名前は `StatusCode.NotFound` を投げます。ハンドルは、ピボットが追加・削除されても対象のピボットに追随し、失敗した編集のあとも使い続けられます。`ws.removePivot(ref)` でピボットを削除すると、`sheet` 以外のメンバーはすべて `StatusCode.NotFound` を投げます。キャッシュも同じく `PivotCache` ハンドルで、`wb.addPivotCache()` が返し、`wb.pivotCache(id)` と `wb.listPivotCaches()` で取得します。元シートからピボットキャッシュを再構築したり、外部接続を実行したりはしません。新規キャッシュの内容は明示的に設定し、宣言したワークシートソースは元データと一致させます。

ピボット項目のグループ化、ラベル、順序は、ワークブックで選択した Excel プロファイルを使います。Mac プロファイルは各ロケールの実測照合順序を使い、Windows プロファイルは Windows Excel 365 ja-JP で実測した Windows の単語順を使います。プロファイルは実行時の状態で、ワークブックには保存されません。詳しくは [テキスト照合](/ja/compatibility/text-collation) を参照してください。

キャプションフィルター（`LabelContains`、`LabelBeginsWith`、および保存された begins / ends / contains 条件とその否定条件）は、実行中のプロファイルの compare 照合順序で SEARCH と同じワイルドカード照合を行います。大文字・小文字、幅、かなは 1 文字ずつ折りたたみ、`*` は任意の連続、`?` は 1 文字、`~` は次のワイルドカードを文字どおり扱うエスケープです。読み込んだピボットは更新時に保存済みのワイルドカードパターンを照合し、API で設定したラベルフィルターも同じ規則を使います。

## 単純な集計を作成する

この例では、`Region` / `Product` / `Sales` のキャッシュを作り、行の階層と合計値を `E1` を起点に設定します。ワークシートソースとキャッシュレコードに同じ見出しとデータ行を入れるため、Excel で更新してもソースが食い違いません。エンジンは投影したレポートを起点からシートへ書き込むので `E1` は `Row Labels` になり、`pivot.getLayout()` は同じセルを種別と階層の深さつきで、ホストでの表示用に返します。C ABI を直接使う場合、`PivotAxis.Row` は `0`、`PivotAxis.Value` は `2`、`PivotAggregation.Sum` は `0` です。

::: code-group

```ts [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)

ws.setValues('A1', [
  ['Region', 'Product', 'Sales'],
  ['East', 'Widget', 10],
  ['West', 'Gadget', 30],
])

const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'A1:C3', sheet: 'Sheet1' })
for (const name of ['Region', 'Product', 'Sales']) cache.addField(name)
for (const [region, product, sales] of [['East', 'Widget', 10], ['West', 'Gadget', 30]]) {
  const record = cache.addRecord()
  cache.setRecordValue(record, 0, region)
  cache.setRecordValue(record, 1, product)
  cache.setRecordValue(record, 2, sales)
}

const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'E1' })
const regionField = pivot.addField({ fieldIndex: 'Region', axis: PivotAxis.Row })
const productField = pivot.addField({ fieldIndex: 'Product', axis: PivotAxis.Row })
const salesField = pivot.addField({ fieldIndex: 'Sales', axis: PivotAxis.Value })
pivot.setRowFieldOrder([regionField, productField])
pivot.addDataField({
  name: 'Sum of Sales', fieldIndex: salesField, aggregation: PivotAggregation.Sum,
  numberFormat: '#,##0.00',
})

const layout = pivot.getLayout()
const labels = layout.cells.map((cell) => cell.value).filter(Boolean)
if (!labels.includes('East') || !labels.includes('West')) throw new Error('Pivot row labels are missing')
console.log(labels, ws.getValue('E1')) // E1 holds the projected header
```

```python [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [
        ['Region', 'Product', 'Sales'],
        ['East', 'Widget', 10],
        ['West', 'Gadget', 30],
    ])

    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='A1:C3', sheet='Sheet1'))
    for name in ('Region', 'Product', 'Sales'):
        cache.add_field(name)
    for region, product, sales in [('East', 'Widget', 10), ('West', 'Gadget', 30)]:
        record = cache.add_record()
        cache.set_record_value(record, 0, region)
        cache.set_record_value(record, 1, product)
        cache.set_record_value(record, 2, sales)

    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='E1'))
    region_field = pivot.add_field(PivotFieldInput(field_index='Region', axis=PivotAxis.ROW))
    product_field = pivot.add_field(PivotFieldInput(field_index='Product', axis=PivotAxis.ROW))
    sales_field = pivot.add_field(PivotFieldInput(field_index='Sales', axis=PivotAxis.VALUE))
    pivot.set_row_field_order([region_field, product_field])
    pivot.add_data_field(PivotDataFieldInput(
        name='Sum of Sales', field_index=sales_field, aggregation=PivotAggregation.SUM,
        number_format='#,##0.00',
    ))

    layout = pivot.get_layout()
    labels = [cell.value for cell in layout.cells if cell.value]
    if 'East' not in labels or 'West' not in labels:
        raise RuntimeError('Pivot row labels are missing')
    print(labels, ws['E1'])
```

:::

キャッシュの値は、セルごとに 1 回の `cache.setRecordValue`（Python は `set_record_value`）で書きます。`value` の型（`number`、`string`、`boolean`、`null`、`Date`、`ErrorValue`）から型別の書き込みを選びます。`Date` は日付として、数値は数値として保存され、Python の `date` と `datetime` も同じ扱いです。共有アイテムの `cache.addFieldSharedItem(field, value)` も同じ形です。レイアウトのセルの `value` はネイティブな値で、日付ラベルはシリアル値として読めます。日付かどうかは `numberFormat` で分かります。`listFieldSharedItems()` の各要素は `isDate`（Python は `is_date`）を持ち、日付アイテムの `value` はシリアル値です。ピボットの `anchor` はレポート左上のセルで、`'E1'` のような A1 形式のセル、または 0 始まりの `{ row: 0, col: 4 }`（Python は `CellAddress`）で指定します。新規ピボットを保存するにはキャッシュソースの設定が必要です。設定なしでは Excel が修復を提案するパッケージになるため、`save()` は失敗します。起点は投影したレポートの位置を示し、エンジンはそのレポートを `E1` とその周辺のセルへ書き込みます。保存するとピボットテーブルの定義とキャッシュが保持され、Excel が表示と更新を行えます。

以下の短いコードは続きとして実行する例です。上の完全な例のセットアップの後、ワークブックを開いたまま挿入するか、新しいワークブックでセットアップを繰り返してください。

### キャッシュ項目をインデックスで指定する

手動フィルターをキャッシュの共有項目インデックスに結び付ける場合は、`pivot.addFieldItem(field, { cacheIndex })` / `add_field_item(field, cache_index=...)` を使います。空白の項目を指定できるのはこの形式です。`pivot.addFieldItem()` に空のラベルを渡しても文字列との比較になるため、空白項目は指定できません。インデックスは OOXML のピボット項目 `x` 属性と同じ 0 始まりです。まだ解決できないインデックスも受け付けますが、その項目ではフィルターされません。評価前にキャッシュを構築しておくと、意図した項目に一致します。

::: code-group

```ts [JavaScript]
pivot.addFieldItem(/*fieldIndex*/ 0, { cacheIndex: 2 }, { visible: false })
```

```python [Python]
pivot.add_field_item(0, cache_index=2, visible=False)  # field_index=0
```

:::

## 試してみる

下の小さな売上表でピボットを試せます。元の行は読み取り専用の `formulon-cell` グリッドに表示し、同じ行をピボットキャッシュに読み込んでいます。行フィールド、任意の列フィールド、集計方法を選ぶとピボットを組み直し、エンジンが返すレイアウトのセルを表示します。結果はページが描画したもので、シートには書き込まれません。

<PivotDemo />

## 投影結果を調べる

`pivot.getLayout()` / `get_layout()` は、投影した `range`（なければ `null`）と `cells` を返します。各セルは `row`、`col`、`value`、`kind`（`PivotCellKind`）、`depth`、`fieldName`、`numberFormat` を持ちます。ピボットを評価するだけで、何も書き込みません。エンジンはピボットの作成時や編集時にレポートをワークシートのセルへ書き込みます。キャッシュやレコードを変更すると `pivot.isProjectionPending()` が `true` になり、`pivot.project()` を実行するまでシートのセルは古いままです。保存するとピボットテーブルの定義とキャッシュが保持され、Excel が表示と更新を行えます。

投影結果のコードも同じライフサイクル規則に従います。ワークブックを開いたまま実行するか、新しいワークブックでセットアップを繰り返してください。

::: code-group

```ts [JavaScript]
const layout = pivot.getLayout()
for (const cell of layout.cells) console.log(cell.row, cell.col, cell.value)
```

```python [Python]
layout = pivot.get_layout()
for cell in layout.cells:
    print(cell.row, cell.col, cell.value)
```

:::

## 既存のピボットを設定する

構造を変える設定ごとに、`Pivot` ハンドルの個別のメソッドがあります。フィールドやアイテムのプロパティは、パッチを取る `updateField` と `updateFieldItem` の 1 回の呼び出しで変更します。省略したキーは値を保ち、`null` は消去の形があるキー（フィールドの `customName`、`numberFormat`、`sortByField`、アイテムの `caption`）を消去します。パッチ全体を先に検査してから原子的に適用するため、拒否されたキーがあれば何も変わらず、空のパッチも何も変えません。フィールドとアイテムは、追加の呼び出しが返したインデックスで指定します。フィールドの引数にはキャッシュフィールドのソース名（`'Region'`、大文字小文字は区別しません）も使え、`addField`、`addDataField` とフィルターの `fieldIndex` も同様です。表に別名がない限り、Python では snake_case の名前を使います。

| 作業 | JavaScript（`pivot`） |
| --- | --- |
| コンパクト・表形式・アウトライン形式 | `setReportLayout`、`getReportLayout`（Python は `set_report_layout`） |
| 総計、名前、配置先 | `updateGrandTotals`、`rename`、`setAnchor` |
| フィールドの配置と順序 | `setFieldAxis`、`setRowFieldOrder`、`setColumnFieldOrder`、`setPageFieldOrder` |
| 並べ替え | `setFieldSort` |
| 小計 | `setFieldSubtotalFunctions`、`updateField(field, { subtotalTop })` |
| フィールドのプロパティ | `updateField(field, { customName, numberFormat, defaultSubtotal, insertBlankRow, fillDownLabels, showAll, subtotalTop, sortOrder, sortByField, showDetail })`（Python は `update_field(field, custom_name=…)`） |
| アイテムの表示・非表示 | `addFieldItem`、`updateFieldItem(field, item, { visible, showDetail, caption })`、`clearFieldItems` |
| 値フィールド | `addDataField`、`setDataField`、`clearDataFields` |
| ラベルフィルターと値フィルター | `addFilter`、`listFilters`、`removeFilter`、`clearFilters` |
| 日付のグループ化 | `setFieldDateGroup`（`null` でグループ化を解除） |

### 定義を読み戻す

ピボットの定義は、セッション内で作ったものでもファイルから読み込んだものでも読み戻せます。ゲッターはいずれも `Pivot` ハンドルのメソッドで、Python は snake_case を使います。

| 読み取る内容 | JavaScript | Python |
| --- | --- | --- |
| シート上のピボット | `ws.listPivots()`（ハンドル） | `ws.list_pivots()` |
| 名前、キャッシュ | `pivot.name`、`pivot.getCache()` | `pivot.name`、`pivot.get_cache()` |
| 定義をレコードで | `pivot.getProperties()`（`PivotProperties`: `name`、`cacheId`、`reportLayout`、`grandTotals`、`styleOptions`） | `pivot.get_properties()` |
| 総計 | `getGrandTotals`（`rows`、`columns`） | `get_grand_totals` |
| テーブルスタイル | `getStyleOptions` | `get_style_options` |
| 軸の順序 | `getRowFieldOrder`、`getColumnFieldOrder`、`getPageFieldOrder` | `get_row_field_order`、`get_column_field_order`、`get_page_field_order` |
| フィールドとアイテム | `listFields`、`getField`、`listFieldItems`、`getFieldItem` | `list_fields`、`get_field`、`list_field_items`、`get_field_item` |
| データフィールド | `listDataFields`、`getDataField` | `list_data_fields`、`get_data_field` |
| フィルター | `listFilters`、`getFilter` | `list_filters`、`get_filter` |
| キャッシュのセル | `cache.getRecordValue(recordIndex, fieldIndex)` | `cache.get_record_value` |

`getPageFieldOrder()` と `setPageFieldOrder(indices)`（Python は `get_page_field_order`、`set_page_field_order`）は、行と列の順序と同じ方法でページ軸のフィールドを読み書きします。Values レベルはここでは `InvalidArgument` で、保存したファイルにはこの順序でページフィールドが並びます。

`pivot.listFields()` は、各フィールドの `axis`（どの軸にも置かれていなければ `null`）、並べ替え、表示形式、日付グループ、小計を返します。`defaultSubtotal` / `default_subtotal` は自動小計を表示するかどうかで、カスタムの集計関数があるときは常に `false` です。`subtotalFns` / `subtotal_fns` はそれらの関数を `PivotAggregation` の昇順で並べたものです。`pivot.listDataFields()` は `PivotDataFieldInput` と同じメンバーを返し、未設定の `showAsBaseField` / `showAsBaseItem` は `null` です。

`pivot.updateStyleOptions(patch)` / `update_style_options()` は、テーブルスタイル名と、行見出し・列見出し・縞模様（行）・縞模様（列）・最後の列の各トグルを設定します。省略したキーは値を保ちます。新しいピボットは、ワークブックのテーブルスタイル既定値の `pivotStyle`（未設定なら `PivotStyleLight16`）で、行見出し・列見出し・最後の列をオンにして始まります。定義にスタイル要素がない場合、`getStyleOptions()` は `null`（Python は `None`）を返します。

名前を指定せずに追加または置換したデータフィールドには、プロファイルのピボット用語から名前が付きます。英語のプロファイルでは `Sum of Sales`、`ja_JP` では `合計 / Sales` です。

`pivot.updateField(fieldIndex, { sortOrder, sortByField })`（Python は `update_field(field_index, sort_order=..., sort_by_field=...)`、C は `fm_sheet_update_pivot_field`）は `PivotSortOrder` を受け取ります。`Manual`（`0`。Excel の既定）、`Ascending`（`1`）、`Descending`（`2`）のいずれかで、Python では `PivotSortOrder.MANUAL` / `ASCENDING` / `DESCENDING`、C では `FM_PIVOT_SORT_ORDER_MANUAL` / `_ASCENDING` / `_DESCENDING` です。それ以外の値は拒否されます。`Manual` はフィールドのアイテムを `addFieldItem()` で追加した順に保ち、`sortByField` は取りません。`Manual` と `sortByField` の組み合わせは `StatusCode.InvalidArgument` で、保存時は `sortType="manual"` になります。それ以外の順序では、`sortByField` が `null` か空ならラベルで並べ替えます。`showDetail` はフィールドのすべてのアイテムを展開または折りたたみます。読み取りでは、すべてのアイテムと既定のマーカーが展開されているときだけ `true` です。ラベルで追加したアイテムはキャッシュの共有アイテムのうち同じラベルのものに結び付くため、保存される `<item x>` はキャッシュと一致します。

`addField()` と `setFieldAxis()` は、行フィールドと列フィールドの順序をフィールドの配置先に合わせて保ちます。行軸や列軸に追加したフィールドは、順序を別に設定しなくても表示されます。ピボットのフィールドはキャッシュのフィールドと位置で対応するため、`addField()` が返すインデックスはキャッシュフィールドの位置で、同じ元の名前を再び追加するとそのフィールドを更新します。`setRowFieldOrder()` / `setColumnFieldOrder()` は軸のメンバー全体を設定し、リストに含めなかったフィールドは軸から外れ、重複するインデックスは拒否されます。`clearFields()` は両方の順序を空にし、フィールドを削除します。

`subtotalTop` は Python、Node、WASM のバインディングで、Excel と同じく `true` が既定です。グループの小計はそのグループの見出し行に置かれます。`false` にすると、コンパクト形式とアウトライン形式ではグループをラベルだけの行で始め、ロケールに合わせた表記の「<アイテム> Total」行で閉じます。カスタム小計関数を持つフィールドでは、各小計行に UI ロケールの表記で関数名が付き（例: `East Max`）、行の順序は Excel の固定の関数順に従います。関数が 2 つ以上あるときは、`subtotalTop` の値にかかわらず小計はグループの下に置かれます。

`PivotDataFieldInput.showAs` / `show_as` は `PercentOf`、`PercentOfRunningTotal`、`RankAscending`、`RankDescending` にも対応します。基準アイテムが必要なモードでは `showAsBaseField` / `show_as_base_field` と `showAsBaseItem` / `show_as_base_item` を指定します。`showAsBaseItem` はアイテムのインデックス、または `PivotShowAsBase.Previous` / `PivotShowAsBase.Next`（Python は `PivotShowAsBase.PREVIOUS` / `NEXT`）で、基準を指定していないときは両方とも `null`（Python は `None`）です。総計を非表示にしている場合、「総計に対する比率」と「インデックス」はテーブル全体の集計値で割ります。読み込んだ x14 `pivotShowAs` の値と `subtotalHiddenItems` は保存時に保持されます。

::: warning フィルターの設定と往復保存
`pivot.addFilter()` で追加したフィルターは `pivot.getLayout()` と `GETPIVOTDATA` に効き、`save()` で書き出され、再読み込み後も `pivot.listFilters()` に現れます。フィルターは演算対象を `value` で指定します。値フィルターでは数値、ラベルフィルターでは文字列で、合わないものは `StatusCode.InvalidArgument` で拒否されます。範囲を取る種類（`ValueBetween`、`LabelBetween`、`DateBetween` とその `Not` 形）は上限を `valueHigh` に指定し、ほかの種類は `valueHigh` を指定できません。`listFilters()` は、フィルターが持たない演算対象を `null` で返します。読み込んだ `<filters>` ブロックは、`valueEqual`、`valueNotEqual`、`valueGreaterThan`、`valueGreaterThanOrEqual`、`valueLessThan`、`valueLessThanOrEqual`、`valueBetween`、`valueNotBetween` の 8 種類すべてを保存時に保持します。
:::

### 日付を明示した日数単位でグループ化する

`pivot.setFieldDateGroup(fieldIndex, { periods, calendar, intervalDays, start, end })`（Python は `set_field_date_group(field_index, PivotDateGroupInput(...))`）は、Excel の「グループ化」コマンドと同じように日付フィールドをグループ化します。`periods` は `PivotDatePeriod` のビット（`Seconds`、`Minutes`、`Hours`、`Days`、`Months`、`Quarters`、`Years`）の組み合わせで、各期間はグループ用のフィールドとしてピボットキャッシュの末尾に細かい順に追加されます。`PivotDatePeriod.Days` で `intervalDays` を 1 より大きくすると、Excel の日数間隔によるグループ化です。週専用の粒度はないため、7 日単位なら `intervalDays: 7` / `interval_days=7` を使います。以下のコードは、`OrderDate` フィールドを持つ別のピボットを前提にしています。`dateField` には、そのフィールドを追加したときに返されたインデックスを渡します。`calendar` の既定は `PivotCalendar.Gregorian`、`intervalDays` は `1` です。`start` / `end` を省略すると、フィールドのデータ最小値を開始値、データ最大値に 1 日を加えた値を終了値として自動設定します。明示する場合は `CivilTime` か `Date`（Python は `date` か `datetime`）で、ローカルの年月日時分秒として読みます。ラベルは単位区間の日付範囲になり、明示した範囲より前後の値は `<start` / `>end` と表示されます。単位が 0、`Days` 以外の期間と組み合わせた 1 より大きい日数間隔、開始値が終了値より後、空または未知のマスク、日付以外を含むフィールドは `StatusCode.InvalidArgument` で拒否されます。`pivot.setFieldDateGroup(fieldIndex, null)`（Python は `set_field_date_group(field_index, None)`）はグループ化を解除し、グループ化されていないフィールドでは何もしません。

日付フィールドのインデックスには `pivot.addField()` の戻り値を使います。

::: code-group

```ts [JavaScript]
pivot.setFieldDateGroup(dateField, {
  periods: PivotDatePeriod.Days,
  calendar: PivotCalendar.Gregorian,
  intervalDays: 7,
})
```

```python [Python]
pivot.set_field_date_group(
    date_field,
    PivotDateGroupInput(periods=PivotDatePeriod.DAYS, calendar=PivotCalendar.GREGORIAN, interval_days=7),
)
```

:::

ピボットフィールドとデータフィールドの表示形式は、`#,##0.00` や `0.0%` のような書式コードで、コードそのものを渡します。組み込みの書式もコードで指定します。書式コードとして有効でない文字列は拒否されます。

## 計算フィールドと計算アイテム

計算フィールドは、ほかのキャッシュフィールドに対する数式を値とするキャッシュフィールドです。`cache.addCalculatedField(name, formula)`（Python は `add_calculated_field`）は、最後のキャッシュフィールドとして追加し、そのインデックスを返します。数式は英語の正規形で書き、名前を指定できるのはキャッシュフィールドだけです。空白を含む名前は `'Net Amt'` のように引用符で囲みます。追加したフィールドは、名前を指定して通常のフィールドと同じようにピボットへ配置します。`cache.setCalculatedFieldFormula(fieldIndex, formula)` は数式を置き換え、`cache.removeCalculatedField(fieldIndex)` はそのフィールドと、すべてのピボットにあるその値フィールドを削除します。

計算アイテムは、1 つのフィールドのアイテムに対する数式です。`cache.addCalculatedItem(fieldIndex, name, formula)` はキャッシュフィールド `fieldIndex` に追加し、計算順での位置を返します。数式で名前を指定できるのは、そのフィールドが共有アイテムとして持っているアイテムで、`East`、`'North East'`、`Region[East]`、`Region[2]`、`Region[-1]` のように書きます。`cache.listCalculatedItems()` はアイテムを計算順に列挙し（`fieldIndex`、`name`、先頭に `=` が付く `formula`、`scoped`）、`cache.setCalculatedItemFormula(index, formula)` と `cache.removeCalculatedItem(index)` は 1 件を変更し、`cache.moveCalculatedItem(index, newIndex)` は順序を入れ替えます。Python では `list_calculated_items`、`set_calculated_item_formula`、`remove_calculated_item`、`move_calculated_item` です。

::: code-group

```ts [JavaScript]
cache.addCalculatedField('Bonus', 'Sales*0.1')
const bonusField = pivot.addField({ fieldIndex: 'Bonus', axis: PivotAxis.Value })
pivot.addDataField({ name: 'Sum of Bonus', fieldIndex: bonusField, aggregation: PivotAggregation.Sum })

cache.addFieldSharedItem(0, 'East')
cache.addFieldSharedItem(0, 'West')
cache.addCalculatedItem(0, 'Total', 'East+West')
console.log(cache.listCalculatedItems()[0].formula) // =Region[East]+Region[West]
```

```python [Python]
cache.add_calculated_field('Bonus', 'Sales*0.1')
bonus_field = pivot.add_field(PivotFieldInput(field_index='Bonus', axis=PivotAxis.VALUE))
pivot.add_data_field(PivotDataFieldInput(
    name='Sum of Bonus', field_index=bonus_field, aggregation=PivotAggregation.SUM,
))

cache.add_field_shared_item(0, 'East')
cache.add_field_shared_item(0, 'West')
cache.add_calculated_item(0, 'Total', 'East+West')
print(cache.list_calculated_items()[0].formula)  # =Region[East]+Region[West]
```

:::

キャッシュのそれ以外の状態も、同じハンドルから扱えます。`cache.getRecordCount()` と `cache.clearRecords()`（Python は `get_record_count`、`clear_records`）は、レコード数を返し、レコードを破棄します。`cache.listFieldSharedItems(fieldIndex)` と `cache.clearFieldSharedItems(fieldIndex)` は、1 つのフィールドの共有アイテムを読み出し、破棄します。`cache.getWorksheetSource()` は `setWorksheetSource` で設定した参照元を返し、なければ `null`（Python は `None`）を返します。`cache.getOptions()` / `cache.updateOptions(patch)` は `saveData`、`refreshOnLoad`、`missingItemsLimit` を読み書きします（`missingItemsLimit` は `0` で保持なし、最大 `1048576`、自動は JavaScript では `null`、Python では `-1`）。省略したメンバーは値を保ちます。Python ではキーワード引数で渡します（`cache.update_options(refresh_on_load=True)`）。`wb.removePivotCache(cache)`（Python は `remove_pivot_cache`）はキャッシュを削除します。ピボットがまだ参照している間は失敗します。

ピボット自身にもオプションがあります。`pivot.getOptions()` / `pivot.updateOptions(patch)`（Python は `get_options` / `update_options`）はピボットテーブルのオプションを読み書きし、`pivot.updateField(fieldIndex, { showDetail })` はフィールド全体を展開または折りたたみ、`pivot.getDataFieldDefaultName(fieldIndex, aggregation)` は新しい値フィールドに付く名前を返します。`pivot.showDetails('F2')`（または `showDetails(row, col)`、Python は `show_details`）は、値セルの元になったレコードをピボットのシートの前に挿入した新しいシートへ書き出し、そのシートを返します。

## フィールド名、範囲、再計算

フィールド名は 1 つのピボットフィールドに一意に解決できなければなりません。同じ名前が異なるフィールドに使われている場合、フィルターの設定は曖昧な名前を既存のフィルターを変更せずに拒否します。値フィルターで未知のフィールド名を指定した場合も設定時に拒否されます。`GETPIVOTDATA` は、フィールド名が曖昧な場合に `#REF!` を返します。

ピボットの起点と描画範囲はワークシートのグリッド内に収める必要があるため、新しい範囲外の起点は拒否されます。行または列の挿入によってピボットテーブル全体がグリッド外へ押し出された場合、エンジンはそのピボットを削除します。削除されたピボットを読む `GETPIVOTDATA` は、再計算後に `#REF!` を返します。

キャッシュレコード、フィールド、レイアウト、フィルター、データフィールドの変更、ピボットの追加・削除などの作成操作は、ピボット結果に依存する数式セルを再計算待ちにし、派生レイアウトを無効化します。次の計算、つまり Auto モードの次の読み出しか `recalc()` の後に、`GETPIVOTDATA` が変更後の結果を読み取ります。削除したピボットを同じ起点に作り直すと、依存する数式が再計算待ちに戻り、次の計算で値を回復できます。

## 境界

- 新規キャッシュは、宣言したワークシート範囲から自動でデータを取り込みません。フィールドとレコードを明示的に追加します。
- ソース範囲は有効なワークブックを保存するためのメタデータであり、キャッシュ更新を予約するものではありません。
- 外部接続とピボットキャッシュの再計算は、Formulon のローカル計算モデルの対象外です。
- 既存のピボットテーブルは読み取り・変更・投影・保持ができます。XLSB の `pivotCacheDefinition`、`pivotCacheRecords`、ピボットテーブルのパーツは、レコード形式が対応済みであれば評価します。未計測の形式は推測せずスキップします。文書化されたモデルの外にある機能を含むファイルでは、元のワークブックとの互換性検査を続けてください。

## 次に読むもの

- [ワークブック操作](/ja/workbook/operations) ─ より広いワークブック編集 API
- [ファイル形式](/ja/workbook/file-formats) ─ ピボットテーブル / ピボットキャッシュの保持境界
- [対象外の機能](/ja/compatibility/non-goals) ─ 外部接続とローカルエンジンの範囲
