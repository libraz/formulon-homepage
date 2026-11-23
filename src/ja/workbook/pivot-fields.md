---
description: 既存のピボットテーブルを設定する方法として、フィールドの配置、並べ替え、小計、フィルター、グループ化、値フィールド、計算フィールドと計算アイテムを説明します。
---

# ピボットのフィールド設定

ピボットを作成したあとの設定は、`Pivot` ハンドルの個別の呼び出しで行います。このページでは、その呼び出しの一覧、定義の読み戻し、日付と数値のグループ化、計算フィールドと計算アイテムの追加を説明します。

<CellFeatureDemo feature="pivots" />

## できること

- フィールドの配置、レポートレイアウト、総計を、それぞれ 1 回の呼び出しで設定する: [既存のピボットを設定する](#configure-an-existing-pivot)
- セッション内で作成した定義も、ファイルから読み込んだ定義も読み戻す: [定義を読み戻す](#read-a-definition-back)
- フィールドを並べ替え、展開を制御する: [並べ替えと展開](#並べ替えと展開)
- 値を別の形式で表示する: [値の表示方法](#値の表示方法)
- 日付を明示した日数単位でグループ化する: [日付を明示した日数単位でグループ化する](#group-dates-by-an-explicit-day-interval)
- 数値を範囲でグループ化する: [数値を範囲でグループ化する](#group-numbers-into-ranges)
- 計算フィールドと計算アイテムを追加する: [計算フィールドと計算アイテム](#calculated-fields-and-items)

## 既存のピボットを設定する {#configure-an-existing-pivot}

構造を変える設定ごとに、`Pivot` ハンドルの個別のメソッドがあります。フィールドやアイテムのプロパティは、パッチを取る `updateField` と `updateFieldItem` の 1 回の呼び出しで変更します。

- 省略したキーは値を保ちます。
- `null` は消去の形があるキー（フィールドの `customName`、`numberFormat`、`sortByField`、アイテムの `caption`）を消去します。
- アイテムの `caption` に `''` を渡すと、Excel が保存するのと同じく空のラベルになり、`null` は名前の変更を取り消します。
- フィールドの `customName` と `numberFormat` では、`''` は `null` と同じ意味です。
- パッチ全体を先に検査してから原子的に適用するため、拒否されたキーがあれば何も変わらず、空のパッチも何も変えません。

アイテムは `addFieldItem` が返したインデックスで、フィールドはキャッシュ内の位置で指定します。フィールドの引数にはキャッシュフィールドのソース名（`'Region'`。[名前と同じ規則](/ja/workbook/names-links)で解決します）も使え、`addDataField` とフィルターの `fieldIndex` も同様です。

表に別名がない限り、Python では snake_case の名前を使います。

| 作業 | JavaScript（`pivot`） |
| --- | --- |
| コンパクト・表形式・アウトライン形式 | `setReportLayout`、`getReportLayout`（Python は `set_report_layout`） |
| 総計、名前、配置先 | `updateGrandTotals`、`rename`、`setAnchor` |
| フィールドの配置と順序 | `setFieldAxis`、`setRowFieldOrder`、`setColumnFieldOrder`、`setPageFieldOrder` |
| 並べ替えと展開 | `updateField(field, { sortOrder, sortByField, showDetail })` |
| 小計 | `setFieldSubtotalFunctions`、`updateField(field, { subtotalTop })` |
| フィールドのプロパティ | `updateField(field, { customName, numberFormat, defaultSubtotal, insertBlankRow, fillDownLabels, showAll, subtotalTop, sortOrder, sortByField, showDetail })`（Python は `update_field(field, custom_name=…)`） |
| アイテムの表示・非表示 | `addFieldItem`、`updateFieldItem(field, item, { visible, showDetail, caption })`、`clearFieldItems` |
| 値フィールド | `addDataField`、`setDataField`、`clearDataFields` |
| ラベルフィルターと値フィルター | `addFilter`、`listFilters`、`removeFilter`、`clearFilters` |
| 日付のグループ化 | `setFieldDateGroup`（`null` でグループ化を解除） |
| 数値のグループ化 | `setFieldNumericGroup`（`null` でグループ化を解除） |

### 定義を読み戻す {#read-a-definition-back}

ピボットの定義は、セッション内で作ったものでもファイルから読み込んだものでも読み戻せます。ゲッターはいずれも `Pivot` ハンドルのメソッドで、Python は snake_case を使います。

| 読み取る内容 | JavaScript | Python |
| --- | --- | --- |
| シート上のピボット | `ws.listPivots()`（ハンドル） | `ws.list_pivots()` |
| 名前、キャッシュ | `pivot.name`、`pivot.cache()` | `pivot.name`、`pivot.cache()` |
| 定義をレコードで | `pivot.getProperties()`（`PivotProperties`: `name`、`cacheId`、`reportLayout`、`grandTotals`、`styleOptions`） | `pivot.get_properties()` |
| 総計 | `getGrandTotals`（`rows`、`columns`） | `get_grand_totals` |
| テーブルスタイル | `getStyleOptions` | `get_style_options` |
| 軸の順序 | `getRowFieldOrder`、`getColumnFieldOrder`、`getPageFieldOrder` | `get_row_field_order`、`get_column_field_order`、`get_page_field_order` |
| フィールドとアイテム | `listFields`、`getField`、`listFieldItems`、`getFieldItem` | `list_fields`、`get_field`、`list_field_items`、`get_field_item` |
| データフィールド | `listDataFields`、`getDataField` | `list_data_fields`、`get_data_field` |
| フィルター | `listFilters`、`getFilter` | `list_filters`、`get_filter` |
| グループ化 | `getFieldDateGroup`、`getFieldNumericGroup` | `get_field_date_group`、`get_field_numeric_group` |
| キャッシュのフィールドと型のフラグ | `cache.listFields()` | `cache.list_fields()` |
| キャッシュのセル | `cache.getRecordValue(recordIndex, fieldIndex)` | `cache.get_record_value` |

### ページフィールド

`getPageFieldOrder()` と `setPageFieldOrder(indices)`（Python は `get_page_field_order`、`set_page_field_order`）は、行と列の順序と同じ方法でページ軸のフィールドを読み書きします。Values レベルはここでは `InvalidArgument` で、保存したファイルにはこの順序でページフィールドが並びます。

ページフィールドで 1 つのアイテムだけを表示し、ほかを非表示にすると（`updateFieldItem(field, item, { visible: false })`）、Excel と同じく、レポートの上に `(Multiple Items)` と表示します。ファイルがそのフィールドに複数選択を許可している場合は、アイテムの名前を表示します。

### フィールドと値フィールドの一覧

`pivot.listFields()` は、各フィールドの `axis`（どの軸にも置かれていなければ `null`）、並べ替え、表示形式、小計と、`groupBaseIndex`（`group_base_index`）を返します。

| メンバー | 意味 |
| --- | --- |
| `groupBaseIndex` | グループフィールドならグループ化の元になったフィールドのインデックスで、それ以外は `null` です。 |
| `defaultSubtotal` / `default_subtotal` | 自動小計を表示するかどうかです。カスタムの集計関数があるときは常に `false` です。 |
| `subtotalFunctions` / `subtotal_functions` | それらの関数を `PivotAggregation` の昇順で並べたものです。 |

グループ化の内容は `getFieldDateGroup(field)` と `getFieldNumericGroup(field)` で読み、その方法でグループ化されていなければ `null` が返ります。

`pivot.listDataFields()` は `PivotDataFieldInput` と同じメンバーを返します。未設定の `showAsBaseField` / `showAsBaseItem` は `null` です。

### スタイルオプション

`pivot.updateStyleOptions(patch)` / `update_style_options()` は、テーブルスタイル名と、行見出し・列見出し・縞模様（行）・縞模様（列）・最後の列の各トグルを設定します。

- `styleName`: `null` は名前のないスタイル要素を書き込みます。
- 省略したキーは値を保ち、トグルに `null` を渡すと `TypeError` です。

新しいピボットは、ワークブックのテーブルスタイル既定値の `pivotStyleName`（未設定なら `PivotStyleLight16`）で、行見出し・列見出し・最後の列をオンにして始まります。定義にスタイル要素がない場合、`getStyleOptions()` は `null`（Python は `None`）を返します。

### 値フィールドの名前

名前を指定せずに追加または置換したデータフィールドには、プロファイルのピボット用語から名前が付きます。英語のプロファイルでは `Sum of Sales`、`ja_JP` では `合計 / Sales` です。名前に `''` を渡すと、Excel が保存するのと同じく空の見出しとして保持します。

ほかのデータフィールドの名前や、フィールドの元の名前またはユーザー設定の名前と重なる名前は `StatusCode.AlreadyExists` で失敗し、何も変わりません。空や空白だけの見出しも名前として数えるため、Excel と同じく 2 つ目のデータフィールドに `''` や `' '` を付けることはできません。データフィールドが今の見出しをそのまま保つことはできます。

### 並べ替えと展開

`pivot.updateField(fieldIndex, { sortOrder, sortByField })`（Python は `update_field(field_index, sort_order=..., sort_by_field=...)`、C は `fm_sheet_update_pivot_field`）は `PivotSortOrder` を受け取ります。それ以外の値は拒否されます。

| `PivotSortOrder` | 値 | Python | C |
| --- | --- | --- | --- |
| `Manual` | `0`（Excel の既定） | `PivotSortOrder.MANUAL` | `FM_PIVOT_SORT_ORDER_MANUAL` |
| `Ascending` | `1` | `PivotSortOrder.ASCENDING` | `FM_PIVOT_SORT_ORDER_ASCENDING` |
| `Descending` | `2` | `PivotSortOrder.DESCENDING` | `FM_PIVOT_SORT_ORDER_DESCENDING` |

`Manual` はフィールドのアイテムを `addFieldItem()` で追加した順に保ち、`sortByField` は受け付けません。軸に置いたフィールドはすでにアイテムを並べているので、独自の順序にするには `clearFieldItems(field)` を呼んでから、望む順に追加し直します。`Ascending` や `Descending` を指定した場合は、追加し直したアイテムも並べ替えられます。`Manual` と `sortByField` の組み合わせは `StatusCode.InvalidArgument` で、保存時は `sortType="manual"` になります。

それ以外の順序では、`sortByField` が並べ替えの基準を決めます。

| `sortByField` | 並べ替えの基準 |
| --- | --- |
| `null` か空 | ラベル |
| ピボットテーブルの値フィールド | そのフィールドの合計 |
| ピボットテーブルのどの値フィールドにも一致しない名前 | `StatusCode.NotFound` で失敗します |

この順序は `.xlsx` と `.xlsb` から読み込まれ、更新後も保たれ、どちらの形式にも Excel と同じ形で保存されます。昇順、降順の並べ替えは、ラベルによるものも値フィールドによるものも、Windows と Mac のどちらのプロファイルでも `.xlsb` に書き出します。

`showDetail` はフィールドのすべてのアイテムを展開または折りたたみます。読み取りでは、すべてのアイテムと既定のマーカーが展開されているときだけ `true` です。`updateField` や `updateFieldItem` で折りたたんだアイテムは、自身の行とその集計を残し、その下にある内側のフィールドの行を表示しないので、レポートはその分だけ行が減ります。ファイルから読み込んだピボットテーブルでも、API で作成または更新したピボットテーブルでも同じで、折りたたみは `.xlsx` と `.xlsb` に保存されます。

ラベルで追加したアイテムはキャッシュの共有アイテムのうち同じラベルのものに結び付くため、保存される `<item x>` はキャッシュと一致します。

### 軸とフィールドの順序

`setFieldAxis()` は、行フィールドと列フィールドの順序をフィールドの配置先に合わせて保ちます。行軸や列軸へ移したフィールドは、順序を別に設定しなくても表示されます。`null` を渡すとフィールドはすべての軸から外れ、その値フィールドとフィルターも取り除かれます。

ピボットのフィールドはキャッシュのフィールドと位置で対応するため、フィールドのインデックスはキャッシュフィールドの位置です。

`setRowFieldOrder()` / `setColumnFieldOrder()` は軸のメンバー全体を設定し、リストに含めなかったフィールドは軸から外れ、重複するインデックスは拒否されます。

`clearFields()` はすべてのフィールドを軸から外して順序を空にしますが、フィールド自体は残ります。

### 小計の位置

`subtotalTop` は Python、Node、WASM のバインディングで、Excel と同じく `true` が既定です。グループの小計はそのグループの見出し行に置かれます。

`false` にすると、コンパクト形式とアウトライン形式ではグループをラベルだけの行で始め、ロケールに合わせた表記の `"<item> Total"` 行で閉じます。

カスタム小計関数を持つフィールドでは、各小計行に UI ロケールの表記で関数名が付き（例: `East Max`）、行の順序は Excel の固定の関数順に従います。関数が 2 つ以上あるときは、`subtotalTop` の値にかかわらず小計はグループの下に置かれます。

### 値の表示方法

`PivotDataFieldInput.showAs` / `show_as` は `PercentOf`、`PercentOfRunningTotal`、`RankAscending`、`RankDescending` にも対応します。

基準アイテムが必要なモードでは `showAsBaseField` / `show_as_base_field` と `showAsBaseItem` / `show_as_base_item` を指定します。`showAsBaseItem` はアイテムのインデックス、または `PivotShowAsBase.Previous` / `PivotShowAsBase.Next`（Python は `PivotShowAsBase.PREVIOUS` / `NEXT`）で、基準を指定していないときは両方とも `null`（Python は `None`）です。ファイルから読み込んだ値フィールドでも同じです。

総計を非表示にしている場合、「総計に対する比率」と「インデックス」はテーブル全体の集計値で割ります。読み込んだ x14 `pivotShowAs` の値と `subtotalHiddenItems` は保存時に保持されます。

次の例は、この方法で読み込めるエンジンのリリースが必要なため、まだ実行していません。

<!-- pending-engine: W10 -->
::: code-group

```js no-run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

using loaded = formulon.Workbook.load(wb.save())
const field = loaded.sheet(0).pivot(0).listDataFields()[0]
console.log(field.showAsBaseField, field.showAsBaseItem) // null null
```

```python no-run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B3'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    data = wb.save()

with Workbook.load(data) as loaded:
    field = loaded[0].pivot(0).list_data_fields()[0]
    print(field.show_as_base_field, field.show_as_base_item)  # None None
```

:::

::: warning フィルターの設定と往復保存
`pivot.addFilter()` で追加したフィルターは `pivot.getLayout()` と `GETPIVOTDATA` に効き、`save()` で書き出され、再読み込み後も `pivot.listFilters()` に現れます。

フィルターは演算対象を `value` で指定します。値フィルターでは数値、ラベルフィルターでは文字列で、合わないものは `StatusCode.InvalidArgument` で拒否されます。範囲を取る種類（`ValueBetween`、`LabelBetween`、`DateBetween` とその `Not` 形）は上限を `valueHigh` に指定し、ほかの種類は `valueHigh` を指定できません。`listFilters()` は、フィルターが持たない演算対象を `null` で返します。

読み込んだ `<filters>` ブロックは、`valueEqual`、`valueNotEqual`、`valueGreaterThan`、`valueGreaterThanOrEqual`、`valueLessThan`、`valueLessThanOrEqual`、`valueBetween`、`valueNotBetween` の 8 種類すべてを保存時に保持します。
:::

### 日付を明示した日数単位でグループ化する {#group-dates-by-an-explicit-day-interval}

`pivot.setFieldDateGroup(fieldIndex, { periods, calendar, intervalDays, start, end })`（Python は `set_field_date_group(field_index, PivotDateGroupInput(...))`）は、Excel の「グループ化」コマンドと同じように日付フィールドをグループ化します。

`periods` は `PivotDatePeriod` のビット（`Seconds`、`Minutes`、`Hours`、`Days`、`Months`、`Quarters`、`Years`）の組み合わせで、各期間はグループ用のフィールドとしてピボットキャッシュの末尾に細かい順に追加されます。`PivotDatePeriod.Days` で `intervalDays` を 1 より大きくすると、Excel の日数間隔によるグループ化です。週専用の粒度はないため、7 日単位なら `intervalDays: 7` / `interval_days=7` を使います。

以下のコードでは、`OrderDate` フィールドを持つキャッシュからピボットを作ります。`dateField` は、そのフィールドのキャッシュ内の位置またはソース名です。

| キー | 意味 |
| --- | --- |
| `calendar` | 既定は `PivotCalendar.Gregorian` です。 |
| `intervalDays` | 既定は `1` です。 |
| `start`、`end` | 省略すると、フィールドのデータ最小値を開始値、データ最大値に 1 日を加えた値を終了値として自動設定します。明示する場合は `CivilTime` か `Date`（Python は `date` か `datetime`）で、ローカルの年月日時分秒として読みます。 |
| `autoStart`、`autoEnd` | `true` にすると、`start` や `end` の値にかかわらず境界がフィールドのデータに追従し、`false` にするとその境界が必須になります。 |

ラベルは単位区間の日付範囲になり、明示した範囲より前後の値は `<start` / `>end` と表示されます。

| 条件 | 結果 |
| --- | --- |
| 間隔が 0 | `StatusCode.InvalidArgument` |
| `Days` 以外の期間と組み合わせた 1 より大きい日数間隔 | `StatusCode.InvalidArgument` |
| 開始値が終了値より後 | `StatusCode.InvalidArgument` |
| 空または未知のマスク | `StatusCode.InvalidArgument` |
| 日付以外を含むフィールド（日付の書式のセルから来た値か、`Date`、Python は `date` か `datetime` で渡した値だけが日付です） | `StatusCode.PreconditionFailed`。有効なシリアル値のただの数値も同じで、`setFieldNumericGroup` でまとめてください |

`pivot.setFieldDateGroup(fieldIndex, null)`（Python は `set_field_date_group(field_index, None)`）はグループ化を解除し、グループ化されていないフィールドでは何もしません。

`pivot.getFieldDateGroup(field)`（Python は `get_field_date_group`）はグループ化を `PivotDateGroup` として読み戻します。入力と同じメンバーに加え、保存された開始値と終了値を `CivilTime` のレコード（Python は naive な `datetime`）で返し、`autoStart` と `autoEnd` はその値がフィールドのデータに追従している間 `true` です。追従している間も、境界は保存された値を保ちます。`setFieldDateGroup` はこのレコードをそのまま受け取ります。

日付フィールドは、キャッシュ内の位置またはソース名で指定します。

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis, PivotCalendar, PivotDatePeriod } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [
  ['OrderDate', 'Sales'],
  [new Date(2026, 0, 5), 10], [new Date(2026, 0, 9), 20], [new Date(2026, 0, 14), 30],
])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B4' })
cache.refresh()
const pivot = ws.addPivot({ name: 'ByWeek', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('OrderDate', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

const dateField = 'OrderDate'
pivot.setFieldDateGroup(dateField, {
  periods: PivotDatePeriod.Days,
  calendar: PivotCalendar.Gregorian,
  intervalDays: 7,
})
const group = pivot.getFieldDateGroup(dateField)
console.log(group.intervalDays, group.autoStart, group.autoEnd) // 7 true true
console.log(JSON.stringify(ws.getValues('D1:E4')))
// [["Row Labels","Sum of Sales"],["1/5/26 - 1/11/26",30],["1/12/26 - 1/15/26",30],["Grand Total",60]]
```

```python run [Python]
from datetime import date

from formulon import (
    PivotAggregation, PivotAxis, PivotCalendar, PivotDataFieldInput, PivotDateGroupInput, PivotDatePeriod,
    PivotInput, PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [
        ['OrderDate', 'Sales'],
        [date(2026, 1, 5), 10], [date(2026, 1, 9), 20], [date(2026, 1, 14), 30],
    ])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B4'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='ByWeek', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('OrderDate', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    date_field = 'OrderDate'
    pivot.set_field_date_group(
        date_field,
        PivotDateGroupInput(periods=PivotDatePeriod.DAYS, calendar=PivotCalendar.GREGORIAN, interval_days=7),
    )
    group = pivot.get_field_date_group(date_field)
    print(group.interval_days, group.auto_start, group.auto_end)  # 7 True True
    print(ws.get_values('D1:E4'))
# [['Row Labels', 'Sum of Sales'], ['1/5/26 - 1/11/26', 30.0], ['1/12/26 - 1/15/26', 30.0], ['Grand Total', 60.0]]
```

:::

### 数値を範囲でグループ化する {#group-numbers-into-ranges}

`pivot.setFieldNumericGroup(field, { interval, start, end })`（Python は `set_field_numeric_group(field, PivotNumericGroupInput(...))`）は、Excel の「グループ化」コマンドで数値を扱うときと同じように、数値フィールドを `interval` 幅の範囲にまとめます。

アイテムは次の順に並びます。

- `start` より小さい値の `<start`。
- `start` から `interval` ごとの範囲で、範囲の始まりが `end` を超えない間続きます（0 から間隔 100 なら `0-99`、`100-199`）。
- 最後の範囲より後ろの最初の境界を表す `>`。

この整数形式のラベルになるのは、設定値とソースの値がすべて整数のときです。ソースの値に小数が 1 つでもあれば、Excel と同じく `0-100`、`100-200` のようになります。

間隔と境界には小数も使え、ラベルはワークブックのロケールの小数点を使います。0 から間隔 0.5 なら `0-0.5`、`0.5-1` と続き、de_DE では `0-0,5`、`0,5-1` です。

`start` や `end` を省略するとフィールドの最小値や最大値に従い、`autoStart` / `autoEnd` は日付グループと同じように働きます。

| 条件 | 結果 |
| --- | --- |
| 0 以下や有限でない間隔や境界 | `StatusCode.InvalidArgument` |
| 開始値が終了値より後 | `StatusCode.InvalidArgument` |
| 数値以外を含むフィールド | `StatusCode.PreconditionFailed` |

`getFieldNumericGroup(field)`（Python は `get_field_numeric_group`）はグループ化を `autoStart` / `autoEnd` を含む `PivotNumericGroup` として読み戻し、`setFieldNumericGroup` はそれをそのまま受け取ります。`setFieldNumericGroup(field, null)` で解除します。

読み込んだファイルの数値のグループ化は、Excel がグループ化したフィールド自身に保存していますが、これも同じように計算、フィルター、更新され、`.xlsx` と `.xlsb` に書き戻されます。

グループ化は、設定した時点でレポートのセルに書き込まれます。

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 40], ['West', 85], ['East', 120], ['West', 160]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B5' })
cache.refresh()
const pivot = ws.addPivot({ name: 'BySize', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Sales', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Region', aggregation: PivotAggregation.Count })

pivot.setFieldNumericGroup('Sales', { interval: 100, start: 0, end: 199 })
console.log(pivot.getFieldNumericGroup('Sales')) // { interval: 100, start: 0, end: 199, autoStart: false, autoEnd: false }
// The report cells hold the groups.
console.log(JSON.stringify(ws.getValues('D1:E4')))
// [["Row Labels","Count of Region"],["0-99",2],["100-199",2],["Grand Total",4]]
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput, PivotNumericGroupInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 40], ['West', 85], ['East', 120], ['West', 160]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B5'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='BySize', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Sales', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Region', aggregation=PivotAggregation.COUNT))

    pivot.set_field_numeric_group('Sales', PivotNumericGroupInput(interval=100, start=0, end=199))
    print(pivot.get_field_numeric_group('Sales'))
    # The report cells hold the groups.
    print(ws.get_values('D1:E4'))
# PivotNumericGroup(interval=100.0, start=0.0, end=199.0, auto_start=False, auto_end=False)
# [['Row Labels', 'Count of Region'], ['0-99', 2.0], ['100-199', 2.0], ['Grand Total', 4.0]]
```

:::

ピボットフィールドとデータフィールドの表示形式は、`#,##0.00` や `0.0%` のような書式コードで、コードそのものを渡します。組み込みの書式もコードで指定します。書式コードとして有効でない文字列は拒否されます。

## 計算フィールドと計算アイテム {#calculated-fields-and-items}

### 計算フィールド

計算フィールドは、ほかのキャッシュフィールドに対する数式を値とするキャッシュフィールドです。`cache.addCalculatedField(name, formula)`（Python は `add_calculated_field`）は、最後のキャッシュフィールドとして追加し、そのインデックスを返します。数式は英語の正規形で書き、名前を指定できるのはキャッシュフィールドだけです。空白を含む名前は `'Net Amt'` のように引用符で囲みます。

追加したフィールドは、名前を指定して通常のフィールドと同じようにピボットへ配置します。`cache.setCalculatedFieldFormula(fieldIndex, formula)` は数式を置き換え、`cache.removeCalculatedField(fieldIndex)` はそのフィールドと、すべてのピボットにあるその値フィールドを削除します。

### 計算アイテム

計算アイテムは、1 つのフィールドのアイテムに対する数式です。`cache.addCalculatedItem(fieldIndex, name, formula)` はキャッシュフィールド `fieldIndex` に追加し、計算順での位置を返します。数式で名前を指定できるのは、そのフィールドが共有アイテムとして持っているアイテムで、`East`、`'North East'`、`Region[East]`、`Region[2]`、`Region[-1]` のように書きます。

| 呼び出し | 動作 |
| --- | --- |
| `cache.listCalculatedItems()` | アイテムを計算順に列挙します（`fieldIndex`、`name`、先頭に `=` が付く `formula`、`scoped`）。 |
| `cache.setCalculatedItemFormula(index, formula)` | 1 件の数式を変更します。 |
| `cache.removeCalculatedItem(index)` | 1 件を削除します。 |
| `cache.moveCalculatedItem(index, newIndex)` | 順序を入れ替えます。 |

Python では `list_calculated_items`、`set_calculated_item_formula`、`remove_calculated_item`、`move_calculated_item` です。

読み込んだファイルにあるような、互いを参照してループになる計算アイテムは、ループがたどるセルで `#REF!` になります。

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

cache.addCalculatedField('Bonus', 'Sales*0.1')
pivot.setFieldAxis('Bonus', PivotAxis.Value)
pivot.addDataField({ name: 'Sum of Bonus', fieldIndex: 'Bonus', aggregation: PivotAggregation.Sum })

cache.addCalculatedItem(0, 'Total', 'East+West')
console.log(cache.listCalculatedItems()[0].formula) // =Region[East]+Region[West]
console.log(pivot.getLayout().cells.map((cell) => cell.value).join(' | '))
// Row Labels | Sum of Sales | Sum of Bonus | East | 10 | 1 | Total | 40 | 4 | West | 30 | 3 | Grand Total | 80 | 8
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B3'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    cache.add_calculated_field('Bonus', 'Sales*0.1')
    pivot.set_field_axis('Bonus', PivotAxis.VALUE)
    pivot.add_data_field(PivotDataFieldInput(
        name='Sum of Bonus', field_index='Bonus', aggregation=PivotAggregation.SUM,
    ))

    cache.add_calculated_item(0, 'Total', 'East+West')
    print(cache.list_calculated_items()[0].formula)  # =Region[East]+Region[West]
    print(' | '.join(str(cell.value) for cell in pivot.get_layout().cells))
# Row Labels | Sum of Sales | Sum of Bonus | East | 10.0 | 1.0 | Total | 40.0 | 4.0 | West | 30.0 | 3.0 | Grand Total | 80.0 | 8.0
```

:::

## キャッシュの状態とオプション

キャッシュのそれ以外の状態も、同じハンドルから扱えます。

| 呼び出し | 動作 |
| --- | --- |
| `cache.getRecordCount()` と `cache.clearRecords()`（Python は `get_record_count`、`clear_records`） | レコード数を返し、レコードを破棄します。 |
| `cache.listFieldSharedItems(fieldIndex)` と `cache.clearFieldSharedItems(fieldIndex)` | 1 つのフィールドの共有アイテムを読み出し、破棄します。 |
| `cache.getWorksheetSource()` | `setWorksheetSource` で設定した参照元を返し、なければ `null`（Python は `None`）を返します。 |
| `cache.getOptions()` / `cache.updateOptions(patch)` | `saveData`、`refreshOnLoad`、`missingItemsLimit` を読み書きします。 |
| `wb.removePivotCache(cache)`（Python は `remove_pivot_cache`） | キャッシュを削除します。ピボットがまだ参照している間は失敗します。 |

`missingItemsLimit` は `0` で保持なし、最大 `1048576`、自動は JavaScript では `null`、Python では `-1` です。省略したメンバーは値を保ちます。Python ではキーワード引数で渡します（`cache.update_options(refresh_on_load=True)`）。

## ピボットのオプションと詳細

ピボット自身にもオプションがあります。

| 呼び出し | 動作 |
| --- | --- |
| `pivot.getOptions()` / `pivot.updateOptions(patch)`（Python は `get_options` / `update_options`） | ピボットテーブルのオプションを読み書きします。 |
| `pivot.updateField(fieldIndex, { showDetail })` | フィールド全体を展開または折りたたみます。 |
| `pivot.getDataFieldDefaultName(fieldIndex, aggregation)` | 新しい値フィールドに付く名前を返します。 |
| `pivot.showDetails('F2')`（または `showDetails(row, col)`、Python は `show_details`） | 値セルの元になったレコードをピボットのシートの前に挿入した新しいシートへ書き出し、そのシートを返します。 |
