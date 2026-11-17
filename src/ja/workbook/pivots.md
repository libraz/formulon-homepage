---
description: Excel のピボットテーブルをピボットキャッシュから作成して設定し、pivot.getLayout() で投影結果を読み取り、定義を読み戻す方法を説明します。
---

# PivotTable

ピボットテーブルは、元データの列とレコードを保持する **ピボットキャッシュ** と、それらをシート上で分類・集計する **ピボットテーブル** から構成されます。最初にキャッシュを作成してワークシートソースを設定し、キャッシュを更新してから、ピボットテーブルを作成・設定してください。

Formulon は、設定済みのキャッシュをワークシートのセルへ投影します。ピボットの作成時や編集時に、レポートが起点のセルへ書き込まれ、`pivot.getLayout()` は同じ投影結果をセルの一覧として返します。キャッシュやそのレコードを変更すると、ピボットは保留状態になります（`pivot.isProjectionPending()`）。`pivot.project()` でレポートを書き込み直します。`ws.addPivot(input)` は `Pivot` ハンドルを返し、既存のピボットは `ws.pivot(ref)` または `ws.listPivots()` で同じハンドルが得られます。`ref` はピボットの番号（`ws.listPivots()` での位置）、名前、または `Pivot` なので、`ws.pivot('SalesSummary').getLayout()` と書けます。同名のピボットがあれば最初のものが使われ、存在しない名前は `StatusCode.NotFound` を投げます。ハンドルは、ピボットが追加・削除されても対象のピボットに追随し、失敗した編集のあとも使い続けられます。`ws.removePivot(ref)` でピボットを削除すると、`sheet` 以外のメンバーはすべて `StatusCode.NotFound` を投げます。キャッシュも同じく `PivotCache` ハンドルで、`wb.addPivotCache()` が返し、`wb.pivotCache(id)` と `wb.listPivotCaches()` で取得します。`cache.refresh()` は、Excel の「更新」と同じように、ワークシートソースからキャッシュを作り直します（[キャッシュを更新する](#refresh) を参照）。外部データ接続からの更新は対象外です。

ピボット項目のグループ化、ラベル、順序は、ワークブックで選択した Excel プロファイルを使います。Mac プロファイルは各ロケールの実測照合順序を使い、Windows プロファイルは Windows Excel 365 ja-JP で実測した Windows の単語順を使います。プロファイルは実行時の状態で、ワークブックには保存されません。詳しくは [テキスト照合](/ja/compatibility/text-collation) を参照してください。

キャプションフィルター（`LabelContains`、`LabelBeginsWith`、および保存された begins / ends / contains 条件とその否定条件）は、実行中のプロファイルの `compare` 照合順序で SEARCH と同じワイルドカード照合を行います。大文字・小文字、幅、かなは 1 文字ずつ折りたたみ、`*` は任意の連続、`?` は 1 文字、`~` は次のワイルドカードを文字どおり扱うエスケープです。読み込んだピボットは更新時に保存済みのワイルドカードパターンを照合し、API で設定したラベルフィルターも同じ規則を使います。

## 単純な集計を作成する

この例では、`Region` / `Product` / `Sales` のキャッシュを作り、行の階層と合計値を `E1` を起点に設定します。ピボットのフィールドは、キャッシュのフィールドと同じ順序で 1 つずつ用意されます。フィールドはソース名またはキャッシュ内の位置で指定し、`pivot.setFieldAxis(field, axis)` で配置します。`cache.refresh()` はソースの見出し行をフィールド名として、その下の各行をレコードとして読み込みます。エンジンは投影したレポートを起点からシートへ書き込むので `E1` は `Row Labels` になり、`pivot.getLayout()` は同じセルを種別と階層の深さつきで、ホストでの表示用に返します。C ABI を直接使う場合、`PivotAxis.Row` は `0`、`PivotAxis.Value` は `2`、`PivotAggregation.Sum` は `0` です。

::: code-group

```js run [JavaScript]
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
cache.setWorksheetSource({ range: 'Sheet1!A1:C3' })
cache.refresh() // reads the fields and records from A1:C3

const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'E1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.setFieldAxis('Product', PivotAxis.Row)
pivot.setFieldAxis('Sales', PivotAxis.Value)
pivot.addDataField({
  name: 'Sum of Sales', fieldIndex: 'Sales', aggregation: PivotAggregation.Sum,
  numberFormat: '#,##0.00',
})

const layout = pivot.getLayout()
console.log(cache.listFields().map((field) => field.name)) // [ 'Region', 'Product', 'Sales' ]
console.log(ws.getValue('E1')) // Row Labels
console.log(layout.cells.map((cell) => cell.value).join(' | '))
// Row Labels | Sum of Sales | East | 10 | Widget | 10 | West | 30 | Gadget | 30 | Grand Total | 40
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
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
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:C3'))
    cache.refresh()  # reads the fields and records from A1:C3

    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='E1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.set_field_axis('Product', PivotAxis.ROW)
    pivot.set_field_axis('Sales', PivotAxis.VALUE)
    pivot.add_data_field(PivotDataFieldInput(
        name='Sum of Sales', field_index='Sales', aggregation=PivotAggregation.SUM,
        number_format='#,##0.00',
    ))

    layout = pivot.get_layout()
    print([field.name for field in cache.list_fields()])  # ['Region', 'Product', 'Sales']
    print(ws['E1'])  # Row Labels
    print(' | '.join(str(cell.value) for cell in layout.cells))
# Row Labels | Sum of Sales | East | 10.0 | Widget | 10.0 | West | 30.0 | Gadget | 30.0 | Grand Total | 40.0
```

:::

レイアウトのセルの `value` はネイティブな値で、日付ラベルはシリアル値として読めます。日付かどうかは `numberFormat` で分かります。ピボットの `anchor` はレポート左上のセルで、`'E1'` のような A1 形式のセル、または 0 始まりの `{ row: 0, col: 4 }`（Python は `CellAddress`）で指定します。新規ピボットを保存するにはキャッシュソースの設定が必要です。設定なしでは Excel が修復を提案するパッケージになるため、`save()` は失敗します。起点は投影したレポートの位置を示し、エンジンはそのレポートを `E1` とその周辺のセルへ書き込みます。保存するとピボットテーブルの定義とキャッシュが保持され、Excel が表示と更新を行えます。

## キャッシュを更新する {#refresh}

`cache.setWorksheetSource(source)`（Python は `set_worksheet_source(PivotWorksheetSourceInput(...))`）は、キャッシュの読み込み元を指定します。`range` には `'Sheet1!A1:C3'` のようなシート名付きの A1 形式の範囲か `SheetRect`、またはシート名なしの範囲と `sheet` の組を渡します。`name` には、このワークブックの定義名かテーブルを渡します。ソースを設定しただけでは何も読み込みません。`cache.refresh()` はソースからフィールドとレコードを作り直し、Excel の「更新」と同じように、そのキャッシュを使うすべてのピボットのレポートを書き直します。未計算のセルを先に計算し、キャッシュ、ピボット、レポートのセルはまとめて変わるか、どれも変わらないかのどちらかです。更新後の `cache.listFields()` は、各フィールドの `name` と型のフラグ `containsNumber`、`containsInteger`、`containsString`、`containsBlank`、`containsDate`、`containsMixedTypes`、`containsSemiMixedTypes`、`containsNonDate`（Python は `contains_number` など）を返します。

ソースを解決できないとき、`refresh()` は `StatusCode.PreconditionFailed` を投げます。ソースがない場合、外部ソースやワークシート以外のソースの場合、シート、定義名、テーブルが見つからない場合、`#REF!` や動的な定義名の場合がこれに当たります。ソースの (行数 − 1) × 列数がレコードのセル数の上限を超える場合は `StatusCode.SecurityResourceLimit` です。

更新は Excel と同じ規則で日付を判定します。すべてが日付ではなくなったフィールド（ただの数値や混在）にある日付フィルターは破棄され、すべての行が表示されます。基のフィールドがすべて日付ではなくなった日付グループは、そのグループフィールドと軸への配置ごと削除されます。日付グループの境界が欠けているか読めない場合は、自動の境界に計算し直します。年単位、または 1 日より長い日数間隔のグループで、日付がグループの境界を越えた場合は、グループ化と同じ規則でグループの項目を作り直します。ピボットのフィールドは、ラベルが残る項目を元の順序のまま保ち、その後に新しい項目を並べます。

`cache.getWorksheetSource()` は `range` を `SheetRect` で返します。その `sheet` はシートのインデックスなので、表示するシート名は `wb.sheet(range.sheet).name` で得られます。読み取ったレコードは、そのまま `setWorksheetSource` に渡せます。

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

const source = cache.getWorksheetSource()
console.log(wb.sheet(source.range.sheet).name, source.range.rect.lastRow) // Sheet1 2

// A source read back passes to setWorksheetSource as is.
const copy = wb.addPivotCache()
copy.setWorksheetSource(source)
copy.refresh()
console.log(copy.getRecordCount()) // 2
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

    source = cache.get_worksheet_source()
    print(wb.sheet(source.range.sheet).name, source.range.rect.last_row)  # Sheet1 2

    # A source read back passes to set_worksheet_source as is.
    copy = wb.add_pivot_cache()
    copy.set_worksheet_source(source)
    copy.refresh()
    print(copy.get_record_count())  # 2
```

:::

`wb.formatReference(range)` は、ソースをシート名付きの A1 形式のテキストにします。この例は `formatReference` が `SheetRect` を受け取るエンジンのリリースを必要とするため、まだ実行していません。

<!-- pending-engine: W11 -->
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

const source = cache.getWorksheetSource()
// @ts-expect-error
if (source?.range) console.log(wb.formatReference(source.range)) // Sheet1!A1:B3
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

    print(wb.format_reference(cache.get_worksheet_source().range))  # Sheet1!A1:B3
```

:::

キャッシュはソースの変更に自動では追従しません。ソースのセルを変えても、`refresh()` をもう一度実行するまでピボットは古い数値のままです。次の例は定義名から読み込みます。

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
wb.setDefinedName({ name: 'SalesData', formula: 'Sheet1!$A$1:$B$3' })

const cache = wb.addPivotCache()
cache.setWorksheetSource({ name: 'SalesData' })
cache.refresh()
const pivot = ws.addPivot({ name: 'ByRegion', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })
console.log(ws.getValue('E2')) // 10

ws.setValue('B2', 25)
console.log(ws.getValue('E2')) // 10
cache.refresh() // re-reads SalesData and rewrites the report
console.log(ws.getValue('E2')) // 25
```

```python run [Python]
from formulon import (
    DefinedNameInput, PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30]])
    wb.set_defined_name(DefinedNameInput('SalesData', 'Sheet1!$A$1:$B$3'))

    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(name='SalesData'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='ByRegion', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))
    print(ws['E2'])  # 10.0

    ws['B2'] = 25
    print(ws['E2'])  # 10.0
    cache.refresh()  # re-reads SalesData and rewrites the report
    print(ws['E2'])  # 25.0
```

:::

### ソースがいま指している範囲 {#source-range}

`cache.getWorksheetSourceRange()`（Python は `get_worksheet_source_range()`）は、ソースがいま解決されるシートと矩形を返します。これは `refresh()` が読む範囲です。テーブルなら見出し行から最後のデータ行まで（集計行は含みません）、定義名ならその現在の範囲、範囲ならそのとおりの範囲です。ソースが解決できない場合は `null` を返します。ソースがない、別の種類のソースや別のワークブックのソースである、テーブルや名前が存在しないか 1 つのシート上の 1 つの矩形を指していない、シートが存在しない、のいずれかです。テーブルや名前を削除しても、ソースはその名前のまま残るので、`getWorksheetSource().name` は名前を返し続け、このメソッドは `null` を返します。

キャッシュが読むシートを削除しても、Excel と同じく、キャッシュとそのレコード、それを使うすべてのピボットは残ります。ソースは削除されたシートを指したままで、`refresh()` は `StatusCode.PreconditionFailed` で失敗します。

読み込んだピボットテーブルが持つセルの書式とピボットグラフの書式は、Excel と同じく、指しているアイテムと値フィールドに従います。更新するとアイテムの新しい位置へ書式も移ります。更新で消えるアイテム（`missingItemsLimit` が 0）や、ソースの列がなくなったフィールドの書式は削除し、見つからないアイテムとして残るアイテムの書式は残します。値フィールドを取り除くと、更新によるものでも、計算フィールドの削除や値エリアからの移動によるものでも、その書式を削除し、後ろの値フィールドの書式を前に詰めます。グループ化を解除すると、グループ用フィールドの書式を削除します。数値のグループ化では、元のフィールドの書式も削除します。`pivot.clearFields()` はセルの書式をすべて削除し、グラフの書式は残します。

### 開いたときの更新 {#refresh-on-load}

開いた `.xlsx` や `.xlsb` で `refreshOnLoad` オプション（`cache.getOptions()`）がオンのキャッシュは、Excel が開くときに更新するのと同じく、ワークブックを最初に読み取り、編集、計算、保存する前にソースから更新します。読み込みの直後にプロファイルを設定した場合（`setProfileId`、Python は `set_profile_id`）はそれが先に適用されるので、見出しが空のフィールドの名前と日付グループのラベルはそのプロファイルに従います。ソースのシートがないなどで更新に失敗したキャッシュは、ファイルに保存されていたレコードを保ちます。API で作ったキャッシュは、更新でレコードを埋めていない限り `refreshOnLoad` をオンにして保存されるので、開き直したブックでは手で書いたレコードではなく、ソースの内容が表示されます。

## キャッシュを手で組み立てる

ワークシートの範囲を使わずにキャッシュを埋めることもできます。`cache.addField(name)` でフィールドを、`cache.addRecord()` でレコードを追加し、`cache.setRecordValue(record, field, value)`（Python は `set_record_value`）でセルを 1 つずつ書きます。`value` の型（`number`、`string`、`boolean`、`null`、`Date`、`ErrorValue`）から型別の書き込みを選びます。`Date` は日付として、数値は数値として保存され、Python の `date` と `datetime` も同じ扱いです。共有アイテムの `cache.addFieldSharedItem(field, value)` も同じ形です。`listFieldSharedItems()` の各要素は `isDate`（Python は `is_date`）を持ち、日付アイテムの `value` はシリアル値です。手で組み立てたキャッシュでも、それを使うピボットを保存するにはワークシートソースが必要です。

フィールドが既に持つ値を追加すると、`StatusCode.AlreadyExists`（Python は `AlreadyExistsError`）で拒否されます。

::: code-group

```js run [JavaScript]
import createFormulon, { FormulonError, StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const cache = wb.addPivotCache()
cache.addField('Region')
console.log(cache.addFieldSharedItem(0, 'East')) // 0
try {
  cache.addFieldSharedItem(0, 'East')
} catch (e) {
  if (!(e instanceof FormulonError)) throw e
  console.log(formulon.enumName(StatusCode, e.code)) // AlreadyExists
}
```

```python run [Python]
from formulon import AlreadyExistsError, Workbook

with Workbook.create_default() as wb:
    cache = wb.add_pivot_cache()
    cache.add_field("Region")
    print(cache.add_field_shared_item(0, "East"))  # 0
    try:
        cache.add_field_shared_item(0, "East")
    except AlreadyExistsError as e:
        print(e.code.name)  # ALREADY_EXISTS
```

:::

次の例は、共有アイテムを明示してキャッシュを組み立て、空白のアイテムを、そのインデックスに結び付いた項目を通して隠します。

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const rows = [['Region', 'Sales'], ['East', 10], ['West', 30], [null, 5]]
ws.setValues('A1', rows)
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B4' })
for (const name of rows[0]) cache.addField(name)
for (const item of ['East', 'West', null]) cache.addFieldSharedItem(0, item) // index 2 is the blank
for (const row of rows.slice(1)) {
  const record = cache.addRecord()
  row.forEach((value, field) => cache.setRecordValue(record, field, value))
}
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })
const labels = () => pivot.getLayout().cells.map((cell) => cell.value).join(' | ')
const before = labels()
// Region is on an axis, so it lists its items; find the one bound to shared item 2.
const blank = pivot.listFieldItems(0).findIndex((item) => item.cacheIndex === 2)
pivot.updateFieldItem(/*fieldIndex*/ 0, blank, { visible: false })
console.log(before)
console.log(labels())
// Row Labels | Sum of Sales | East | 10 | West | 30 | (blank) | 5 | Grand Total | 45
// Row Labels | Sum of Sales | East | 10 | West | 30 | Grand Total | 40
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    rows = [['Region', 'Sales'], ['East', 10], ['West', 30], [None, 5]]
    ws.set_values('A1', rows)
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B4'))
    for name in rows[0]:
        cache.add_field(name)
    for item in ('East', 'West', None):
        cache.add_field_shared_item(0, item)  # index 2 is the blank
    for row in rows[1:]:
        record = cache.add_record()
        for field, value in enumerate(row):
            cache.set_record_value(record, field, value)
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))
    def labels():
        return ' | '.join(str(cell.value) for cell in pivot.get_layout().cells)

    before = labels()
    # Region is on an axis, so it lists its items; find the one bound to shared item 2.
    blank = next(i for i, item in enumerate(pivot.list_field_items(0)) if item.cache_index == 2)
    pivot.update_field_item(0, blank, visible=False)  # field_index=0
    print(before)
    print(labels())
# Row Labels | Sum of Sales | East | 10.0 | West | 30.0 | (blank) | 5.0 | Grand Total | 45.0
# Row Labels | Sum of Sales | East | 10.0 | West | 30.0 | Grand Total | 40.0
```

:::

### キャッシュ項目をインデックスで指定する

軸に置いたフィールドは、その時点で項目を表示順に並べます。各項目は共有項目の `cacheIndex` を持ちます。`pivot.updateFieldItem(field, item, { visible })`（Python は `update_field_item(field, item, visible=...)`）で項目を表示・非表示にします。`item` は `listFieldItems(field)` での位置です。空白項目はこの方法で指定します。空のラベルは文字列の照合になり、項目を特定できないためです。`pivot.addFieldItem(field, { cacheIndex })` / `add_field_item(field, cache_index=...)` は、フィールドがまだ並べていない共有項目インデックスに手動フィルターの項目を結び付けます。すでに並んでいる項目には `StatusCode.AlreadyExists`（Python は `AlreadyExistsError`）で失敗します。インデックスは OOXML のピボット項目 `x` 属性と同じ 0 始まりです。評価前にキャッシュを構築しておくと、意図した項目に一致します。

`refresh()` の後、軸に置いたフィールドには共有アイテムが作られ、`listFieldSharedItems` でそれぞれのインデックスを調べられます。どの軸にもないフィールドには共有アイテムがありません。解決できないインデックスは、追加した時点では受け付けられて何も絞り込まず、ワークブックの保存時にはそのアイテムが省かれます。

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30], [null, 5]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B4' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })

// Region is on an axis, so it has shared items.
const items = cache.listFieldSharedItems(0).map((item) => item.value)
console.log(items) // [ 'East', 'West', null ]
const blank = pivot.listFieldItems(0).findIndex((item) => item.cacheIndex === items.indexOf(null))
pivot.updateFieldItem(/*fieldIndex*/ 0, blank, { visible: false })
console.log(JSON.stringify(ws.getValues('D1:E4')))

// There is no shared item 9: the item is accepted, and left out on save.
pivot.addFieldItem(0, { cacheIndex: 9 }, { visible: false })
const listsNine = (p) => p.listFieldItems(0).some((item) => item.cacheIndex === 9)
using reloaded = formulon.Workbook.load(wb.save())
console.log(listsNine(pivot), listsNine(reloaded.sheet(0).pivot(0)))
// [["Row Labels","Sum of Sales"],["East",10],["West",30],["Grand Total",40]]
// true false
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30], [None, 5]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B4'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))

    # Region is on an axis, so it has shared items.
    items = [item.value for item in cache.list_field_shared_items(0)]
    print(items)  # ['East', 'West', None]
    blank = next(i for i, item in enumerate(pivot.list_field_items(0)) if item.cache_index == items.index(None))
    pivot.update_field_item(0, blank, visible=False)  # field_index=0
    print(ws.get_values('D1:E4'))

    # There is no shared item 9: the item is accepted, and left out on save.
    pivot.add_field_item(0, cache_index=9, visible=False)
    data = wb.save()
    in_session = any(item.cache_index == 9 for item in pivot.list_field_items(0))

with Workbook.load(data) as reloaded:
    print(in_session, any(item.cache_index == 9 for item in reloaded[0].pivot(0).list_field_items(0)))
# [['Row Labels', 'Sum of Sales'], ['East', 10.0], ['West', 30.0], ['Grand Total', 40.0]]
# True False
```

:::

## 試してみる

下の小さな売上表でピボットを試せます。元の行は読み取り専用の `formulon-cell` グリッドに表示し、同じ行をピボットキャッシュに読み込んでいます。行フィールド、任意の列フィールド、集計方法を選ぶとピボットを組み直し、エンジンが返すレイアウトのセルを表示します。結果はページが描画したもので、シートには書き込まれません。

<PivotDemo />

## 投影結果を調べる

ここから先の例は、短いセットアップから始まります。`A1:B3` から更新した `Region` / `Sales` のキャッシュと、`Region` ごとに `Sales` を合計するピボットです。

`pivot.getLayout()` / `get_layout()` は、投影した `range`（なければ `null`）と `cells` を返します。各セルは `row`、`col`、`value`、`kind`（`PivotCellKind`）、`depth`、`fieldName`、`numberFormat`、`expansion` を持ちます。`expansion` は、Excel が行や列のアイテムのラベルの横に表示する展開 / 折りたたみボタンの状態です。内側のフィールドのアイテムを隠しているときは `PivotCellExpansion.Collapsed`（`1`）、表示しているときは `Expanded`（`0`）です。ボタンのないセルでは `null` で、これは最も内側のフィールドのラベル、小計、総計、見出し、データのセルです。Python では `PivotCellExpansion.COLLAPSED` / `EXPANDED` / `None`、C では `fm_pivot_cell_info_t::expansion` で、ボタンがないときは `FM_PIVOT_CELL_EXPANSION_ABSENT`（`-1`）です。ピボットを評価するだけで、何も書き込みません。エンジンはピボットの作成時や編集時にレポートをワークシートのセルへ書き込みます。キャッシュやレコードを変更すると `pivot.isProjectionPending()` が `true` になり、`pivot.project()` か `cache.refresh()` を実行するまでシートのセルは古いままです。保存するとピボットテーブルの定義とキャッシュが保持され、Excel が表示と更新を行えます。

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

const layout = pivot.getLayout()
for (const cell of layout.cells) console.log(cell.row, cell.col, cell.value)
// 0 3 Row Labels
// 0 4 Sum of Sales
// 1 3 East
// 1 4 10
// 2 3 West
// 2 4 30
// 3 3 Grand Total
// 3 4 40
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

    layout = pivot.get_layout()
    for cell in layout.cells:
        print(cell.row, cell.col, cell.value)
# 0 3 Row Labels
# 0 4 Sum of Sales
# 1 3 East
# 1 4 10.0
# 2 3 West
# 2 4 30.0
# 3 3 Grand Total
# 3 4 40.0
```

:::

## 既存のピボットを設定する

構造を変える設定ごとに、`Pivot` ハンドルの個別のメソッドがあります。フィールドやアイテムのプロパティは、パッチを取る `updateField` と `updateFieldItem` の 1 回の呼び出しで変更します。省略したキーは値を保ち、`null` は消去の形があるキー（フィールドの `customName`、`numberFormat`、`sortByField`、アイテムの `caption`）を消去します。アイテムの `caption` に `''` を渡すと、Excel が保存するのと同じく空のラベルになり、`null` は名前の変更を取り消します。フィールドの `customName` と `numberFormat` では、`''` は `null` と同じ意味です。パッチ全体を先に検査してから原子的に適用するため、拒否されたキーがあれば何も変わらず、空のパッチも何も変えません。アイテムは `addFieldItem` が返したインデックスで、フィールドはキャッシュ内の位置で指定します。フィールドの引数にはキャッシュフィールドのソース名（`'Region'`。[名前と同じ規則](/ja/workbook/operations#names-merges-hyperlinks-and-outlines)で解決します）も使え、`addDataField` とフィルターの `fieldIndex` も同様です。表に別名がない限り、Python では snake_case の名前を使います。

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

### 定義を読み戻す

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

`getPageFieldOrder()` と `setPageFieldOrder(indices)`（Python は `get_page_field_order`、`set_page_field_order`）は、行と列の順序と同じ方法でページ軸のフィールドを読み書きします。Values レベルはここでは `InvalidArgument` で、保存したファイルにはこの順序でページフィールドが並びます。ページフィールドで 1 つのアイテムだけを表示し、ほかを非表示にすると（`updateFieldItem(field, item, { visible: false })`）、Excel と同じく、レポートの上に `(Multiple Items)` と表示します。ファイルがそのフィールドに複数選択を許可している場合は、アイテムの名前を表示します。

`pivot.listFields()` は、各フィールドの `axis`（どの軸にも置かれていなければ `null`）、並べ替え、表示形式、小計と、`groupBaseIndex`（`group_base_index`）を返します。`groupBaseIndex` は、グループフィールドならグループ化の元になったフィールドのインデックスで、それ以外は `null` です。グループ化の内容は `getFieldDateGroup(field)` と `getFieldNumericGroup(field)` で読み、その方法でグループ化されていなければ `null` が返ります。`defaultSubtotal` / `default_subtotal` は自動小計を表示するかどうかで、カスタムの集計関数があるときは常に `false` です。`subtotalFunctions` / `subtotal_functions` はそれらの関数を `PivotAggregation` の昇順で並べたものです。`pivot.listDataFields()` は `PivotDataFieldInput` と同じメンバーを返します。未設定の `showAsBaseField` / `showAsBaseItem` は `null` です。

`pivot.updateStyleOptions(patch)` / `update_style_options()` は、テーブルスタイル名（`styleName`。`null` は名前のないスタイル要素を書き込みます）と、行見出し・列見出し・縞模様（行）・縞模様（列）・最後の列の各トグルを設定します。省略したキーは値を保ち、トグルに `null` を渡すと `TypeError` です。新しいピボットは、ワークブックのテーブルスタイル既定値の `pivotStyleName`（未設定なら `PivotStyleLight16`）で、行見出し・列見出し・最後の列をオンにして始まります。定義にスタイル要素がない場合、`getStyleOptions()` は `null`（Python は `None`）を返します。

名前を指定せずに追加または置換したデータフィールドには、プロファイルのピボット用語から名前が付きます。英語のプロファイルでは `Sum of Sales`、`ja_JP` では `合計 / Sales` です。名前に `''` を渡すと、Excel が保存するのと同じく空の見出しとして保持します。ほかのデータフィールドの名前や、フィールドの元の名前またはユーザー設定の名前と重なる名前は `StatusCode.AlreadyExists` で失敗し、何も変わりません。空や空白だけの見出しも名前として数えるため、Excel と同じく 2 つ目のデータフィールドに `''` や `' '` を付けることはできません。データフィールドが今の見出しをそのまま保つことはできます。

`pivot.updateField(fieldIndex, { sortOrder, sortByField })`（Python は `update_field(field_index, sort_order=..., sort_by_field=...)`、C は `fm_sheet_update_pivot_field`）は `PivotSortOrder` を受け取ります。`Manual`（`0`。Excel の既定）、`Ascending`（`1`）、`Descending`（`2`）のいずれかで、Python では `PivotSortOrder.MANUAL` / `ASCENDING` / `DESCENDING`、C では `FM_PIVOT_SORT_ORDER_MANUAL` / `_ASCENDING` / `_DESCENDING` です。それ以外の値は拒否されます。`Manual` はフィールドのアイテムを `addFieldItem()` で追加した順に保ち、`sortByField` は受け付けません。軸に置いたフィールドはすでにアイテムを並べているので、独自の順序にするには `clearFieldItems(field)` を呼んでから、望む順に追加し直します。`Ascending` や `Descending` を指定した場合は、追加し直したアイテムも並べ替えられます。`Manual` と `sortByField` の組み合わせは `StatusCode.InvalidArgument` で、保存時は `sortType="manual"` になります。それ以外の順序では、`sortByField` が `null` か空ならラベルで並べ替えます。ピボットテーブルの値フィールドを指定した `sortByField` は、そのフィールドの合計でアイテムを並べ替えます。この順序は `.xlsx` と `.xlsb` から読み込まれ、更新後も保たれ、どちらの形式にも Excel と同じ形で保存されます。昇順、降順の並べ替えは、ラベルによるものも値フィールドによるものも、Windows と Mac のどちらのプロファイルでも `.xlsb` に書き出します。ピボットテーブルのどの値フィールドにも一致しない `sortByField` は `StatusCode.NotFound` で失敗します。`showDetail` はフィールドのすべてのアイテムを展開または折りたたみます。読み取りでは、すべてのアイテムと既定のマーカーが展開されているときだけ `true` です。`updateField` や `updateFieldItem` で折りたたんだアイテムは、自身の行とその集計を残し、その下にある内側のフィールドの行を表示しないので、レポートはその分だけ行が減ります。ファイルから読み込んだピボットテーブルでも、API で作成または更新したピボットテーブルでも同じで、折りたたみは `.xlsx` と `.xlsb` に保存されます。ラベルで追加したアイテムはキャッシュの共有アイテムのうち同じラベルのものに結び付くため、保存される `<item x>` はキャッシュと一致します。

`setFieldAxis()` は、行フィールドと列フィールドの順序をフィールドの配置先に合わせて保ちます。行軸や列軸へ移したフィールドは、順序を別に設定しなくても表示されます。`null` を渡すとフィールドはすべての軸から外れ、その値フィールドとフィルターも取り除かれます。ピボットのフィールドはキャッシュのフィールドと位置で対応するため、フィールドのインデックスはキャッシュフィールドの位置です。`setRowFieldOrder()` / `setColumnFieldOrder()` は軸のメンバー全体を設定し、リストに含めなかったフィールドは軸から外れ、重複するインデックスは拒否されます。`clearFields()` はすべてのフィールドを軸から外して順序を空にしますが、フィールド自体は残ります。

`subtotalTop` は Python、Node、WASM のバインディングで、Excel と同じく `true` が既定です。グループの小計はそのグループの見出し行に置かれます。`false` にすると、コンパクト形式とアウトライン形式ではグループをラベルだけの行で始め、ロケールに合わせた表記の「<アイテム> Total」行で閉じます。カスタム小計関数を持つフィールドでは、各小計行に UI ロケールの表記で関数名が付き（例: `East Max`）、行の順序は Excel の固定の関数順に従います。関数が 2 つ以上あるときは、`subtotalTop` の値にかかわらず小計はグループの下に置かれます。

`PivotDataFieldInput.showAs` / `show_as` は `PercentOf`、`PercentOfRunningTotal`、`RankAscending`、`RankDescending` にも対応します。基準アイテムが必要なモードでは `showAsBaseField` / `show_as_base_field` と `showAsBaseItem` / `show_as_base_item` を指定します。`showAsBaseItem` はアイテムのインデックス、または `PivotShowAsBase.Previous` / `PivotShowAsBase.Next`（Python は `PivotShowAsBase.PREVIOUS` / `NEXT`）で、基準を指定していないときは両方とも `null`（Python は `None`）です。ファイルから読み込んだ値フィールドでも同じです。次の例は、この方法で読み込めるエンジンのリリースが必要なため、まだ実行していません。総計を非表示にしている場合、「総計に対する比率」と「インデックス」はテーブル全体の集計値で割ります。読み込んだ x14 `pivotShowAs` の値と `subtotalHiddenItems` は保存時に保持されます。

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
`pivot.addFilter()` で追加したフィルターは `pivot.getLayout()` と `GETPIVOTDATA` に効き、`save()` で書き出され、再読み込み後も `pivot.listFilters()` に現れます。フィルターは演算対象を `value` で指定します。値フィルターでは数値、ラベルフィルターでは文字列で、合わないものは `StatusCode.InvalidArgument` で拒否されます。範囲を取る種類（`ValueBetween`、`LabelBetween`、`DateBetween` とその `Not` 形）は上限を `valueHigh` に指定し、ほかの種類は `valueHigh` を指定できません。`listFilters()` は、フィルターが持たない演算対象を `null` で返します。読み込んだ `<filters>` ブロックは、`valueEqual`、`valueNotEqual`、`valueGreaterThan`、`valueGreaterThanOrEqual`、`valueLessThan`、`valueLessThanOrEqual`、`valueBetween`、`valueNotBetween` の 8 種類すべてを保存時に保持します。
:::

### 日付を明示した日数単位でグループ化する

`pivot.setFieldDateGroup(fieldIndex, { periods, calendar, intervalDays, start, end })`（Python は `set_field_date_group(field_index, PivotDateGroupInput(...))`）は、Excel の「グループ化」コマンドと同じように日付フィールドをグループ化します。`periods` は `PivotDatePeriod` のビット（`Seconds`、`Minutes`、`Hours`、`Days`、`Months`、`Quarters`、`Years`）の組み合わせで、各期間はグループ用のフィールドとしてピボットキャッシュの末尾に細かい順に追加されます。`PivotDatePeriod.Days` で `intervalDays` を 1 より大きくすると、Excel の日数間隔によるグループ化です。週専用の粒度はないため、7 日単位なら `intervalDays: 7` / `interval_days=7` を使います。以下のコードでは、`OrderDate` フィールドを持つキャッシュからピボットを作ります。`dateField` は、そのフィールドのキャッシュ内の位置またはソース名です。`calendar` の既定は `PivotCalendar.Gregorian`、`intervalDays` は `1` です。`start` / `end` を省略すると、フィールドのデータ最小値を開始値、データ最大値に 1 日を加えた値を終了値として自動設定します。明示する場合は `CivilTime` か `Date`（Python は `date` か `datetime`）で、ローカルの年月日時分秒として読みます。ラベルは単位区間の日付範囲になり、明示した範囲より前後の値は `<start` / `>end` と表示されます。`autoStart` / `autoEnd` を `true` にすると、`start` や `end` の値にかかわらず境界がフィールドのデータに追従し、`false` にするとその境界が必須になります。間隔が 0、`Days` 以外の期間と組み合わせた 1 より大きい日数間隔、開始値が終了値より後、空または未知のマスクは `StatusCode.InvalidArgument` で拒否されます。フィールドは日付だけを含む必要があります。日付の書式のセルから来た値か、`Date`（Python は `date` か `datetime`）で渡した値です。ただの数値は、有効なシリアル値でも `StatusCode.PreconditionFailed` になるので、`setFieldNumericGroup` でまとめてください。`pivot.setFieldDateGroup(fieldIndex, null)`（Python は `set_field_date_group(field_index, None)`）はグループ化を解除し、グループ化されていないフィールドでは何もしません。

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

### 数値を範囲でグループ化する

`pivot.setFieldNumericGroup(field, { interval, start, end })`（Python は `set_field_numeric_group(field, PivotNumericGroupInput(...))`）は、Excel の「グループ化」コマンドで数値を扱うときと同じように、数値フィールドを `interval` 幅の範囲にまとめます。アイテムは次の順に並びます。まず `start` より小さい値の `<start`、次に `start` から `interval` ごとの範囲で、範囲の始まりが `end` を超えない間続きます（0 から間隔 100 なら `0-99`、`100-199`）。この整数形式のラベルになるのは、設定値とソースの値がすべて整数のときです。ソースの値に小数が 1 つでもあれば、Excel と同じく `0-100`、`100-200` のようになります。最後が、最後の範囲より後ろの最初の境界を表す `>` です。間隔と境界には小数も使え、ラベルはワークブックのロケールの小数点を使います。0 から間隔 0.5 なら `0-0.5`、`0.5-1` と続き、de_DE では `0-0,5`、`0,5-1` です。`start` や `end` を省略するとフィールドの最小値や最大値に従い、`autoStart` / `autoEnd` は日付グループと同じように働きます。0 以下や有限でない間隔や境界、開始値が終了値より後の場合は `StatusCode.InvalidArgument`、数値以外を含むフィールドは `StatusCode.PreconditionFailed` です。`getFieldNumericGroup(field)`（Python は `get_field_numeric_group`）はグループ化を `autoStart` / `autoEnd` を含む `PivotNumericGroup` として読み戻し、`setFieldNumericGroup` はそれをそのまま受け取ります。`setFieldNumericGroup(field, null)` で解除します。読み込んだファイルの数値のグループ化は、Excel がグループ化したフィールド自身に保存していますが、これも同じように計算、フィルター、更新され、`.xlsx` と `.xlsb` に書き戻されます。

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

## 計算フィールドと計算アイテム

計算フィールドは、ほかのキャッシュフィールドに対する数式を値とするキャッシュフィールドです。`cache.addCalculatedField(name, formula)`（Python は `add_calculated_field`）は、最後のキャッシュフィールドとして追加し、そのインデックスを返します。数式は英語の正規形で書き、名前を指定できるのはキャッシュフィールドだけです。空白を含む名前は `'Net Amt'` のように引用符で囲みます。追加したフィールドは、名前を指定して通常のフィールドと同じようにピボットへ配置します。`cache.setCalculatedFieldFormula(fieldIndex, formula)` は数式を置き換え、`cache.removeCalculatedField(fieldIndex)` はそのフィールドと、すべてのピボットにあるその値フィールドを削除します。

計算アイテムは、1 つのフィールドのアイテムに対する数式です。`cache.addCalculatedItem(fieldIndex, name, formula)` はキャッシュフィールド `fieldIndex` に追加し、計算順での位置を返します。数式で名前を指定できるのは、そのフィールドが共有アイテムとして持っているアイテムで、`East`、`'North East'`、`Region[East]`、`Region[2]`、`Region[-1]` のように書きます。`cache.listCalculatedItems()` はアイテムを計算順に列挙し（`fieldIndex`、`name`、先頭に `=` が付く `formula`、`scoped`）、`cache.setCalculatedItemFormula(index, formula)` と `cache.removeCalculatedItem(index)` は 1 件を変更し、`cache.moveCalculatedItem(index, newIndex)` は順序を入れ替えます。Python では `list_calculated_items`、`set_calculated_item_formula`、`remove_calculated_item`、`move_calculated_item` です。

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

キャッシュのそれ以外の状態も、同じハンドルから扱えます。`cache.getRecordCount()` と `cache.clearRecords()`（Python は `get_record_count`、`clear_records`）は、レコード数を返し、レコードを破棄します。`cache.listFieldSharedItems(fieldIndex)` と `cache.clearFieldSharedItems(fieldIndex)` は、1 つのフィールドの共有アイテムを読み出し、破棄します。`cache.getWorksheetSource()` は `setWorksheetSource` で設定した参照元を返し、なければ `null`（Python は `None`）を返します。`cache.getOptions()` / `cache.updateOptions(patch)` は `saveData`、`refreshOnLoad`、`missingItemsLimit` を読み書きします（`missingItemsLimit` は `0` で保持なし、最大 `1048576`、自動は JavaScript では `null`、Python では `-1`）。省略したメンバーは値を保ちます。Python ではキーワード引数で渡します（`cache.update_options(refresh_on_load=True)`）。`wb.removePivotCache(cache)`（Python は `remove_pivot_cache`）はキャッシュを削除します。ピボットがまだ参照している間は失敗します。

ピボット自身にもオプションがあります。`pivot.getOptions()` / `pivot.updateOptions(patch)`（Python は `get_options` / `update_options`）はピボットテーブルのオプションを読み書きし、`pivot.updateField(fieldIndex, { showDetail })` はフィールド全体を展開または折りたたみ、`pivot.getDataFieldDefaultName(fieldIndex, aggregation)` は新しい値フィールドに付く名前を返します。`pivot.showDetails('F2')`（または `showDetails(row, col)`、Python は `show_details`）は、値セルの元になったレコードをピボットのシートの前に挿入した新しいシートへ書き出し、そのシートを返します。

## フィールド名、範囲、再計算

フィールド名は 1 つのピボットフィールドに一意に解決できなければなりません。同じ名前が異なるフィールドに使われている場合、フィルターの設定は曖昧な名前を既存のフィルターを変更せずに拒否します。値フィルターで未知のフィールド名を指定した場合も設定時に拒否されます。`GETPIVOTDATA` は、フィールド名が曖昧な場合に `#REF!` を返します。

新しいピボットはワークシートのグリッド内に収まる必要があります。ピボットテーブルをグリッドの端より外へ押し出す行や列の挿入は、`StatusCode.PreconditionFailed` で失敗します。編集でレポートが端を越えて広がる場合は、レポートがブロックされます。詳しくは [レポートがブロックされたとき](#blocked-report) を参照してください。

キャッシュレコード、フィールド、レイアウト、フィルター、データフィールドの変更、ピボットの追加・削除などの作成操作は、ピボット結果に依存する数式セルを再計算待ちにし、派生レイアウトを無効化します。次の計算、つまり Auto モードの次の読み出しか `recalc()` の後に、`GETPIVOTDATA` が変更後の結果を読み取ります。削除したピボットを同じ起点に作り直すと、依存する数式が再計算待ちに戻り、次の計算で値を回復できます。

## レポートがブロックされたとき {#blocked-report}

レポートには、レイアウトが覆うすべてのセルが必要です。ピボットの編集（フィールド、アイテム、オプション、フィルター、グループ化）、`cache.refresh()`、`pivot.project()` で、レポートが使用中のセルやシートの端を越えて広がる場合も、変更そのものは適用されます。ただしレポートは描画されません。古いレポートのセルは消去され、起点のセルは書式を保ったまま `#SPILL!` になり、妨げているものはそのまま残ります。値、`=""` の数式、結合範囲の任意のセル、従来の配列数式、データテーブルの結果セル、テーブル、スピル範囲、別のピボットのレポートは、どれもセルを使用中にします。書式だけのセルは使用中に数えず、その上にレポートを描画すると書式は消えます。ブロックされたレポートを読む `GETPIVOTDATA` は `#REF!` を返します。

`pivot.getSpill()`（Python は `get_spill`）は、レポートの範囲を、起点より上のページフィールドの行も含めて返します。起点のセルで `ws.getSpill()` が返すものと同じレコードで、レポートのほかのセルでは `ws.getSpill()` は `null` です。`anchor` はレポートの起点のセルで、`range` に含まれるページフィールドの行より下にあります。描画されているレポートでは `{ anchor, blocked: false, cause: null, range }` で、最後に描画した範囲が入ります。ブロックされたレポートでは `{ anchor, blocked: true, cause, range }` で、レポートに必要な範囲が入ります。シートの端を越える範囲は、シート内に切り詰めて返します。`cause` は `SpillCause.Occupied`、`SpillCause.Merged`、`SpillCause.BeyondEdge`（Python は `OCCUPIED`、`MERGED`、`BEYOND_EDGE`）のどれかです。範囲がシートの端を越える場合は、シート内に何があっても `BeyondEdge` になります。それ以外は、行優先の順で最初に見つかった妨げで決まります。ブロックされたレポートは、XLSX と XLSB のどちらに保存しても、ブロックされた形のまま書き出されます。そのファイルを読み込むとレポートはブロックされたままで、起点のセルは `#SPILL!` を返し、範囲が空けば描画されます。ブロックされたレポートの `isProjectionPending()` は `false` で、`getLayout()` は描画されるはずのレイアウトを返します。

範囲が空いたあとの最初の計算で、レポートが描画されます。`CalcMode.Auto` では次の読み出し、`CalcMode.Manual` では `wb.recalc()` です。結合の解除のように書式だけを変える操作では計算が始まりません。一緒に更新した 2 つのレポートがぶつかる場合は、相手の現在のレポートに食い込む側がブロックされます。新しい範囲同士だけが重なる場合は、先に作ったピボットが描画されます。

::: code-group

```js run [JavaScript]
import createFormulon, { PivotAggregation, PivotAxis, SpillCause } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10], ['West', 30], ['North', 5]])
const cache = wb.addPivotCache()
cache.setWorksheetSource({ range: 'Sheet1!A1:B3' })
cache.refresh()
const pivot = ws.addPivot({ name: 'SalesSummary', cacheId: cache.cacheId, anchor: 'D1' })
pivot.setFieldAxis('Region', PivotAxis.Row)
pivot.addDataField({ fieldIndex: 'Sales', aggregation: PivotAggregation.Sum })
ws.setFormula('G1', '=GETPIVOTDATA("Sales",D1,"Region","East")')
ws.setText('D5', 'note') // the row below Grand Total

// A third region needs one more row, and D5 is taken.
cache.setWorksheetSource({ range: 'Sheet1!A1:B4' })
cache.refresh()
console.log(String(ws.getValue('D1')), String(ws.getValue('G1'))) // #SPILL! #REF!
const spill = pivot.getSpill()
console.log(spill.blocked, formulon.enumName(SpillCause, spill.cause), spill.range.lastRow) // true Occupied 4
console.log(pivot.isProjectionPending()) // false

ws.setBlank('D5')
console.log(ws.getValue('D5'), ws.getValue('G1'), pivot.getSpill().blocked) // Grand Total 10 false
```

```python run [Python]
from formulon import (
    PivotAggregation, PivotAxis, PivotDataFieldInput, PivotInput,
    PivotWorksheetSourceInput, Workbook,
)

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values('A1', [['Region', 'Sales'], ['East', 10], ['West', 30], ['North', 5]])
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B3'))
    cache.refresh()
    pivot = ws.add_pivot(PivotInput(name='SalesSummary', cache_id=cache.cache_id, anchor='D1'))
    pivot.set_field_axis('Region', PivotAxis.ROW)
    pivot.add_data_field(PivotDataFieldInput(field_index='Sales', aggregation=PivotAggregation.SUM))
    ws.set_formula('G1', '=GETPIVOTDATA("Sales",D1,"Region","East")')
    ws['D5'] = 'note'  # the row below Grand Total

    # A third region needs one more row, and D5 is taken.
    cache.set_worksheet_source(PivotWorksheetSourceInput(range='Sheet1!A1:B4'))
    cache.refresh()
    print(ws['D1'], ws['G1'])  # #SPILL! #REF!
    spill = pivot.get_spill()
    print(spill.blocked, spill.cause.name, spill.range.last_row)  # True OCCUPIED 4
    print(pivot.is_projection_pending())  # False

    ws.set_blank('D5')
    print(ws['D5'], ws['G1'], pivot.get_spill().blocked)  # Grand Total 10.0 False
```

:::

フィールドをまだ置いていないピボットは、Excel と同じ空のプレースホルダーとして描画されます。起点から幅 3 列、高さ 18 行の枠線付きの枠で、値はありません。そのため `ws.addPivot` は、この範囲が使用中のときやシートの端を越えるときに `StatusCode.PreconditionFailed` で失敗し、何も作りません。`pivot.setAnchor(cell)` は、Excel の切り取りと貼り付けと同じようにレポートを移動します。移動先にある値、数式、結合範囲、スピルのセル、移動先に完全に収まる従来の配列数式とデータテーブルは上書きされ、移動先のテーブルは削除されます。移動先が別のピボットにかかる場合、移動先の境界をまたぐ配列数式やデータテーブルがある場合、シートの端を越える場合は、何も変えずに `PreconditionFailed` で失敗します。


## 境界

- キャッシュがワークシートソースから作り直されるのは `refresh()` を実行したときだけです。ソースの設定、ソースのセルの編集、`project()` ではソースを読み直しません。
- 範囲ソースのシートで行、列、セルを挿入または削除すると、場所を問わずキャッシュのソースは編集済みになり、保存では Excel と同じく `dataSourceClean` フラグを書き出しません。定義名のソースが編集済みになるのは、行または列の挿入、削除で名前の範囲が変わったときだけです。編集済みの状態は次の更新まで続きます。読み込み、API での作成、更新の直後はいずれも編集済みではありません。テーブルのソースと、ほかのシートでの編集では編集済みになりません。範囲または定義名のソースのセルに数値、文字列、真偽値、エラー、空白を書き込んだ場合（ホストが並べ替えのために行う書き込みを含みます）と、そのソースに重なるオートフィルターを設定した場合も編集済みになります。
- 外部データ接続からの更新は、Formulon のローカル計算モデルの対象外です。
- 既存のピボットテーブルは読み取り・変更・投影・保持ができます。`.xlsb` から読み込んだピボットテーブルは、`.xlsx` と同じくモデルに取り込みます。リーダーが読み取れないものは保存されていたとおりに保持し、`.xlsb` への保存では残し、`.xlsx` への保存では書き出さずに `deferredFeatureCount` に数えます。`.xlsb` への保存では、`.xlsb` から読み込んで変更のないピボットテーブルは Excel が保存したとおりに、`.xlsx` から読み込んだもの、API で作ったもの、編集・更新をしたものはモデルから書き出します。ピボットグラフなど、エンジンがまだ `.xlsb` に書き出さない機能を持つピボットテーブルは、そのキャッシュと、同じキャッシュを使うほかのピボットテーブルとともに書き出さず、`deferredFeatureCount` に数えます（[XLSB](/ja/workbook/file-formats#xlsb)）。文書化されたモデルの外にある機能を含むファイルでは、元のワークブックとの互換性検査を続けてください。

## 次に読むもの

- [ワークブック操作](/ja/workbook/operations) ─ より広いワークブック編集 API
- [ファイル形式](/ja/workbook/file-formats) ─ ピボットテーブル / ピボットキャッシュの保持境界
- [対象外の機能](/ja/compatibility/non-goals) ─ 外部接続とローカルエンジンの範囲
