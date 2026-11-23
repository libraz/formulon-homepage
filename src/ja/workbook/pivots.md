---
description: Excel のピボットテーブルをピボットキャッシュから作成し、pivot.getLayout() で投影結果を読み取り、レポートがブロックされる場合を説明します。
---

# PivotTable

ピボットテーブルは、元データの列とレコードを保持する **ピボットキャッシュ** と、それらをシート上で分類・集計する **ピボットテーブル** から構成されます。最初にキャッシュを作成してワークシートソースを設定し、キャッシュを更新してから、ピボットテーブルを作成・設定してください。

<CellFeatureDemo feature="pivots" />

## できること

- ワークシートのソースを持つピボットキャッシュから、ピボットテーブルを作成する: [単純な集計を作成する](#単純な集計を作成する)
- `pivot.getLayout()` で、投影されたレポートをセルの一覧として読み取る: [ハンドルと投影](#ハンドルと投影)
- キャッシュを変更したあと、`pivot.project()` でレポートを書き直す: [ハンドルと投影](#ハンドルと投影)
- ワイルドカードによる照合で、ラベルをキャプションで絞り込む: [キャプションフィルター](#キャプションフィルター)
- レポートがブロックされる場合と、再び描画される場合を確認する: [レポートがブロックされたとき](#blocked-report)
- レポートを移動し、空のピボットを扱う: [空のピボットとレポートの移動](#空のピボットとレポートの移動)

## ハンドルと投影

Formulon は、設定済みのキャッシュをワークシートのセルへ投影します。ピボットの作成時や編集時に、レポートが起点のセルへ書き込まれ、`pivot.getLayout()` は同じ投影結果をセルの一覧として返します。

キャッシュやそのレコードを変更すると、ピボットは保留状態になります（`pivot.isProjectionPending()`）。`pivot.project()` でレポートを書き込み直します。

| 呼び出し | 動作 |
| --- | --- |
| `ws.addPivot(input)` | `Pivot` ハンドルを返します。 |
| `ws.pivot(ref)` または `ws.listPivots()` | 既存のピボットの同じハンドルを返します。 |
| `ws.removePivot(ref)` | ピボットを削除します。そのハンドルの `sheet` 以外のメンバーは、以後すべて `StatusCode.NotFound` を投げます。 |
| `wb.addPivotCache()` | `PivotCache` ハンドルを返します。 |
| `wb.pivotCache(id)` と `wb.listPivotCaches()` | キャッシュを取得します。 |
| `cache.refresh()` | Excel の「更新」と同じように、ワークシートソースからキャッシュを作り直します（[キャッシュを更新する](/ja/workbook/pivot-caches#refresh) を参照）。 |

`ref` はピボットの番号（`ws.listPivots()` での位置）、名前、または `Pivot` なので、`ws.pivot('SalesSummary').getLayout()` と書けます。同名のピボットがあれば最初のものが使われ、存在しない名前は `StatusCode.NotFound` を投げます。

ハンドルは、ピボットが追加・削除されても対象のピボットに追随し、失敗した編集のあとも使い続けられます。

外部データ接続からの更新は対象外です。

## テキストの照合

ピボット項目のグループ化、ラベル、順序は、ワークブックで選択した Excel プロファイルを使います。Mac プロファイルは各ロケールの実測照合順序を使い、Windows プロファイルは Windows Excel 365 ja-JP で実測した Windows の単語順を使います。プロファイルは実行時の状態で、ワークブックには保存されません。詳しくは [テキスト照合](/ja/compatibility/text-collation) を参照してください。

### キャプションフィルター

キャプションフィルター（`LabelContains`、`LabelBeginsWith`、および保存された begins / ends / contains 条件とその否定条件）は、実行中のプロファイルの `compare` 照合順序で SEARCH と同じワイルドカード照合を行います。

- 大文字・小文字、幅、かなは 1 文字ずつ折りたたみます。
- `*` は任意の連続に一致します。
- `?` は 1 文字に一致します。
- `~` は次のワイルドカードを文字どおり扱うエスケープです。

読み込んだピボットは更新時に保存済みのワイルドカードパターンを照合し、API で設定したラベルフィルターも同じ規則を使います。

## 単純な集計を作成する

この例では、`Region` / `Product` / `Sales` のキャッシュを作り、行の階層と合計値を `E1` を起点に設定します。

ピボットのフィールドは、キャッシュのフィールドと同じ順序で 1 つずつ用意されます。フィールドはソース名またはキャッシュ内の位置で指定し、`pivot.setFieldAxis(field, axis)` で配置します。`cache.refresh()` はソースの見出し行をフィールド名として、その下の各行をレコードとして読み込みます。

エンジンは投影したレポートを起点からシートへ書き込むので `E1` は `Row Labels` になります。`pivot.getLayout()` は同じセルを種別と階層の深さつきで、ホストでの表示用に返します。

C ABI を直接使う場合、`PivotAxis.Row` は `0`、`PivotAxis.Value` は `2`、`PivotAggregation.Sum` は `0` です。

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

ピボットの `anchor` はレポート左上のセルで、`'E1'` のような A1 形式のセル、または 0 始まりの `{ row: 0, col: 4 }`（Python は `CellAddress`）で指定します。起点は投影したレポートの位置を示し、エンジンはそのレポートを `E1` とその周辺のセルへ書き込みます。

レイアウトのセルの `value` はネイティブな値で、日付ラベルはシリアル値として読めます。日付かどうかは `numberFormat` で分かります。

新規ピボットを保存するにはキャッシュソースの設定が必要です。設定なしでは Excel が修復を提案するパッケージになるため、`save()` は失敗します。保存するとピボットテーブルの定義とキャッシュが保持され、Excel が表示と更新を行えます。

## 試してみる

下の小さな売上表でピボットを試せます。元の行は読み取り専用の `formulon-cell` グリッドに表示し、同じ行をピボットキャッシュに読み込んでいます。行フィールド、任意の列フィールド、集計方法を選ぶとピボットを組み直し、エンジンが返すレイアウトのセルを表示します。結果はページが描画したもので、シートには書き込まれません。

<PivotDemo />

## 投影結果を調べる

ここから先の例は、短いセットアップから始まります。`A1:B3` から更新した `Region` / `Sales` のキャッシュと、`Region` ごとに `Sales` を合計するピボットです。

`pivot.getLayout()` / `get_layout()` は、投影した `range`（なければ `null`）と `cells` を返します。各セルは次のメンバーを持ちます。

| メンバー | 内容 |
| --- | --- |
| `row`、`col` | セルの位置です。 |
| `value` | ネイティブな値です。 |
| `kind` | `PivotCellKind` です。 |
| `depth` | 階層の深さです。 |
| `fieldName` | フィールド名です。 |
| `numberFormat` | 表示形式です。 |
| `expansion` | 展開 / 折りたたみボタンの状態で、下に示します。 |

`expansion` は、Excel が行や列のアイテムのラベルの横に表示する展開 / 折りたたみボタンの状態です。

| `expansion` | 意味 |
| --- | --- |
| `PivotCellExpansion.Collapsed`（`1`） | 内側のフィールドのアイテムを隠しています。 |
| `Expanded`（`0`） | 内側のフィールドのアイテムを表示しています。 |
| `null` | ボタンのないセルです。最も内側のフィールドのラベル、小計、総計、見出し、データのセルがこれにあたります。 |

Python では `PivotCellExpansion.COLLAPSED` / `EXPANDED` / `None`、C では `fm_pivot_cell_info_t::expansion` で、ボタンがないときは `FM_PIVOT_CELL_EXPANSION_ABSENT`（`-1`）です。

`getLayout()` はピボットを評価するだけで、何も書き込みません。エンジンはピボットの作成時や編集時にレポートをワークシートのセルへ書き込みます。キャッシュやレコードを変更すると `pivot.isProjectionPending()` が `true` になり、`pivot.project()` か `cache.refresh()` を実行するまでシートのセルは古いままです。保存するとピボットテーブルの定義とキャッシュが保持され、Excel が表示と更新を行えます。

<DiagramGrid :regions="[
  { range: 'D1:E4', label: 'range: 投影されたレポート（D1 を起点）', tone: 'outline' },
  { range: 'D1:E1', label: 'Header: Row Labels とデータフィールドの見出し', tone: 'alt' },
  { range: 'D2:D3', label: 'RowLabel: 行アイテムごとに 1 セル', tone: 'card' },
  { range: 'E2:E3', label: 'Data: 集計された値', tone: 'card' },
  { range: 'D4:E4', label: 'GrandTotal: 総計の行', tone: 'alt' }
]" :marks="[
  { cell: 'D2', text: 'East' }, { cell: 'E2', text: '10' },
  { cell: 'D3', text: 'West' }, { cell: 'E3', text: '30' },
  { cell: 'E4', text: '40' }
]" label="D1 を起点とする Region / Sales のピボットは D1:E4 に及びます。1 行目は Header のセル、2 行目と 3 行目は RowLabel と Data のセルが 1 つずつ、4 行目は GrandTotal のセルです。" caption="各領域が PivotCellKind です。この図のセルはすべて expansion が null です。行ラベルは最も内側のフィールドのラベルなので、Excel はボタンを描きません。" />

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

## フィールド名、範囲、再計算

フィールド名は 1 つのピボットフィールドに一意に解決できなければなりません。同じ名前が異なるフィールドに使われている場合、フィルターの設定は曖昧な名前を既存のフィルターを変更せずに拒否します。値フィルターで未知のフィールド名を指定した場合も設定時に拒否されます。`GETPIVOTDATA` は、フィールド名が曖昧な場合に `#REF!` を返します。

新しいピボットはワークシートのグリッド内に収まる必要があります。ピボットテーブルをグリッドの端より外へ押し出す行や列の挿入は、`StatusCode.PreconditionFailed` で失敗します。編集でレポートが端を越えて広がる場合は、レポートがブロックされます。詳しくは [レポートがブロックされたとき](#blocked-report) を参照してください。

キャッシュレコード、フィールド、レイアウト、フィルター、データフィールドの変更、ピボットの追加・削除などの作成操作は、ピボット結果に依存する数式セルを再計算待ちにし、派生レイアウトを無効化します。次の計算、つまり Auto モードの次の読み出しか `recalc()` の後に、`GETPIVOTDATA` が変更後の結果を読み取ります。削除したピボットを同じ起点に作り直すと、依存する数式が再計算待ちに戻り、次の計算で値を回復できます。

## レポートがブロックされたとき {#blocked-report}

レポートには、レイアウトが覆うすべてのセルが必要です。ピボットの編集（フィールド、アイテム、オプション、フィルター、グループ化）、`cache.refresh()`、`pivot.project()` で、レポートが使用中のセルやシートの端を越えて広がる場合も、変更そのものは適用されます。ただしレポートは描画されません。

- 古いレポートのセルは消去されます。
- 起点のセルは書式を保ったまま `#SPILL!` になります。
- 妨げているものはそのまま残ります。

値、`=""` の数式、結合範囲の任意のセル、従来の配列数式、データテーブルの結果セル、テーブル、スピル範囲、別のピボットのレポートは、どれもセルを使用中にします。書式だけのセルは使用中に数えず、その上にレポートを描画すると書式は消えます。

ブロックされたレポートを読む `GETPIVOTDATA` は `#REF!` を返します。

### ブロックされたレポートを読む

`pivot.getSpill()`（Python は `get_spill`）は、レポートの範囲を、起点より上のページフィールドの行も含めて返します。起点のセルで `ws.getSpill()` が返すものと同じレコードで、レポートのほかのセルでは `ws.getSpill()` は `null` です。`anchor` はレポートの起点のセルで、`range` に含まれるページフィールドの行より下にあります。

| レポート | レコード |
| --- | --- |
| 描画されている | `{ anchor, blocked: false, cause: null, range }` で、最後に描画した範囲が入ります。 |
| ブロックされている | `{ anchor, blocked: true, cause, range }` で、レポートに必要な範囲が入ります。シートの端を越える範囲は、シート内に切り詰めて返します。 |

`cause` は `SpillCause.Occupied`、`SpillCause.Merged`、`SpillCause.BeyondEdge`（Python は `OCCUPIED`、`MERGED`、`BEYOND_EDGE`）のどれかです。範囲がシートの端を越える場合は、シート内に何があっても `BeyondEdge` になります。それ以外は、行優先の順で最初に見つかった妨げで決まります。

ブロックされたレポートは、XLSX と XLSB のどちらに保存しても、ブロックされた形のまま書き出されます。そのファイルを読み込むとレポートはブロックされたままで、起点のセルは `#SPILL!` を返し、範囲が空けば描画されます。ブロックされたレポートの `isProjectionPending()` は `false` で、`getLayout()` は描画されるはずのレイアウトを返します。

### レポートが再び描画されるとき

範囲が空いたあとの最初の計算で、レポートが描画されます。`CalcMode.Auto` では次の読み出し、`CalcMode.Manual` では `wb.recalc()` です。結合の解除のように書式だけを変える操作では計算が始まりません。

一緒に更新した 2 つのレポートがぶつかる場合は、相手の現在のレポートに食い込む側がブロックされます。新しい範囲同士だけが重なる場合は、先に作ったピボットが描画されます。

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

### 空のピボットとレポートの移動

フィールドをまだ置いていないピボットは、Excel と同じ空のプレースホルダーとして描画されます。起点から幅 3 列、高さ 18 行の枠線付きの枠で、値はありません。そのため `ws.addPivot` は、この範囲が使用中のときやシートの端を越えるときに `StatusCode.PreconditionFailed` で失敗し、何も作りません。

`pivot.setAnchor(cell)` は、Excel の切り取りと貼り付けと同じようにレポートを移動します。移動先にある値、数式、結合範囲、スピルのセル、移動先に完全に収まる従来の配列数式とデータテーブルは上書きされ、移動先のテーブルは削除されます。次の場合は、何も変えずに `PreconditionFailed` で失敗します。

- 移動先が別のピボットにかかる。
- 移動先の境界をまたぐ配列数式やデータテーブルがある。
- シートの端を越える。


## 境界

- キャッシュがワークシートソースから作り直されるのは `refresh()` を実行したときだけです。ソースの設定、ソースのセルの編集、`project()` ではソースを読み直しません。
- 範囲ソースのシートで行、列、セルを挿入または削除すると、場所を問わずキャッシュのソースは編集済みになり、保存では Excel と同じく `dataSourceClean` フラグを書き出しません。
  - 定義名のソースが編集済みになるのは、行または列の挿入、削除で名前の範囲が変わったときだけです。
  - 編集済みの状態は次の更新まで続きます。読み込み、API での作成、更新の直後はいずれも編集済みではありません。
  - テーブルのソースと、ほかのシートでの編集では編集済みになりません。
  - 範囲または定義名のソースのセルに数値、文字列、真偽値、エラー、空白を書き込んだ場合（ホストが並べ替えのために行う書き込みを含みます）と、そのソースに重なるオートフィルターを設定した場合も編集済みになります。
- 外部データ接続からの更新は、Formulon のローカル計算モデルの対象外です。
- 既存のピボットテーブルは読み取り・変更・投影・保持ができます。
  - `.xlsb` から読み込んだピボットテーブルは、`.xlsx` と同じくモデルに取り込みます。リーダーが読み取れないものは保存されていたとおりに保持し、`.xlsb` への保存では残し、`.xlsx` への保存では書き出さずに `deferredFeatureCount` に数えます。
  - `.xlsb` への保存では、`.xlsb` から読み込んで変更のないピボットテーブルは Excel が保存したとおりに、`.xlsx` から読み込んだもの、API で作ったもの、編集・更新をしたものはモデルから書き出します。
  - ピボットグラフなど、エンジンがまだ `.xlsb` に書き出さない機能を持つピボットテーブルは、そのキャッシュと、同じキャッシュを使うほかのピボットテーブルとともに書き出さず、`deferredFeatureCount` に数えます（[XLSB](/ja/workbook/xlsb)）。
  - 文書化されたモデルの外にある機能を含むファイルでは、元のワークブックとの互換性検査を続けてください。

## 次に読むもの

- [シート・セル・構造](/ja/workbook/operations) ─ より広いワークブック編集 API
- [ファイル形式](/ja/workbook/file-formats) ─ ピボットテーブル / ピボットキャッシュの保持境界
- [対象外の機能](/ja/compatibility/non-goals) ─ 外部接続とローカルエンジンの範囲
- [ピボットキャッシュ](/ja/workbook/pivot-caches) — ワークシートソース、更新、キャッシュの手動作成。
- [ピボットのフィールド設定](/ja/workbook/pivot-fields) — フィールドの配置、フィルター、グループ化、計算フィールド。
