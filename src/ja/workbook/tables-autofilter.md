---
description: 'WASM・Native Node・Python の API でワークシートのテーブルと AutoFilter を作成する方法です。テーブルハンドル、列、名前変更、行・列の挿入、スタイル、フィルター範囲を扱います。'
---

# テーブルと AutoFilter

ワークシートのテーブルと AutoFilter は `Sheet` ハンドルで作成し、`Table` ハンドルで読み戻します。このページでは、テーブルの作成・名前変更・編集、テーブルとピボットテーブルのスタイル、テーブルとシートの AutoFilter 範囲が編集にどう追従するかを説明します。

<CellFeatureDemo feature="tables" />

## できること

- `ws.addTable` で範囲からテーブルを作成する: [テーブルの作成](#テーブルの作成)
- 列やテーブルの名前を変更する: [列名の変更](#列名の変更)、[テーブルの名前変更](#テーブルの名前変更)
- 見出し行と集計行を切り替える: [見出し行](#見出し行)、[集計行](#集計行)
- 行と列を挿入し、テーブルの範囲と数式が追従することを確かめる: [行と列の挿入](#行と列の挿入)
- テーブルとピボットテーブルのスタイルを選ぶ: [テーブルとピボットテーブルのスタイル](#テーブルとピボットテーブルのスタイル)
- テーブルとシートの AutoFilter の範囲を編集に追従させる: [AutoFilter](#autofilter)

## ハンドルと取得

WASM、Native Node、Python はシートでワークシートテーブルを作成できます。

| 呼び出し | 動作 |
| --- | --- |
| `ws.addTable(input)`（Python は `add_table()`） | 新しいテーブルの `Table` ハンドルを返します。 |
| `ws.table(ref)` | 既存のテーブルを取得します。 |
| `ws.listTables()` | 一覧を返します。 |
| `ws.removeTable(ref)` | 削除します。 |
| `wb.table(name)` | テーブル名はワークブック内で一意なので、どのシートのテーブルも名前で取得します。 |

`ref` は、そのシート上のインデックス（`ws.listTables()` が返す位置）、`name`（`ws.removeTable('Sales')`）、または `Table` です。存在しない名前は `StatusCode.NotFound` を投げます。

ハンドルは、テーブルの追加・削除、行や列の編集、テーブルの名前変更があっても対象のテーブルに追随します。テーブルを削除すると、`workbook` 以外のメンバーはすべて `StatusCode.NotFound` を投げます。

## テーブルの作成

新しいテーブルは、`styleName` を省略するとワークブックの `tableStyleName` の既定値（`wb.updateTableStyleDefaults({ tableStyleName: 'TableStyleLight9' })`）を使い、未設定なら行の縞模様つきの `TableStyleMedium2` です。新しいピボットも同じ既定値から `pivotStyleName` を取ります。

テーブルの `columns` を指定する場合は `range` の列幅と一致させます。見出し行がある場合、文字が入っている見出しセルはその名前と一致している必要があり、空の見出しセルには名前が書き込まれます。`columns` を省略すると、列名は見出しセルから読み取られます。

見出し行だけの `range` には下に空のデータ行が 1 行加わり、テーブルの列にある埋まったセルは下へ移動します。グリッドの最終行では `StatusCode.PreconditionFailed` を送出します。

`addTable({ totalsRow: true })` の `range` は、集計行をすでに含む範囲です。

部分更新では省略したメタデータが保持され、既存テーブルの AutoFilter はテーブルの `range` だけを書き換えて追従します。

## テーブル名と範囲

テーブルの作成と名前変更では、Excel が受け付けない `displayName` に `StatusCode.InvalidArgument` を投げます。対象は次のとおりです。

- `T1` のようなセル番地
- `R2D2`（ドイツ語のプロファイルでは `Z1S1x`）のように、プロファイルの R1C1 表記の参照で始まる名前
- `TRUE` と `FALSE`
- 数字で始まる名前
- 空白を含む名前
- ほかのテーブルや定義名がすでに使っている名前

名前は[定義名](/ja/workbook/names-links)と同じく、大文字と小文字、全角と半角、ひらがなとカタカナを区別せずに比較するため、`Sales` と `SALES` は衝突します。

作成時は、ほかのテーブル、ピボットテーブル、データテーブル、複数セルの配列数式に重なる範囲と、結合セルの途中で切れる範囲も拒否します。範囲内に収まる結合セルは、Excel と同じく結合を解除します。

`table.update` でテーブルの `range` を変更する場合も同じ重なりを拒否し、新しい範囲に結合セルがあれば拒否します。先頭行は動かせず、見出し行のあるテーブルにはデータ行が 1 行以上必要です。

## 名前、プロパティ、スタイルオプション

`table.name` は数式と `wb.table()` が使う名前で、`table.rename('Rev')` で変更します。

| 呼び出し | 動作 |
| --- | --- |
| `table.getProperties()`（Python は `table.get_properties()`） | `TableProperties` レコードを返します。真偽値の `headerRow` と `totalsRow`、各列の `totalsRowFunction`・`totalsRowLabel`・`totalsRowFormula`・`calculatedFormula` を含みます。Python も同じフィールドを返します。 |
| `table.getStyleOptions()` | テーブルの `<tableStyleInfo>`（`styleName`、`showFirstColumn`、`showLastColumn`、`showRowStripes`、`showColumnStripes`）を返します。 |
| `table.updateStyleOptions(patch)` | 書いたキーだけを変更します。`styleName: null` でスタイルを外します。 |

## 列名の変更

`table.renameColumn(column, name)`（Python は `rename_column`）は、0 始まりの位置で 1 列の名前を変更します。ヘッダーセルに上書き入力した場合と同じ動作で、最終的な名前を返します。

- 空の名前にはプロファイルの `Column<N>` が付きます。
- 重複する名前には 2 以降で未使用の最小の番号が付きます。
- その列への構造化参照は追従します。

## テーブルの更新

`table.update(patch)` はパッチに書いたキーだけを変更します。Python では既定値が `UNCHANGED` のキーワード引数です。

| キー | 変更する内容 |
| --- | --- |
| `headerRow` / `totalsRow` | 見出し行と集計行のフラグです。 |
| `columns` | 列ごとの集計と計算列の設定です。 |
| `range` | テーブルの大きさを変えます。A1 文字列か、テーブル自身のシートの `SheetRect` を渡します。 |

パッチは先にトグルを見出し行、集計行の順に適用し、そのあとで `range` と `columns` を切り替え後の形に照らして検証します。`range` の先頭行が切り替え後の先頭行と異なると `StatusCode.InvalidArgument` になります。どこかで拒否されるとパッチは一切適用されません。結果が変わらない切り替えは何もしません。

### 見出し行

`table.update({ headerRow: false })` は、見出しのセルを書式ごと削除して範囲から先頭の行を外し、テーブルの AutoFilter を取り除きます。列名は残ります。オフの間、`[#Headers]` を指す参照は `#REF!` になります。データ行のないテーブルでは `StatusCode.PreconditionFailed` で拒否されます。

`update({ headerRow: true })` の動作は 2 通りです。

- 1 行上がテーブルの列の範囲で空いていれば、そこに列名を書き込んでテーブルを上へ広げます。
- 空いていなければ、テーブルの列を先頭のデータ行から 1 行下へ移動して、空いた行に列名を書き込みます。

### 集計行

`table.update({ totalsRow: true })`（Python は `update(totals_row=True)`）は、テーブルの下に集計行を追加します。範囲は 1 行広がり、データ行はそのままで、新しい行に各列の集計セルが書き込まれます。

一度も集計行を表示していないテーブルと、行の削除で集計行を失ったテーブルには、Excel と同じ既定値が入ります。先頭の列にはプロファイルの言語のラベルが入ります。最後の列には、データセルがすべて日付でない数値なら `Sum`、そうでなければ `Count` が入ります。1 列だけのテーブルには関数だけが入ります。それ以外のテーブルでは、各列に保存された設定が戻ります。

テーブルの列の下にあるセルは、`CellShift.Down` を指定した `insertCells` と同じく 1 行下へ移動します。テーブルの列の下に、列をまたぐ結合、別のテーブル、ピボット、複数セルの配列数式、データテーブルがある場合は何も移動せず、すぐ下の行が空いていればその行を使います。空いていない場合と、テーブルがグリッドの最終行で終わっている場合は `StatusCode.PreconditionFailed` を送出し、何も変更しません。

`update({ totalsRow: false })` は集計行を取り除き、範囲を 1 行縮めます。

### 列の設定

`table.update({ columns })`（Python は `update(columns=[TableColumnPatch(...)])`）は、`i` 番目の要素で `i` 番目の列を変更します。キーは `totalsRowFunction`、`totalsRowLabel`、`totalsRowFormula`、`calculatedFormula` です。

| 要素 | 効果 |
| --- | --- |
| 省略したキー | 設定のまま変わりません。 |
| `null` | 設定を消します。 |
| `{}` | その列は変わりません。 |
| テーブルの列数より長い配列 | `StatusCode.IndexOutOfRange` を送出します。 |

`TableTotalsRowFunction.Custom` には空でない `totalsRowFormula` が必要で、空文字列は `StatusCode.InvalidArgument` です。読み取りが返す `TableColumn` も要素として渡せます（`name` は無視されます）。

`totalsRowFunction` は `TableTotalsRowFunction` で、`None`（0）、`Sum`、`Min`、`Max`、`Average`、`Count`、`CountNumbers`、`StdDev`、`Var`、`Custom`（9）です。

集計行が表示されている間は、その列の集計セルが設定に追随します。

- 組み込み関数なら `SUBTOTAL(109,Table[Column])` などの 1xx コードです。
- カスタムなら指定した数式です。
- それ以外ならラベルのテキストです。

逆に集計セルへ書き込むと列の設定が変わります。

| セルに書き込む内容 | 列の設定 |
| --- | --- |
| 文字列や数値 | ラベルになります。 |
| エンジン自身が書く 1xx 番台の `SUBTOTAL` の数式 | その関数になります。 |
| それ以外の数式 | `Custom` になります。 |
| セルを空にする | `None` になります。 |

計算列は[テーブルに行と列を挿入する](/ja/tasks/tables#insert-rows-and-columns)で説明しています。

### 行の削除

`ws.deleteRows` と `ws.deleteCells` は Excel のテーブルの規則に従います（[テーブルから行を削除する](/ja/tasks/tables#delete-rows-from-a-table)）。

| 範囲 | 結果 |
| --- | --- |
| 見出し行を含み、テーブル全体は含まない | `StatusCode.PreconditionFailed` を送出します。 |
| すべてのデータ行を含む | 先頭のデータ行が空の状態で残ります。 |
| 集計行を含む | 集計行をオフにして各列の集計の設定を消します。 |

## テーブルの名前変更

`table.rename(name)`（C は `fm_sheet_rename_table`）は、テーブルの名前を変更し、旧名を使う構造化参照を次の場所で書き換えます。

- セルの数式
- 定義名
- 条件付き書式
- 入力規則
- 計算列と集計行の数式
- グラフ系列

そのテーブルを元にしたピボットキャッシュも追随します。参照としてテーブル名だけを書いた式は書き換えず、名前の変更は全か無かで適用されます。

## 行と列の挿入

`table.insertRows(first?, last?)` と `table.insertColumns(first?, last?)`（Python は `insert_rows`、`insert_columns`）は、Excel のテーブル行・テーブル列の挿入と同じように、テーブルの内側に行や列を挿入します。

位置はシートの行・列ではなく、データ行とテーブル列の中で数えます。引数を省くと、集計行の上に 1 行、または最後の列の後ろに 1 列を追加します。

動くのはテーブル自身の列（または行）にあるセルだけなので、テーブルの横にあるデータは動かず、数式と構造化参照は追従します。新しい行には計算列の数式が入ります。新しい列の名前は左隣の列名かプロファイルの `Column<N>` から決まります。

| 条件 | 結果 |
| --- | --- |
| `first` が負か件数を超える | `StatusCode.IndexOutOfRange` |
| `last` が `first` より前かグリッドの外 | `StatusCode.InvalidArgument` |
| `first` を指定せずに `last` を渡す | `TypeError` |

集計行との関係と失敗する場合は [テーブルに行と列を挿入する](/ja/tasks/tables#insert-rows-and-columns) を参照してください。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
const table = ws.addTable({ range: 'A1:B3', name: 'Sales' })
ws.setFormula('D1', '=B3')
table.insertRows(1) // one data row before "West"
table.insertColumns() // one column after "Sales"
console.log(ws.getFormula('E1'), JSON.stringify(ws.getValues('A1:C1'))) // =B4 [["Region","Sales","Column1"]]
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales"))
    ws.set_formula("D1", "=B3")
    table.insert_rows(1)  # one data row before "West"
    table.insert_columns()  # one column after "Sales"
    print(ws.get_formula("E1"), ws["A1:C1"])  # =B4 [['Region', 'Sales', 'Column1']]
```

:::

集計行をオンにし、行を挿入して入力すると、テーブルの範囲と `Sales[Sales]` のような構造化参照がどう変わるかを確認できます。

<CellFeatureDemo feature="table-structure" />

## テーブルとピボットテーブルのスタイル

ユーザー定義のテーブルスタイルとピボットテーブルスタイルは、名前で管理します。

| 呼び出し | 動作 |
| --- | --- |
| `wb.listTableStyles()` | 列挙します。 |
| `getTableStyle(name)` | 名前を指定して読みます。 |
| `setTableStyle(style)` | 名前を指定して追加または置換します。 |
| `removeTableStyle(name)` | 削除します。 |

Python は `list_table_styles()`、`get_table_style()`、`set_table_style()`、`remove_table_style()` です。

スタイルは、名前、`table` / `pivot` フラグ、書式を付けた領域ごとの `elements` の要素で構成されます。

| フィールド | 意味 |
| --- | --- |
| `table`、`pivot` | 使用できる対象を示します（省略するとどちらも `true`）。 |
| `elements` の要素 `{ type, size?, dxfIndex? }` | 書式を付けた領域 1 つです。 |
| `type` | `TableStyleElementType`（`WholeTable`、`HeaderRow`、`FirstRowStripe` など）です。 |
| `size` | 縞の幅です（省略すると 1）。 |
| `dxfIndex` | 差分書式の指定です（`null` か省略は書式なしで領域だけを列挙します）。 |

`setTableStyle` は `TableStyleInput` を受け取り、`getTableStyle` が返す `TableStyle` はそのまま渡せます。名前は組み込みのテーブル、ピボットテーブル、スライサーのスタイル名にできず、同じ種類の要素は 1 つまでです。要素の `dxfIndex` がワークブックの差分書式の数以上だと `StatusCode.IndexOutOfRange` で失敗します。

読み込んだファイルのユーザー定義スタイルのうち、名前が組み込みスタイルと同じものは、デスクトップ版と同じく破棄し、その名前を指すテーブルとピボットテーブルは名前を保ちます。

スタイルを削除すると、スタイルのフラグにかかわらず、そのスタイルを使っていたテーブルはすべて既定のテーブルスタイルに、ピボットテーブルはすべて既定のピボットテーブルスタイルに切り替わります。そのスタイルを指していた既定の指定は `TableStyleMedium2` / `PivotStyleLight16` に戻ります。

`getTableStyleDefaults()` / `updateTableStyleDefaults({ tableStyleName, pivotStyleName })` はワークブックの既定のテーブルスタイル名とピボットテーブルスタイル名を読み書きします。`null` を渡すとその指定を削除し、空文字列は `StatusCode.InvalidArgument` で失敗します。

テーブルやピボットテーブルがスタイル名を受け取るところで、名前を検査します。

- `addTable`、`table.updateStyleOptions`、`pivot.updateStyleOptions`、`updateTableStyleDefaults` は、`table` / `pivot` フラグがその種類を除いているユーザー定義スタイルと、組み込みのスライサースタイルを `StatusCode.InvalidArgument` で拒否します。
- スタイル名を指定しない `addTable` と `addPivot` は、ワークブックの既定のスタイルがその種類を除いている場合に `StatusCode.PreconditionFailed` で失敗します。
- `setTableStyle` でスタイルを置き換えた結果、そのスタイルを使っているものの種類がフラグで除かれる場合は、`StatusCode.PreconditionFailed` で失敗し、何も変わりません。

## AutoFilter

ワークシート単位の AutoFilter XML は、完全な `<autoFilter>` 要素を不透明な値として扱えます。`ws.ooxml.getAutoFilterXml()` / `ws.ooxml.setAutoFilterXml()`（Python は `ws.ooxml.get_auto_filter_xml()` / `set_auto_filter_xml()`）で読み書きします。フィルター条件、並べ替え状態、拡張ペイロードはそのまま保持されます。

| setter に渡す値 | 結果 |
| --- | --- |
| `null`（Python は `None`） | AutoFilter を削除します。 |
| 空の文字列 | `StatusCode.InvalidArgument` で拒否します。 |
| 置き換える値 | 完全な `<autoFilter>` 要素である必要があります。 |

WASM・Native Node・Python は、シートとテーブルの型付き AutoFilter も公開します。条件を設定するだけでは行の表示状態は変わりません。評価して結果を確認するか、適用して行を表示・非表示にします。設定・適用・条件の解除・フィルターの削除の違いは [フィルターと入力規則](/ja/workbook/filters-validation) を参照してください。

行・列の挿入 / 削除では、シートとテーブルの AutoFilter 範囲も対象データと一緒に移動します。編集で範囲全体がなくなった場合はフィルターを削除します。範囲内で列を挿入・削除すると、フィルター条件の列位置も移動します。

## 次に読むもの

- [フィルターと入力規則](/ja/workbook/filters-validation) ─ AutoFilter の条件の設定、評価、適用、クリア
- [図形・スライサー・スパークライン](/ja/workbook/shapes-sparklines) ─ テーブルを絞り込むテーブルスライサー
- [シート・セル・構造](/ja/workbook/operations) ─ テーブルをセルと一緒に動かす行・列の編集
- [`Table` ハンドル](/ja/api/wasm#table-handle)（[Python](/ja/api/python#table-handle)）─ `insertRows`、`insertColumns` などのテーブルメンバー
