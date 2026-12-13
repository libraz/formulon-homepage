---
description: ネイティブの Excel テーブルとピボットテーブルを作成し、入力範囲の検証、グローバルなインデックス、XLSX 保存の注意点を確認します。
---

# テーブルとピボットテーブル

`formulon_table_operation` はネイティブの Excel テーブル（Table）を作成します。`formulon_create_pivot` はワークシートを元にしたピボットキャッシュ（PivotCache）とネイティブのピボットテーブル（PivotTable）を作成します。これらは Excel がフィルター、更新、検査に使えるワークブックのメタデータとして保存されます。

ワークブックに必要な機能からオブジェクトを選びます。

| オブジェクト | 含まれるもの | 適した用途 |
| --- | --- | --- |
| `formulon_set_range` で書き込むワークシート範囲 | 値と数式を含む通常のセル。テーブルのメタデータはありません。 | データの保存や計算だけが必要な場合。 |
| [`formulon_build_document`](/ja/mcp/authoring) の `table` ブロック | 見出し、数式、幅、任意の帯状塗りつぶしを持つ書式付きセルグリッド。ネイティブの Excel テーブルではありません。 | 印刷用フォームやレポートのレイアウトを作る場合。 |
| `formulon_table_operation` のネイティブテーブル（Table） | フィルターメタデータ、TableStyle、任意の合計行を持つ名前付きテーブル。 | Excel のテーブル機能をデータに使う場合。 |
| `formulon_create_pivot` のピボットテーブル（PivotTable） | PivotCache を通じて入力範囲をグループ化・集計するレポートオブジェクト。 | 複数の項目でグループ化した集計が必要な場合。 |

4 種類ともワークシート上ではグリッドに見えますが、ワークブック内での扱いは異なります。ピボットテーブルのレポートは `layout.cells` に返されるほか、アンカーのセルから始まるワークシートのセルにも描画され、`formulon_get_range`、`formulon_get_cell`、`formulon_preview_range` で読み取れます。

## ネイティブのワークシートテーブル

### 作成と一覧

作成には `sessionId`、`operation: "create"`、`range`（または別名の `ref`）、空でないネイティブ名 `name` が必要です。範囲は 1 枚のシート内の A1 矩形です。

| 項目 | 意味 |
| --- | --- |
| `sheet` | シート名のない `range` または `ref` に使うシートです。範囲にシート名があれば範囲側を優先します。 |
| `columns` | 列ごとの設定です。`i` 番目の要素が `i` 番目の列に対応し、`name`、`totalsRowFunction`、`totalsRowLabel`、`totalsRowFormula`、`calculatedFormula` をどれも任意で指定します。[列の設定](#totals-and-toggles)を参照してください。 |
| `headerRow` | 範囲の先頭行を見出しにするかどうかです。作成時の既定値は `true` です。`false` の場合、`columns` で名前を付けなければ、列名は `Column1` から `ColumnN` になります。 |
| `totalsRow` | 合計行を持つかどうかです。作成時の既定値は `false` です。 |
| `showFirstColumn`、`showLastColumn`、`showRowStripes`、`showColumnStripes` | スタイルのトグルです。スタイル付きのテーブルは縞模様の行が有効な状態で始まります。 |
| `style` / `styleName` | Excel の TableStyle 名です。2 つは同じ意味で、両方を指定した場合は `styleName` を優先します。 |

`name` はすべての列に指定するか、どの列にも指定しないかのどちらかです。指定した名前はそのままエンジンに渡されます。指定しない場合は、エンジンが Excel と同じ規則で列名を付けます。見出し行から名前を取り、空の見出しは `Column1` に、前の見出しと大文字小文字を区別せず重なる見出しは番号付き（`Qty` の後の `qty` は `qty2`）に、数値はその文字列（`5`）になります。見出し行がない場合は `Column1` から `ColumnN` です。

セルアドレスに読める名前（`A1`、`Tbl2`）は `InvalidArgument: Sheet.addTable input.name must not be a cell address (name=A1)` で、ほかのテーブルと重なる範囲は `PreconditionFailed: Sheet.addTable table range overlaps another table (ref=A1:B3)` で拒否されます。どちらも JSON 項目 `{code, message, context}` が付きます。

`operation: "list"` で全テーブルを一覧できます。`sheet` を渡すとシートで絞り込めます。一覧を絞り込んでもテーブルの `index` はワークブック全体の番号です。後で更新や削除を行うときは返された番号を使い、シートごとの位置に置き換えないでください。

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "create",
  "range": "Data!A1:C5",
  "name": "Sales",
  "style": "TableStyleMedium2",
  "headerRow": true,
  "totalsRow": false
}
```

作成結果には `session`、`table`、`status` が含まれます。`table` にはワークブック全体で通し番号の `index`、`name`、`displayName`、A1 の `ref`、数値の `sheet`、`sheetName`、エンジンのテーブルレコードである `raw` が含まれます。`raw` は `name`、`range`（`sheet` と 0 始まりの `rect`）、真偽値の `headerRow` と `totalsRow`、`columns`（列ごとの `{ name, totalsRowFunction, totalsRowLabel, totalsRowFormula, calculatedFormula }`、未設定の項目は `null`）、`styleName`、4 つの `show*` 切り替えを持ちます。ワークブックで最初のテーブルなら、典型的には `index: 0`、`ref: "A1:C5"`、`sheetName: "Data"` になります。

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "list",
  "sheet": "Data"
}
```

一覧結果には `count` と `tables` が含まれます。テーブルがない場合も `count: 0` の成功応答になります。`raw.columns` の各要素は入力 `columns` のレコードと同じキーを持つので、一覧で得た配列はそのまま作成時の `columns` に渡せます。更新時は作成専用の `name` を除いてください。

### 更新と削除

更新と削除にはワークブック全体で通し番号の `index` が必要です。

更新では `range` または `ref`、`name`、`style` または `styleName`、スタイルのトグル、`headerRow`、`totalsRow`、`columns` のいずれかを指定します。

- 更新では `columns` の中の `name` は拒否されます。列名を変えるには、`formulon_workbook_call` で `Table.renameColumn` を呼び出します。
- 更新は、先に `headerRow`、`totalsRow` の順でトグルを適用し、次に切り替え後の形に照らして `range` を検証し、最後に `columns` を適用します。
- 新しい範囲は既存テーブルと同じシートにあり、列数を変えないでください。
- 空文字列のスタイルは `TableStyle` を消します。

更新と削除では、変更または削除されたテーブルが作成時と同じ表現で返ります。

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "update",
  "index": 0,
  "ref": "Data!A1:C6",
  "totalsRow": true
}
```

#### `formulon_table_operation`: rename

```json
{ "sessionId": "sales-report", "operation": "update", "index": 0, "name": "SalesData" }
```

更新で名前を変更すると、そのテーブルを指す構造化参照も書き換わります。たとえば `=SUM(Sales[Amount])` は、変更後に `=SUM(SalesData[Amount])` になります。

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "remove",
  "index": 0
}
```

テーブルの作成・更新・削除では、エンジンを呼ぶ前にセッションを変更あり（dirty）にします。一覧取得では変更あり（dirty）の状態を変えません。下位層でエラーになった場合は、保存または入力元の再オープンを決める前にセッションを調べます。

## ピボットテーブルを作成する

`formulon_create_pivot` はワークシート範囲を読み取り、ワークシートを元にしたピボットキャッシュを作り、指定したセルにピボットテーブルを配置します。必須項目は `sessionId`、`sourceRange`、`target`、`name`、1 件以上の `values` です。

| 項目 | 意味 |
| --- | --- |
| `sourceRange` | 見出し行を含む A1 矩形です。シート名を含められます。 |
| `sourceSheet` | シート名のない `sourceRange` に使うシートです。既定値は最初のシートです。 |
| `target` | ピボットテーブルの左上セルです。レポートシート名を含められます。 |
| `targetSheet` | シート名のない `target` に使うシートです。既定値は入力シートです。 |
| `name` | ネイティブのピボットテーブル名です。 |
| `rows` | 行軸へ置く入力見出しです。既定値は `[]` です。 |
| `columns` | 列軸へ置く入力見出しです。既定値は `[]` です。 |
| `pages` | フィルター軸へ置く入力見出しです。既定値は `[]` です。 |
| `values` | 1 件以上の値フィールドです。`field`、省略可能な `aggregation`、`name`、`numberFormat` を持ちます。 |
| `layout` | `compact`（既定値）、`tabular`、`outline` のいずれかです。 |
| `grandTotals` | `{ "rows": boolean, "columns": boolean }` を指定できます。省略したメンバーの既定値は `true` です。 |
| `sourceLimit` | `2` から `10_000` の入力セル上限です。既定値は `10_000` です。 |

入力範囲には見出し行とデータ行が 1 行以上必要です。すべての見出しは、空でない一意な文字列でなければなりません。見出し行を含む入力セル数は `sourceLimit` 以下にします。

すべての入力見出しを、`rows`、`columns`、`pages`、または値フィールドのいずれか 1 つへ割り当てます。未知の項目、未使用の見出し、同じ軸での重複、軸と値の両方への割り当ては、キャッシュを変更する前の検証で拒否します。同じ入力値フィールドは、異なる集計と一意な表示用の `name` を持つ複数の `values` 項目で使えます。

利用できる集計は `sum`、`count`、`average`、`max`、`min`、`product`、`countNumbers`、`stddev`、`stddevp`、`var`、`varp` です。既定値は `sum` です。`name` を省略すると、`Sum of Amount` のような `<Aggregation> of <field>` を生成します。`numberFormat` は Excel の表示形式コードで、データフィールドを追加する前に登録します。

レポートは、`target` から幅 3 列、高さ 18 行の Excel の空の枠として始まります。この枠はシート内に収まり、空でないセル、スピル範囲、結合範囲、従来の配列数式のブロック、データテーブル、テーブル、別のピボットテーブルにかかってはいけません。かかる場合は呼び出しが失敗し、何も作られません。

拒否は `PreconditionFailed` で、たとえば `PreconditionFailed: Sheet.addPivot The report would overlap another PivotTable (sheet=Report)`、`... would overwrite non-empty cell Report!B10 (sheet=Report)`、`... would extend past the edge of the sheet (sheet=Report)` のようになり、JSON 項目 `{code, message, context}` が続きます。

完成したレポートが使用中のセルや結合範囲を必要とする場合やシートの端を越える場合は、Excel と同じくピボットテーブルは作られますが、ブロックされます。起点のセルは `#SPILL!` を表示し、`layout` は描画されるはずのレポートです。範囲が空いたあとの最初の再計算でレポートが描画されます。

結果の `spill` は、起点のセルに対する `formulon_trace` の `spillInfo` と同じレコードで、`blocked`、`cause`（`occupied`、`merged`、`beyondEdge` のどれか。描画されたレポートでは `null`）、`anchor`、`rows`、`cols`、`range` を持ちます。`range` は起点より上のページフィールドの行を含み、ブロックされたレポートではレポートに必要な範囲をシート内に切り詰めたものです。

入力範囲に数式がある場合、キャッシュのレコードを読む前に、手動計算で残った計算待ちを計算します。キャッシュまたはピボットテーブルの作成に失敗すると、サーバーはその呼び出しで作成したキャッシュとピボットテーブルの削除を試みます。削除も失敗する場合があり、セッションは変更あり（dirty）のままです。保存や再試行の前に、残ったオブジェクトを確認してください。

## エンドツーエンド例: 売上一覧とレポートのピボットテーブル

次のプロンプトは、入力一覧、ネイティブテーブル、レポートのピボットテーブルを分けて作成します。

```text
"sales-report" という名前のワークブックセッションを作成してください。最初のシート名を Data に変更し、Report というシートを追加します。Data!A1:C5 に Region、Product、Amount の売上一覧を書き込みます。Sales という名前のネイティブテーブルを TableStyle 付きで作成し、一覧からグローバルなインデックスを取得してください。North の売上を 6 行目へ追加してテーブルをそこまで拡張し、合計行をオンにします。Report!A1 に SalesByProduct を作成し、Region を行、Product を列に配置し、Amount から sum 集計の Revenue と average 集計の Average amount という 2 つの値フィールドを作ります。すべての入力見出しを 1 回ずつ割り当て、tabular レイアウトと両方の総計帯を有効にし、sourceLimit を 50 にします。入力データとネイティブのピボットテーブルのレイアウトを読み取り、元の売上一覧を /tmp/sales-report.png へプレビューし、/tmp/sales-report.xlsx に保存して損失情報を確認し、セッションを閉じてください。
```

ワークブックを開き、入力シートとレポートシートを作ります。空のセッションの最初のシートは、`Data!` の範囲へ書き込む前に名前を変更します。

#### `formulon_open_workbook`

```json
{
  "sessionId": "sales-report"
}
```

#### `formulon_sheet_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "rename",
  "index": 0,
  "newName": "Data"
}
```

#### `formulon_sheet_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "add",
  "name": "Report"
}
```

最初の 4 件のデータを書き込みます。入力範囲には見出し行を含め、テーブルを広げる前に 5 件目のデータを追加します。

#### `formulon_set_range`

```json
{
  "sessionId": "sales-report",
  "start": "Data!A1",
  "values": [
    ["Region", "Product", "Amount"],
    ["East", "Pen", 20],
    ["East", "Book", 10],
    ["West", "Pen", 5],
    ["South", "Pen", 7]
  ],
  "recalc": true
}
```

ネイティブテーブルを作成します。`columns` を省略すると、エンジンが 1 行目から列名を取ります。

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "create",
  "range": "Data!A1:C5",
  "name": "Sales",
  "style": "TableStyleMedium2"
}
```

ワークブックに先行するネイティブテーブルがなければ、結果は `table.index: 0`、`table.ref: "A1:C5"`、`table.sheetName: "Data"` です。シートごとに 0 から始まると仮定せず、この番号を保持します。

テーブルを一覧し、入力行を追加し、テーブルをその行まで広げてから、合計行をオンにします。

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "list"
}
```

#### `formulon_set_range`

```json
{
  "sessionId": "sales-report",
  "start": "Data!A6",
  "values": [["North", "Book", 12]],
  "recalc": false
}
```

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "update",
  "index": 0,
  "ref": "Data!A1:C6"
}
```

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "update",
  "index": 0,
  "totalsRow": true
}
```

範囲を広げても 3 列の幅は変わらず、`table.ref: "A1:C6"` が返ります。ワークシートへ行を追加しても、`ref` を更新するまではテーブルは広がりません。合計行をオンにすると 7 行目が加わり、`table.ref: "A1:C7"` が返ります。このテーブルは一度も合計行を表示していないので、Excel と同じ既定値が入ります。`A7` にはラベル `Total` が、`C7` には `=SUBTOTAL(109,[Amount])` が入り、再計算すると 54 になります。

レポートシートにピボットテーブルを作ります。`Region` を `rows`、`Product` を `columns`、`Amount` を 2 件の `values` に割り当てます。1 つの入力値フィールドへ 2 種類の集計を指定できますが、入力見出しは役割として 1 回だけ割り当てます。

#### `formulon_create_pivot`

```json
{
  "sessionId": "sales-report",
  "sourceRange": "Data!A1:C6",
  "target": "Report!A1",
  "name": "SalesByProduct",
  "rows": ["Region"],
  "columns": ["Product"],
  "pages": [],
  "values": [
    { "field": "Amount", "aggregation": "sum", "name": "Revenue", "numberFormat": "#,##0" },
    { "field": "Amount", "aggregation": "average", "name": "Average amount", "numberFormat": "#,##0.00" }
  ],
  "layout": "tabular",
  "grandTotals": { "rows": true, "columns": true },
  "sourceLimit": 50
}
```

結果には `source`（`sheet`、`sheetName`、`ref`、`headers`、見出しを除くデータ行数の `rows`）、解決済みの `target`、数値の `cacheId`、数値の `pivotIndex`、`spill`、`layout`、`status` が含まれます。

`layout` は、描画領域を 0 始まりの `firstRow`、`firstCol`、`lastRow`、`lastCol` で示す `rect` と、レポートのセルを持つ `cells` からなります。

このデータでは `spill.blocked` は `false`、入力の `rows` は `5` で、レポートの `layout.cells` には East、West、South、North の行が入ります。Revenue はそれぞれ 30、5、7、12 で、行の総計は 54 です。平均値のフィールドは別に集計され、指定した `#,##0.00` 形式を使います。

保存前に入力を読み取ります。エンジンはレポートを `target` からのセルにも書き込むので、`Report!A1` からの範囲を `formulon_get_range` で読むと `layout.cells` と同じ値が得られます。

#### `formulon_get_range`

```json
{
  "sessionId": "sales-report",
  "range": "Data!A1:C7",
  "includeFormulas": true,
  "recalc": false,
  "maxCells": 100
}
```

返された `layout.rect`、`layout.cells`、`pivotIndex` を使い、固定のレポート幅を仮定しません。描画されたセルはピボットテーブルのもので、キャッシュの内容を表示します。ソース範囲の編集が反映されるのはキャッシュを更新したあとで、たとえば `formulon_workbook_call` に `{ "target": { "kind": "PivotCache", "pivotCache": <cacheId> }, "method": "refresh", "args": [] }` を渡します。再計算だけでは変わりません。編集はレポート領域ではなくソース範囲に書き込みます。

## 列の設定とスタイルのトグル {#totals-and-toggles}

`columns` は、手書きの数式の代わりに各列の合計セルと計算列の数式を設定します。`i` 番目の要素が `i` 番目の列に対応します。配列はテーブルの列数より短くてもよく、`{}` を渡した列は変わりません。省略したキーは設定のまま変わらず、`null` は設定を消します。更新では、`columns` はトグルと `range` の後に適用されます。

- `totalsRowFunction` は `sum`、`min`、`max`、`average`、`count`、`countNumbers`、`stdDev`、`var`、`custom` のいずれかで、なしは `null` です。Excel は列に対する `SUBTOTAL` を書き込みます。結果に含まれるテーブルの列も同じ名前を使います。
- `totalsRowLabel` はラベルの文字列、`totalsRowFormula` は `custom` 関数の数式です。`custom` には数式が必要です。
- `calculatedFormula` は、先頭のデータ行に入力する形の数式です（`=[@Qty]*10`）。列の現在の数式と異なる数式を指定すると、定数も含めてすべてのデータセルに入ります。同じ数式なら何も変わらず、`null` は計算列の指定を外してセルをそのまま残します。

合計行の設定は、合計行がオフの間も保存され、表示されている間はそのセルに書き込まれます。そのため `totalsRow: true` より前に指定しても、同じ呼び出しで指定してもかまいません。テーブルが初めて合計行を表示するときは、Excel と同じ既定値が入ります。先頭の列にはワークブックの言語のラベル、最後の列には、データセルがすべて数値なら `sum`、そうでなければ `count` です。同じ呼び出しで列の設定を指定すると、その列だけ既定値の代わりに使われます。

#### `formulon_table_operation`

```json
{
  "sessionId": "sales-report",
  "operation": "update",
  "index": 0,
  "columns": [
    { "totalsRowLabel": "Total" },
    {},
    { "totalsRowFunction": "sum" }
  ],
  "showRowStripes": true,
  "showFirstColumn": true
}
```

先頭の列のラベルを付け直し、最後の列の `sum` はそのまま残ります。トグルはテーブルの TableStyle に作用し、先頭列・最終列の強調と、行・列の縞模様を切り替えます。

## プレビュー・保存・終了

自動計算では、プレビューや保存が読む時点で合計行の数式は最新です。手動計算では `formulon_table_operation` は合計行の数式を計算待ちのまま残すため、描画や保存の前に再計算します。

#### `formulon_recalc_session`

```json
{
  "sessionId": "sales-report"
}
```

元の売上一覧を明示的な範囲でプレビューし、PNG を書き出します。

#### `formulon_preview_range`

```json
{
  "sessionId": "sales-report",
  "range": "Data!A1:C6",
  "scale": 1,
  "showGridLines": false,
  "showPageBreaks": true,
  "recalc": false,
  "outputPath": "/tmp/sales-report.png"
}
```

最初の MCP コンテンツは PNG 画像で、次がプレビューメタデータです。このプレビューは入力一覧を表示します。`Report` シートの範囲をプレビューすると、ピボットテーブルが描画したセルが表示されます。

作成したテーブルとピボットテーブルのメタデータは XLSX へ保存します。

#### `formulon_save_session`

```json
{
  "sessionId": "sales-report",
  "outputPath": "/tmp/sales-report.xlsx"
}
```

配布前に `format`、`bytes`、省略可能な `losses` を確認します。`.xlsb` で保存すると、セッションで作ったピボットテーブルをキャッシュとともに書き出すので、読み直してもピボットテーブルはそのまま残ります。バイナリ形式のライターが表せないピボットテーブルは省き、`losses.deferredFeatures` に（ピボットテーブル 1 つにつき 1 として）数えます。情報を失った保存では、メモリ上のワークブックが成果物に完全には表現されないため、セッションは変更あり（dirty）のままです。保存結果を確認してから終了します。

#### `formulon_close_workbook`

```json
{
  "sessionId": "sales-report"
}
```

ネイティブテーブルとピボットテーブルは XLSX に保存し、完成した成果物として扱う前に保存時の損失情報を確認してください。
