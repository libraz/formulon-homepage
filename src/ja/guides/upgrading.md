---
description: 1.0 より前の Formulon が破壊的な変更をどう扱うかと、JavaScript、Python、C、CLI のコードを 0.19 リリースへ移行するときに直す点をまとめます。
---

# アップグレード

## バージョン方針

Formulon は 1.0 より前の段階です。マイナーリリースでは API が非互換に変わることがあり、パッチリリースでは変わりません。破壊的な変更を含むマイナーリリースには、リポジトリーの `docs/releases/upgrading-<major>.<minor>.md` にアップグレードガイドが付きます。パッチリリースにはありません。ガイドの一覧は [リリースノートの目次](https://github.com/libraz/formulon/blob/main/docs/releases/README.md) にあり、破壊的な変更は [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) で BREAKING と示されます。正確なバージョンを指定してインストールし、移行の前に、今のバージョンから新しいバージョンまでのガイドを読んでください。

## 0.19 への移行

0.19 では、C ABI、2 つの JavaScript パッケージ、Python パッケージが、同じ名前、同じレコード、同じエラーモデルを持つ 1 つのインターフェースになりました。0.18 向けに書いたプログラムはほぼすべて修正が必要で、その大半は名前の変更です。[アップグレードガイド](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#overview) はすべての変更を変更前後のコード付きで説明しています。この節では、利用者が対応しなければならない点を、まず全サーフェスに共通する変更、次に各サーフェス固有の変更の順に挙げます。すべての項目は、公開済みの 0.18.0 パッケージに対して確認しています。新しい形の背景にある規則は [API の規約](/ja/guides/api-conventions) にあります。

1. 新しいバージョンを指定してインストールします。C から使う場合は再コンパイルも必要です。
2. TypeScript ではコンパイラーを実行します。キーや型の名前の変更は、ほとんどがコンパイルエラーになります。
3. 型のない JavaScript と Python では、ガイドの [名前の対応表](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#name-migration) にある以前の名前をコード内で検索します。実行時にだけ失敗する変更もあります。未知のキーは `TypeError` になり、旧名のキーワード引数を渡した呼び出しも `TypeError` です。
4. テストを実行します。

ガイドには [バインディングごとの手順](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#steps-by-binding) もあります。

### 名前

C、JavaScript、Python のすべての公開関数、型、フィールドが 1 つの命名規則に従い、以前の名前は別名を残さずに削除されました。`Col` が残るのは `firstCol` のような座標の名前だけで（`PivotAxis.Col` は `PivotAxis.Column`。`PivotCellKind.ColumnLabel` や `PivotShowValuesAs.PercentOfColumn` も同様です）、単位のあるフィールドは名前に単位を含みます（`zoomScale` は `zoomPct`、余白の `left` は `leftIn`、フォントの `size` は `sizePt`）。呼び出しの形が変わらない改名はここでは繰り返しません。[名前の対応表](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#name-migration) で調べてください。

### シートハンドル

シート単位の呼び出しはワークブックから `Sheet` ハンドルに移り、シートの引数はなくなりました。

```diff
- wb.setNumber(sheet, row, col, 42)
+ wb.sheet(sheet).setNumber(row, col, 42)
```

```diff
- wb.set_number(sheet, row, col, 42.0)
+ wb[sheet].set_number(row, col, 42.0)  # or wb.sheet(sheet)
```

ワークブック全体を対象にする呼び出し（`save`、`recalc`、`addFont`、`setDefinedName`、`setProfileId` など、シートの引数を取らないもの）は `Workbook` に残ります。`wb.sheet(key)` はインデックス、名前、`Sheet` のどれでも受け取り、同じシートには同じオブジェクトを返します。ハンドルは追加、コピー、移動、名前の変更をしてもそのシートを指し続け、シートを削除すると `StatusCode.NotFound` を投げます。テーブル、ピボット、ピボットキャッシュ、グラフ、画像、図形、スライサーも同じようにハンドルです。親は `add*`、`remove*`、`list*` と検索（`ws.table(name)`、`ws.pivot(ref)`、`ws.chart(id)`）を持ち、`add*` はどれもハンドルを返します。`list*` もハンドルを返すので、`JSON.stringify` の前に `getProperties()` でレコードにしてください。失敗した呼び出しは、状態を返す代わりに `FormulonError`（Python は `FormulonError` かそのサブクラス）を投げます。一覧はガイドの [Sheet handles](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#sheet-handles) にあります。

### メソッドの形

位置引数の並びはレコードになり、動詞が操作を表します。`set<X>(record)` はレコードを置き換え、`set<X>(null)` は削除します。`update<X>(patch)` はパッチに書いたキーだけを変え、`reset<X>` は既定値に戻します。そのため、`setIterative(enabled, maxIterations, maxChange)` は `updateIterative(patch)`、`clearPinnedNow()` は `setPinnedNow(null)`、`removeAutoFilter()` は `setAutoFilter(null)`、`clearRowHeight` は `resetRowHeight` になりました。パッチや入力レコードの未知のキーは、どの深さでも `TypeError` になります。`null` を受け付けるのは消去できるキーだけです。

ハイパーリンクは覆う範囲をレコードに持ちます。`HyperlinkInput.range` が必須の `setHyperlink(link)` が `addHyperlink` と `addHyperlinkRange` に代わりました。範囲がちょうど一致するリンクはその場で置き換え、それ以外は追加します。`removeHyperlink(range)` は範囲と交わるリンクをすべて削除し、`setHyperlink(cell, null)` はなくなりました。設定すると範囲に Excel の「ハイパーリンク」セルスタイルが付き、削除すると既定の書式に戻ります。

行と列の範囲は、挿入と削除も含めて両端を含む `(first, last)` の組です。

```diff
- ws.insertRows(3, 2)  // two rows at index 3
+ ws.insertRows(3, 4)  // rows 3 to 4, inclusive
```

キーを持つオブジェクトはそのキーで指定します。`addCfRule` はルールの `CfRuleId` を返し、入力規則とスパークライングループには ID があり、保護範囲は名前で探します。位置のある一覧では、位置での指定も使えます。描画オブジェクトの配置は入れ子の `anchor` 1 つにまとまり、どの種類の描画オブジェクトでも `drawing.update({ name, description, hidden, anchor })` が `rename` と `setAnchor` の代わりになります。テーブルの列の集計と計算列の数式は `table.update({ columns })`（Python は `update(columns=[TableColumnPatch(...)])`）で設定し、`setColumnTotals` と `TableColumnTotalsInput` はなくなりました。`i` 番目の要素が `i` 番目の列を変更します。キャッシュのインデックスに結び付けるピボットのアイテムは `pivot.addFieldItem(field, { cacheIndex }, { visible: false })` で、ピボットキャッシュのワークシートソースは `{ range, sheet, name }` です。削除するには `null` を渡します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ range: 'A1:C10', sheet: 'Sheet1' })
  console.log(JSON.stringify(cache.getWorksheetSource().range.rect)) // {"firstRow":0,"firstCol":0,"lastRow":9,"lastCol":2}
  cache.setWorksheetSource(null) // clears the source
  console.log(cache.getWorksheetSource()) // null
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import PivotWorksheetSourceInput, Workbook

with Workbook.create_default() as wb:
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:C10", sheet="Sheet1"))
    print(cache.get_worksheet_source().range.rect)  # CellRect(first_row=0, first_col=0, last_row=9, last_col=2)
    cache.set_worksheet_source(None)  # clears the source
    print(cache.get_worksheet_source())  # None
```

:::

以前の呼び出しとの対応は、ガイドの [Method shape changes](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#method-shape-changes) にあります。

### 列挙型

「なし」を表していたメンバーは削除され、そのフィールドは `null`（Python は `None`）を返します。凡例のないグラフは `ChartLegendPosition.None` ではなく `legend: null` です。`ChartTitleKind.None` と `ChartAxisCrosses.Absent` も同じく削除されました。こうしたメンバーを削除すると、同じ列挙型の残りのメンバーの番号も変わります（`ChartLegendPosition`、`ChartAxisCrosses`）。保存した番号は、列挙型を通して読み直してください。いくつかの列挙型は、ファイル形式の既定値が 0 になるように番号が振り直され、機能ごとに別だった表は 1 つにまとまりました。`AnchorKind` と `AnchorEditAs` は `Default` から、`PivotSortOrder` は `Manual` から始まり、`ComparisonOperator` は条件付き書式、入力規則、AutoFilter で共通です。`ChartBlanksAs` と `SparklineEmptyCells` は `BlanksAs` に、`PivotDateGrouping` は `PivotDatePeriod` になりました。`PivotDatePeriod` のメンバーは、秒から年までのビットフラグです。`PivotFilterType` は `PivotFilterKind` になりました。`WorkbookFormat` に `Unknown` はなくなり、`Xlsx` と `Xlsb` は 0 と 1 です。`ChartPlotType.Chartex` は `Extended` です。メンバー名ではなく番号を保存しているコードは意味が変わるので、メンバーと比較してください。閉じた集合を表していた文字列（`TableTotalsRowFunction`、`TableStyleElementType`、`ChartTickLabelPosition`、`ChartDomain`、カスタムアイコンの `iconSet`）は数値になり、文字列を渡すと `TypeError` です。`ChartInsertKind` は削除されました。

```diff
- ws.addChart({ kind: ChartInsertKind.Column, source: 'A1:B5' })
+ ws.addChart({ type: ChartPlotType.Bar, barDirection: ChartBarDirection.Column, range: 'A1:B5' })
```

`StatusCode.SheetIndexOutOfRange` と `InvalidSheetName` は 10 と 11 に移り、`IndexOutOfRange`（13）が新設され、`SheetCountLimitExceeded` は廃止されました（シート数の上限を超えると `SecurityResourceLimit` になります）。どの呼び出しも返さなかったコードは削除され、`ThreadedCommentInvalid` は廃止されました。`kIoFileTooLarge` と記されていたステータス 5002 も廃止です。予算を超える入力、大きすぎるアーカイブのエントリ、多すぎるアーカイブのパーツなど、Excel の制限ではないエンジン独自の上限はすべて `SecurityResourceLimit`（6005。Python は `SecurityError`）になり、`IoZipBomb` のままなのは圧縮率の検査だけです。新しい番号はガイドの [Enums](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#enums) にあります。

### 結果のフィールド

値がないことは、どの読み取りでも `null`（Python は `None`）で表します。以前は `-1`、空文字列、または `has...` フラグと組の値でした。`field.axis === -1` のような判定は、今は常に偽になり、エラーにもなりません。

```diff
- if (field.axis === -1) placeOnRows(field)
+ if (field.axis === null) placeOnRows(field)
```

矩形を 1 つ持つフィールドは `range`、複数持つフィールドは `ranges` で（`rect` と `ref` は廃止）、1 つのセルは `cell` や `topLeft` のようなフィールドの `CellAddress` です。定義名の `localSheetId` は `scope` になりました。塗りつぶしの `fg`、`bg`、`fgArgb`、`bgArgb` は `foreground` と `background` になり、色は罫線の各辺も含めて、`ColorSpec` に代わる 1 つの `Color` レコード（`kind`、`argb`、`theme`、`tint`、`indexed`）です。グラフと図形の塗りと線の色は `DrawingColor` で、このレコードを `base` に持ち、DrawingML の `transforms` と、Excel が描く色 `resolved` を加えたものです（[グラフ](/ja/workbook/charts#paint)）。変わったフィールドはガイドの [Result fields](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#result-fields) にあります。

### A1 アドレスとブロックアクセス

セルの引数を取るメソッドは `(row, col)` と A1 形式の文字列のどちらも受け取り、矩形を取るメソッドは `CellRect` のほかに `'A1:B2'` も受け取ります。行や列の範囲には `'2:5'` や `'B:D'` も使えます。シート名の付いた文字列や、1 つのセルを取る場所に渡した範囲は `InvalidArgument` です。`Sheet.get` と `Sheet.set` は削除され、Python では `ws["A1"]` と `ws[row, col]` でネイティブな値を読み書きします。`getValues(range)` と `setValues(a1, values)` はブロックを 1 回の呼び出しで読み書きし、件数とインデックスの組だった取得は 1 つの `list*` 呼び出しに置き換わりました。読み取りはネイティブな値を返し（タグ付きの `Value` は `getTypedValue`）、`setValue` や `ws[...] =` で書いた `=` で始まる文字列は数式になります。利用者から受け取った文字列は `setText` で書いてください。詳しくはガイドの [A1 addresses and block access](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#a1-addresses-and-block-access) にあります。

### 全サーフェス共通の変更 {#changes-on-every-surface}

ここは JavaScript、Python、C のすべてに当てはまります。名前は JavaScript のものを使い、Python と C の名前は[命名規則](/ja/guides/api-conventions)に従います。

#### エラーにならずに変わった動作

0.18 で動いていたコードは、そのまま動き続けますが、結果が変わります。

- シートの保護フラグは `allow*` になり、置き換えた 0.18 のフィールドと意味が逆です。0.18 の `formatCells: 1` は書式設定を保護しましたが、今は `allowFormatCells: false` が保護します。引き継ぐ値はすべて反転してください。`enabled` フィールドはなくなり、保護を解除するには `setSheetProtection(null)` を呼びます。
- `Sheet.move(insertBefore)`（Python は `move`、C は `fm_workbook_move_sheet(wb, from_index, insert_before)`）が `moveSheet(from, to)` に代わります。引数は、現在の並びで数えた、その手前に挿入するシートの位置で、末尾にするには `null` を渡します。3 枚のシートで 0.18 の `moveSheet(0, 2)` は先頭のシートを最後に移しましたが、`move(2)` は真ん中に移します。下の例を参照してください。
- ファイルに `displayEmptyCellsAs` のないスパークライングループは、Excel と同じようにゼロとして読み取ります。0.18 は空白として読み取っていました。
- 行、列、セルの挿入で、値、数式、ノート、塗りつぶし、罫線、結合がシートの外へ押し出される場合は、`PreconditionFailed` で失敗し、何も変更しません。0.18 は、はみ出したものを捨てていました。
- ファイルを開くと、条件付き書式のルールを Excel と同じ方法で統合するので、`listCfRules()` はファイルに記載されたルールより少ない数を返すことがあります。評価結果は同じです。0.18 はすべてのルールを保持していました。
- 使用中の ID を指定して追加した条件付き書式のルールには、新しい ID が振られます。0.18 は重複した ID のまま残していました。
- 独自の書式を持たないセルへの `setBlank` はセルを削除するので、一覧にも件数にも現れなくなります。0.18 は空白のセルを残していました。
- テーブルの見出しセルにテキストを書くと、Excel と同じように列名が変わります。0.18 は列名を変えませんでした。
- 構造化参照は、Excel の数式バーが表示する形で読み戻されます。`=Tbl[[#This Row],[a]]` は `=Tbl[@a]` と読み戻されます。
- `removeTableStyle` は、そのスタイルを使っていたテーブルとピボットテーブルをすべて、それぞれの種類の既定のスタイルに移します。0.18 は、削除したスタイルの名前をそのまま残していました。
- 新しいワークブックの最初のシートが選択されたタブになります（`getView().tabSelected` が `true`）。0.18 では `false` でした。
- Mac プロファイルでは、列の寸法が Mac 版 Excel に従います。`getWidthModel`、`convertColumnCharsToPt`、`getCellRectPt`、`CELL("width")`、描画のアンカーは Mac の幅モデルとプロファイルの Normal フォントを使います。0.18 は、どのプロファイルでも Windows のモデルを使っていました。
- 読み戻した数式のテキストは、Excel が `=` を表示する場所では先頭に `=` が付きます（`getFormulaR1C1`、条件付き書式と入力規則の数式、集計行と計算アイテムの数式、`getLambdaText`）。入力は `=` があってもなくても受け付けます。
- `LEN`、`MID`、`FIND`、`SEARCH`、`REPLACE` は、絵文字のような基本多言語面の外の文字を、プロファイルではなくワークブックの[互換性バージョン](/ja/workbook/calculation-settings#compatibility-version)に従って数えます。新しいワークブックと、バージョン 2 を持つファイルでは 1 文字です。バージョンを持たないファイルと、バージョン 1 を持つファイルでは 2 文字です。以前は Windows のプロファイル（既定の `win-365-en_US` を含む）ではどこでも 2 文字、Mac のプロファイルではどこでも 1 文字と数えていました。
- 保存時に、セル書式のインデックスを Excel と同じ規則で振り直します。同じ書式は 1 つにまとめ、使われていない書式は除くので、保存して開き直したワークブックでは、同じセルの `getCellXfIndex` が以前と違う値を返すことがあります。インデックスが指す書式そのものは変わりません（[保存されるファイルのセル書式](/ja/workbook/file-formats#cell-formats-in-a-saved-file)）。
- 入力規則の `allowBlank`、`showInputMessage`、`showErrorMessage` の既定は `true` になり、新しいテーブルとピボットはワークブックのテーブルスタイルの既定値を使います。
- `table.update({ totalsRow: true })` は最後のデータ行を上書きせず、テーブルを 1 行広げます。集計行をオンにすると、一度も表示していないテーブルには Excel と同じ既定値が入ります。`table.update({ headerRow: false })` は、以前はフラグを切り替えるだけでしたが、見出しのセルを削除し、範囲を縮めるようになりました。[見出し行をオフ・オンにする](/ja/tasks/tables#header-row)を参照してください。
- ピボットの編集、`cache.refresh()`、`pivot.project()` でレポートが使用中のセルやシートの端を越えて広がる場合、変更は適用され、レポートはブロックされます。起点のセルは `#SPILL!` を表示します。以前は失敗するか、上書きしていました。ピボットの軸に置いたフィールドはその時点で項目を並べ、並んでいる項目に `addFieldItem` を呼ぶと `AlreadyExists` を投げます（[レポートがブロックされたとき](/ja/workbook/pivots#blocked-report)）。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
wb.addSheet('B')
wb.addSheet('C')
// 0.18: wb.moveSheet(0, 2) moved Sheet1 to the end.
wb.sheet('Sheet1').move(null)
console.log(wb.listSheets().map((s) => s.name).join(',')) // B,C,Sheet1

const ws = wb.sheet('B')
// 0.18: { formatCells: 0, ... } allowed formatting.
ws.setSheetProtection({ allowFormatCells: true })
console.log(ws.getSheetProtection().allowFormatCells) // true
```

```python run [Python]
from formulon import SheetProtectionInput, Workbook

with Workbook.create_default() as wb:
    wb.add_sheet("B")
    wb.add_sheet("C")
    # 0.18: wb.move_sheet(0, 2) moved Sheet1 to the end.
    wb["Sheet1"].move(None)
    print(",".join(s.name for s in wb.list_sheets()))  # B,C,Sheet1

    ws = wb["B"]
    # 0.18: SheetProtection(format_cells=False, ...) allowed formatting.
    ws.set_sheet_protection(SheetProtectionInput(allow_format_cells=True))
    print(ws.get_sheet_protection().allow_format_cells)  # True
```

:::

#### 拒否されるようになった呼び出し

次の呼び出しは 0.18 では成功していましたが、今はワークブックを変更せずに例外を投げます。

- 結合と重なる範囲への `addMerge`（`AlreadyExists`）、またはテーブル、ピボット、配列数式、データテーブルと重なる範囲への `addMerge`（`PreconditionFailed`）。
- タイトルが `''` の `addChart`。
- 別のテーブルやピボットテーブルに重なる範囲への `addTable`（`PreconditionFailed`）。
- `A1` のようにセル番地として読める名前を指定した `addTable`、および `table` / `pivot` フラグがその種類を除外しているユーザー定義スタイルを指定した `addTable` やスタイルの更新（`InvalidArgument`）。
- 既定の列幅が 255 を超える、既定の行の高さが 409.6 pt を超える、または基準の列幅が小数か 255 を超える `updateFormatDefaults`（`InvalidArgument`）。
- 名前が空か UTF-16 の 255 単位を超える、または矩形が 8,191 個を超える `addProtectedRange` / `updateProtectedRange`（`InvalidArgument`）。
- ソースや日付の範囲が、和集合のように 1 つの参照でも定義名でもない `addSparklineGroup` / `updateSparklineGroup`（`InvalidArgument`）。
- Excel の上限を超える値を渡したセッター。409 pt を超える行の高さ、255 文字を超える列幅、32,767 文字を超えるセルの文字列などです（`InvalidArgument`）。
- 名前を持つコレクションに追加、変更、コピーした名前が、Excel の文字列比較で既存の名前と等しい場合。この比較は大文字と小文字、全角と半角、ひらがなとカタカナを区別しないので、`Budget` と `BUDGET` も、`データ` と `ﾃﾞｰﾀ` も衝突します（`AlreadyExists`）。名前なしの `addSheet()` は `Sheet2`、`Tabelle2` のように未使用の最小の番号を使います。
- バイナリのレコードが保持できない保護された範囲やスパークラインのソースを含む、または最小値か最大値が数式のデータバーを含む `.xlsb` の保存は、新しい `IoFeatureNotWritable` で失敗し、何も書き出しません。

逆に、`addTable` は空白や重複した見出しに `Column1`、`Column2` のような名前を付けます。0.18 は拒否していました。`setRangeXfIndex` は 134,217,728 セルまでの矩形を受け付けます。0.18 は 1,048,576 を超えると `PreconditionFailed` で失敗していました。それを超える矩形で、行全体でも列全体でもないものは `SecurityResourceLimit` です。

#### ステータスコード

- 使用済みの名前や ID は `AlreadyExists`、ワークブックの状態による拒否は `PreconditionFailed`、未知のオブジェクト ID は `NotFound` です。負の位置や末尾を越える位置は `IndexOutOfRange`（シートの位置は `SheetIndexOutOfRange`）です。
- 解析できない数式は、パーサーのステータス（1000 から 1014）と位置を示す `parseError` で失敗します。
- 条件付き書式のルール、色フィルター、並べ替え条件、ユーザー定義のテーブルスタイル要素の `dxfIndex` が差分書式テーブルを越えると `IndexOutOfRange` です。0.18 はテーブルスタイル要素に `InvalidArgument` を返し、AutoFilter のセッターはインデックスをそのまま受け付けて、存在しない id を書き込んでいました。
- Excel の 1 列に収まる数を超える点を持つグラフ系列は `InvalidArgument` です。0.18 は `SecurityResourceLimit` を返していました。
- 次のエンジンの上限は、`part=<name> requested=<n> limit=<n>` というコンテキスト付きの `SecurityResourceLimit`（6005。Python は `SecurityError`）を返します。2^24 ページを超えるページグリッド（0.18 はステータス 9005 で、今は廃止）、セル数の上限を超えるピボットテーブルの結果（0.18 は `FunctionOverflow`）、シート数の上限を超えるワークブック（0.18 はステータス 5053 で、今は廃止）、4,194,304 セルを超える `getValues` と `getTypedValues` と 8 を超えるスレッド数（0.18 は `InvalidArgument`）、サイズの上限を超える印刷設定の生の XML 断片（0.18 は `PreconditionFailed`）、リーダーのパーツ数やサイズの上限を超える図形の編集（0.18 は `InvalidArgument`）、65,536 要素を超える `.xlsb` の配列定数（0.18 は破損ファイルのステータス）、32 MiB を超える画像、65,536 個を超えるスパークラインを持つグループ、1 回の呼び出しで 16,384 を超える範囲、塗りつぶしにある 1,024 を超えるグラデーション分岐点です。`part` の一覧は [エンジンの上限](/ja/compatibility/errors#engine-ceilings) にあります。1 つの軸に 1,026 個を超える手動改ページを置くと、Excel の上限なので `InvalidArgument` です。0.18 は `PreconditionFailed` を返していました。

#### 関数の結果

- 1 つのキー列に対して `total_depth` が 2 以上の `GROUPBY` と `PIVOTBY` は、Excel と同じく `#VALUE!` を返します。0.18 は結果を返していました。
- `SUM((Sheet1:Sheet2!A1,B1))` のように 3-D 参照を含む和集合は `#NAME?` を返します。0.18 は数値を返していました。

### JavaScript と TypeScript

#### エラーにならずに変わった動作

- `wb.activeSheet()` はインデックスではなく `Sheet` を返し、`wb.sheetCount` はプロパティーです。`wb.sheetCount()` と `activeSheet()` への算術演算は、型のない JavaScript ではコンパイル時ではなく実行時に失敗します。
- `ThreadedComment.created` は ISO 文字列ではなく `CivilTime` レコード（または `null`）を読み取り、`ThreadedCommentInput.created` は `Date` か `CivilTime` を受け取って UTC として扱います。

#### 削除と名前の変更

- `createFormulon()` は、どちらのパッケージでも `Formulon` オブジェクトで解決されます。`Workbook.loadBytes(bytes)` は `Workbook.load(bytes)`、`saveAs(format)` は `save(format)`、`excelProfileId()` / `setExcelProfileId()` は `getProfileId()` / `setProfileId()` になりました。
- 型宣言には TypeScript 5.7 以降が必要です。
- 旧名では代わりのないまま削除されたもの: `CfColor`、`*Argb` の色キー、`fillRgb` / `lineRgb`（色は 1 つの `Color` レコードになりました）、列挙型 `FilterOperator`、`ChartBlanksAs`、`SparklineEmptyCells`、`PivotFilterValueKind`、`evaluateCfRange` の `todaySerial` 引数（`{ today }` を渡します）、`EvalArrayResult`、`DrawingObject.mediaPath`。`DatePeriod`（条件付き書式の日付の期間。ピボットテーブルの `PivotDatePeriod` とは別です）、`BlanksAs`、`ComparisonOperator` は、それぞれ機能ごとの複数の列挙型に代わるもので、番号が振り直されています。

#### 形が変わったレコード

- グラフ系列は `seriesId` で識別し、ピボットのフィルターは `value` / `valueHigh` を持ち、AutoFilter のカスタムフィルターは `conditions` を列挙し、`CfMatch` は `kind` で区別するユニオン型です。
- テーマのスクリプトフォントは `major` の代わりに `scheme` を取り、テーブルとピボットのスタイルは `getStyleOptions()` / `updateStyleOptions(patch)` で読み書きします。

### Python

[全サーフェス共通の変更](#changes-on-every-surface)はすべて当てはまります。名前は snake_case です。

#### エラーにならずに変わった動作

- `NOW()`、`TODAY()`、固定されていないすべての時計の読み取りはローカル時刻を使います。0.18 は UTC を読んでいたので、オフセットを補正していたプログラムでは、補正が二重にかかります。
- ふりがなの区間とメンションの位置はコードポイントで数えます。0.18 は UTF-16 単位で数えていたので、絵文字より後ろの位置が動きます。
- `wb.active_sheet()` はインデックスではなく `Sheet` を返し、`sheet_count()` は `len(wb)` に代わります。

#### 削除と名前の変更

- Python 3.10 以降が必要です（0.18 は 3.9 で動きました）。
- `Value.to_python()` は削除されました（読み取りはネイティブな値を返します）。`ColorScale`、`DataBar`、`IconSet` は削除されました。ルールの書き込みには `CfColorScaleInput`、`CfDataBarInput`、`CfIconSetInput` を使い、読み出しでは `CfColorScale`、`CfDataBar`、`CfIconSet` が返ります。
- セルは位置で指定します。`(row, col)` か 1 つの A1 文字列で、`row=` や `col=` のキーワード引数は `TypeError` になります。
- 失敗は、ステータスの範囲ごとに 1 つの `FormulonError` のサブクラスを送出します。`FormulaSyntaxError` は `FormulonError` かつ `ValueError` で、`InvalidArgumentError` ではありません。`parse_reference` は `None` を返す代わりに例外を送出します。

#### 形が変わったレコード

- タプルだった結果は frozen dataclass になったので、タプルのアンパックは失敗します。`get_sheet_selection`、`get_print_titles`、テーブルスタイルの既定値、ピボットの総計などです。
- 多くのメソッドで、省略できる引数はキーワード専用になりました。`Chart.update_legend`、`Pivot.add_field_item`、`Table.update`、`Workbook.update_iterative` などです。部分更新は既定値が `UNCHANGED` のキーワード専用引数を取り、消去できるキーには `None` を渡すと消去されます。レコードを取るメソッドは dataclass（`HyperlinkInput`、`TableInput`、`SheetSelection`）を取ります。

```diff
- wb.set_iterative(True, 100, 0.001)
+ wb.update_iterative(enabled=True, max_iterations=100, max_change=0.001)
```

メソッドごとの一覧はガイドの [キーワード専用引数の表](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#keyword-only-arguments-python) にあります。

### C {#c-abi}

C から使う場合は再コンパイルが必要です。すべてのレコードは `uint32_t struct_size` で始まり、`FM_STRUCT_INIT(T)`（C++ は `fm_struct_init<T>()`）で設定します。シートを扱う関数はすべて `size_t sheet_index` を取り、件数を返す関数は出力引数に書き込み、入力レコードは `const` ポインターで渡し、省略できる値の読み取りは `out_present` で有無を返します。レコードは役割で名前が決まり、`_spec_t` は入力、`_info_t` は出力、`_t` はその両方、`_patch_t` は部分更新で、そのフィールドは `fm_patch_op_t` を持ちます。機能ごとの範囲レコードは `fm_cell_rect_t` 1 つに置き換わり、列挙型の定数は型の名前で始まり、ポインターを返す関数は、それがいつまで有効かを明記しています。

```diff
- fm_workbook_insert_rows(wb, sheet, row, count);
+ fm_sheet_insert_rows(wb, sheet_index, first, last);
```

#### 名前が同じままの動作変更

- `fm_sheet_get_comment_at(wb, sheet_index, index, out)` は位置にあるノートを読みます。0.18 では行と列を取っていました。セルから探す関数は `fm_sheet_get_comment` です。
- `fm_workbook_load(bytes, len, spec, out)` は、出力引数の前に `const fm_load_options_spec_t*` を取ります。既定値で読み込むには `NULL` を渡します。
- `fm_workbook_set_defined_name` は `fm_defined_name_t` レコードを取り、空の数式は削除ではなく `FM_STATUS_INVALID_ARGUMENT` です。
- `fm_workbook_add_sheet` は `insert_before` の位置を取り、新しいインデックスを返します。`fm_workbook_move_sheet` の第 2 引数は、最終的なインデックスではなく `insert_before` です。
- `fm_sheet_set_row_outline` は `first`、`last` の範囲と `uint32_t level` を取り、`fm_sheet_set_column_outline` は `uint32_t level` を取ります。7 を超えるレベルは `FM_STATUS_INVALID_ARGUMENT` です。
- `fm_sheet_set_range_xf_index` と `fm_sheet_remap_range_xfs` は、0.18 が `FM_STATUS_PRECONDITION_FAILED` を返していた場合に `FM_STATUS_SECURITY_RESOURCE_LIMIT` を返します。`fm_sheet_get_cell_count` と `fm_sheet_get_cell_at` は、空白セルを自身の書式がある間だけ数えて列挙し、書式だけを持つ座標は数式が `NULL` の空白値として返します。
- 結果レコードで値がない文字列は、`""` ではなく `NULL` として読み取られます。

#### 削除と名前の変更

- `fm_workbook_save` は形式を取ります。`fm_workbook_save_as` と `FM_WORKBOOK_FORMAT_UNKNOWN` は削除されました。
- `fm_workbook_evaluate_formula` は削除されました。`fm_sheet_evaluate_formula_array` はスカラーを 1 × 1 の配列として返します。
- `fm_sheet_set_zoom` は `fm_sheet_update_view` になり、10 から 400 の範囲外のズームは丸められずに `FM_STATUS_INVALID_ARGUMENT` です。
- `fm_sheet_get_image` は `fm_sheet_get_picture` になり、画像がない場合は `FM_STATUS_OK` と `*out_present = 0` で報告します。
- `fm_formula_localize` / `fm_formula_canonicalize` は `fm_localize_formula` / `fm_canonicalize_formula` になり、`fm_reference_notation_spec_t` を受け取ります。
- `fm_sheet_add_hyperlink` は `fm_sheet_set_hyperlink(wb, sheet_index, hl)` になり、セルの引数も `NULL` の形もありません。`fm_sheet_remove_hyperlink(wb, sheet_index, range)` は矩形を受け取ります。
- `fm_text_compare` と `fm_collation_classes` は `fm_compare_text` と `fm_get_collation_classes` になり、強さをプロファイル ID の前に取ります。`fm_workbook_pivot_field_set_date_group` は期間のマスクを取る `fm_sheet_set_pivot_field_date_group` に、`fm_sheet_set_chart_display` はパッチを取る `fm_sheet_update_chart_display` になりました。
- `fm_workbook_set_cell_phonetic_runs` は `fm_sheet_set_cell_phonetic_runs` になり、ふりがなの区間の前に `fm_text_offset_unit_t` を取ります。`fm_sheet_add_threaded_comment` も同様です。

#### 形が変わったレコード

- `fm_color_t` が `fm_cf_color_t` と `*_argb` フィールドに代わります。図形のフィールド `fill_rgb` / `line_rgb` は `fill` / `line` です。
- `fm_sheet_get_print_area` は A1 形式のテキストではなく `fm_cell_rect_t` レコードを、`fm_sheet_get_print_titles` は `fm_print_titles_t` を埋めます。
- `fm_sheet_update_protected_range` は範囲を名前で指定してパッチを取ります。`ranges` を `NULL` のままにすると、保存されている範囲が保たれます。

名前の衝突と状態による拒否は `FM_STATUS_ALREADY_EXISTS` と `FM_STATUS_PRECONDITION_FAILED` を返します。関数とレコードごとの変更はガイドの [C ABI changes](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#c-abi-changes) にあります。

### コマンドライン

- 終了ステータスは固定されました。`0` は成功、`1` はエンジンが要求を拒否した場合、`64` は使い方の誤り、`65` は `eval` で解析できない数式、`66` は読めない入力ファイル、`73` と `74` は出力やストリームのエラーです。0.18 は使い方の誤りを除いてすべて `1` で終了していたので、`1` を判定するスクリプトはこれらを見逃します。
- `--formulas`、`--values`、`--sheets`、`--metadata` は削除され、`64` で終了します。`dump` の表示を切り替えるフラグは 1 つの `--view` オプションになりました。

```diff
- formulon dump --values book.xlsx
+ formulon dump --view values book.xlsx
```

- `--json` の出力はすべて `"format": 1` を持つオブジェクトです。`paginate` のキーが変わり、`dump --view metadata` は `definedNames` と `passthroughParts` を camelCase で書き、`recalc --json` は警告を標準エラー出力ではなく標準出力に書きます。
- `formulon --version` は `formulon <version>` を出力し、`-` という名前の入力は標準入力から読み、`-o -` は標準出力へ書きます。`recalc -o` は拡張子 `.xlsx` か `.xlsb`（または `--format`）で形式を選びます。

変わった出力のキーはガイドの [Command line](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#command-line) にあります。

## 追加されたもの

- `Workbook.load(bytes, { profileId })`（Python は `Workbook.load(source, profile_id=...)`、C は `fm_load_options_spec_t.profile_id`）は、数式を再計算待ちにせずにプロファイルを指定してワークブックを読み込みます。CLI はファイルの読み込み時に `--profile` を適用します（[ワークブックの流れ](/ja/workbook/lifecycle)）。
- JavaScript の `Date`、Python の `date`、`datetime`、`time` をセルに書き込めます。General のセルに書き込んだ `Date` は、ローカルの 0 時なら組み込みの短い日付（ID 14。en-US では `m/d/yy`）、それ以外は日付と時刻（ID 22）になります。Python の `date` は 14、`datetime` は 22、`time` は `h:mm:ss`（21）です。
- `Sheet.insertCells(range, shift)` と `deleteCells(range, shift)`（Python は `insert_cells`、`delete_cells`、C は `fm_sheet_insert_cells`、`fm_sheet_delete_cells`）は、`CellShift` で帯のセルを動かします。`Down` と `Right` は挿入、`Up` と `Left` は削除です。行全体や列全体の範囲は `insertRows` や `insertColumns` と同じに動きます。呼び出しに合わない方向や、テーブル、旧式の配列ブロック、データテーブル、ピボットテーブルに食い込む操作は `InvalidArgument` か `PreconditionFailed` になり、ワークブックは変わりません。
- `ws.listCircularReferences()` と `ws.isCellStale(row, col)`（Python は `list_circular_references`、`is_cell_stale`。C は `fm_sheet_get_circular_reference_count` / `_at`、`fm_sheet_is_cell_stale`）は、解決されていない循環のセルを列挙し、手動計算で数式セルの値が古いままかどうかを返します（[再計算](/ja/workbook/calculation-settings#circular-references)）。
- `wb.getCompatibilityVersion()` / `setCompatibilityVersion(version)`（Python は `get_compatibility_version`、`set_compatibility_version`。C は `fm_workbook_get_compatibility_version`、`fm_workbook_set_compatibility_version`）は、Excel の互換性バージョンを読み取り、設定します。値は `.xlsx` と `.xlsb` に保存されます。
- `.xlsb` の保存で、印刷設定、AutoFilter、ノートとスレッドコメント、ユーザー定義のテーブルスタイルをワークブックから書き出します（[XLSB](/ja/workbook/xlsb)）。
- `.xlsb` ファイルのピボットテーブルとそのキャッシュをモデルに読み込むので、参照、編集、更新ができます。`.xlsb` の保存ではモデルから書き出し、エンジンがまだ `.xlsb` に書き出さない機能を持つピボットテーブルはキャッシュとともに書き出さずに報告します（[ピボットテーブル](/ja/workbook/pivots)）。`wb.ooxml.listPassthroughs()` は、モデルが持たないパーツだけを列挙します。
- `getValues(range)` は、空のセルを `Blank` とした密な配列を返し、`setValues(a1, values)` はそれを書き込みます。`hasDirtyCells()`（Python は `has_dirty_cells()`）は、最後の完全な `recalc` のあとに行われた編集を報告します。
- テーブル、ピボット、条件付き書式のルール、入力規則、保護された範囲は、位置かキーで指定できます（`removeTable('Sales')`、`removePivot('Pivot1')`）。
- `Pivot.getSpill()`（Python は `get_spill`、C は `fm_sheet_get_pivot_spill`）は、ピボットのレポートが占める範囲を読みます。ブロックされているときは、レポートに必要な範囲です。`Sheet.getSpill` もレポートの起点で同じものを返します。
- `Spill.anchor`（C は `fm_spill_info_t.anchor`）は、動的配列数式のセル、またはピボットテーブルのレポートの起点のセルです。
- `Spill.cause`（C は `fm_spill_info_t.cause`）は、スピルやピボットのレポートを妨げているものを示します。値は `SpillCause.Occupied`、`Merged`、`BeyondEdge` のどれかで、妨げがなければ `null` です。シートの端を越えてブロックされたスピルやレポートも、範囲をシート内に切り詰めて報告するようになりました。
- 保存した XLSX と XLSB に、`#SPILL!`、`#CALC!`、理由付きの `#VALUE!` を Excel のリッチエラー値として書き出し、読み込むときに読み戻します。そのため、ブロックされたスピルやピボットのレポートは保存後もブロックされたままです（[ファイル形式](/ja/workbook/file-formats)）。
- `Pivot.getPageFieldOrder()` と `setPageFieldOrder(indices)`（Python は `get_page_field_order`、`set_page_field_order`、C は `fm_sheet_get_pivot_page_field_order`、`fm_sheet_set_pivot_page_field_order`）は、ページ軸の順序を読み書きします。Values レベルはここでは `InvalidArgument` です。
- `wb.getLocation()` / `setLocation(location)`（Python は `get_location`、`set_location`。C は `fm_workbook_get_location`、`fm_workbook_set_location`）は、ワークブックの保存場所を `directory` と `fileName` を持つ `WorkbookLocation` で保持します。`CELL("filename")`、別シートに対する `CELL("address")`、`Book.xlsx!Name` という書き方がこの値に従います（[数式の言語](/ja/workbook/language#workbook-location)）。
- `ReferenceNotationOptions` `{ r1c1, baseRow, baseCol }`（Python は `r1c1=`、`base_row=`、`base_col=`。C は `fm_reference_notation_spec_t`）が、`parseReference`、`localizeFormula`、`canonicalizeFormula` に共通のオプションの型です。
- `ws.ooxml.listCellXfIndices(range?)` と `ws.listShowPhoneticCells(range?)`（Python は `list_cell_xf_indices`、`list_show_phonetic_cells`）は、セル XF や「ふりがなの表示」フラグを持つ格納済みのセルを、空白セルも含めて列挙します。C の `fm_sheet_get_cell_xf_indices` と `fm_sheet_get_show_phonetic_cells` は `range` が必須なので、格納済みのセルをすべて列挙するにはグリッド全体を渡します。
- `FormulonOptions.wasm` は、モジュールのバイト列か `WebAssembly.Module` を受け取ります。Worker など、`formulon.wasm` の場所を指定できない環境向けです。
- `convertCivilToSerial` と `convertSerialToCivil`（Python は `convert_civil_to_serial` と `convert_serial_to_civil`）は、暦の日付時刻と Excel のシリアル値を、どちらの日付システムでも相互変換します。
- すべての描画に、名前、説明、非表示フラグ、アンカーを変更する `update(patch)` が加わりました。`Picture`、`Chart`、`Shape` には `setZOrder` と `snapshot` が、`Slicer` には `setZOrder` があります。
- `wb.sheetCount`、`wb.hasSheet(ref)`、`formulon.listProfileIds()`、`wb.listThemeScriptFonts(scheme)`、`ws.getVisibility()` / `setVisibility()`、`ws.updateValidation()` / `updateCfRule()`、`pivot.getField()` / `getDataField()` / `getFilter()`、`cache.getRecordValue()`、`ooxml.setFill()` / `setBorder()` / `setCellXf()` / `setDxf()`、C の `fm_sheet_set_value` が加わりました。
- `getCellRectPt` と `getWidthModel` は、省略可能な `mode` を取ります。既定は `GeometryMode.Display` です。
- JavaScript の `getTypedValue`、`getDate`、`getUsedRange`、`iterRows`、`getTabColor`、`setTabColor`、`enumName`、`ExcelError` クラスと、Python の対応するメンバー。`Workbook` はシートを反復でき、`getMemoryUsage` はネイティブ版と同じく WebAssembly パッケージにもあります。
- `eval -` は標準入力から数式を読み、`eval --in FILE` はワークブックに対して評価し、`dump --range A1:B2` はダンプを範囲で絞り、`--local` はローカライズされた数式テキストを受け付けます。
- dispose し忘れた WASM の `Workbook` は、ネイティブパッケージと同じく、ガベージコレクションで解放されることがあります。[API の規約](/ja/guides/api-conventions#lifetime) を参照してください。
