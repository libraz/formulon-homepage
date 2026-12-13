---
outline: [2, 3]
description: '@libraz/formulon の WASM モジュールのリファレンスです。createFormulon、FormulonError、Value 型、Workbook と Sheet のハンドル、各メソッドを説明します。'
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# WASM API

正式な TypeScript 宣言はパッケージ同梱の `dist/formulon.d.ts` です。このページは主要 API の要約です。同じ API が同じ名前で `@libraz/formulon-native`（[ネイティブ Node](/ja/runtimes/node-native)）にもあります。サーフェス共通の規約は [API の規約](/ja/api/conventions)、個々のシンボルは [シンボル索引](/ja/api/index-symbols) にあります。

::: tip 宣言ファイルを優先する
ページとインストール済みパッケージで内容が食い違う場合、対応バージョンの `dist/formulon.d.ts` を正としてください。
:::

::: info 用語: FormulonError
失敗したエンジン呼び出しが送出するエラーです。`code` は `StatusCode`、`message` は人間向けの説明文、`context` は `key=value` 形式の文字列です。数式が解析できない場合は `parseError` も持ちます。`#DIV/0!` などの Excel のセルエラーは送出されず、読み取りが `ExcelError` の値として返します。
:::

## モジュール {#module}

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(formulon.evaluateFormula('=SUM(1,2,3)')) // 6
console.log(String(formulon.evaluateFormula('=1/0'))) // #DIV/0!
```

`@libraz/formulon` は単一スレッドの実行入口です。通常のメモリを使うため、ブラウザでオリジン間分離なしに読み込めます。`recalcParallel` でワーカーを使う場合は `@libraz/formulon/threads` を読み込んでください。この入口は付属の `@libraz/formulon/formulon_threads.wasm` を使い、ブラウザではオリジン間分離が必要です。どちらの入口も同じ API と宣言ファイルを公開します。

`createFormulon(options?)` は `locateFile(path, prefix)`、`print(msg)`、`printErr(msg)` を受け取り、それ以外のキーは無視します。バンドラが `.wasm` ファイルを別の URL から配信する場合は `locateFile` を指定します。

解決された `Formulon` オブジェクトは凍結されています。次のものを持ちます。

- `Workbook` クラス（静的ファクトリがワークブックを作ります）
- `FormulonError` クラスと `ExcelError` クラス
- すべての enum テーブルと `ErrorDisplayName` テーブル
- ライブラリ関数 `evaluateFormula`、`evaluateTypedFormula`、`getVersion`、`setLogMinLevel`、`setLogSink`、`enumName`、`toNative`、`convertCivilToSerial`、`convertSerialToCivil`、`mergeFunctionMetadata`

ワークブックの状態を読まない関数もここにあり、`Workbook` なしで呼べます（`getFunctionMetadata`、`listFunctionNames`、`localizeFunctionName`、`canonicalizeFunctionName`、`localizeFormula`、`canonicalizeFormula`、`getLocaleFacts`、`listProfileIds`、`compareText`、`getCollationClasses`、`getImageInfo`）。

enum テーブル、`ErrorDisplayName`、`PIVOT_VALUES_FIELD`、`FormulonError`、`ExcelError`、`enumName`、`toNative`、`mergeFunctionMetadata` はパッケージの名前付きエクスポートでもあります。

`createFormulon()` を呼ぶたびに `Workbook` と `Sheet` のクラスが別々に作られるため、`instanceof` が成り立つのは同じ結果の中だけです。別の結果をまたぐ場合は `constructor.name`（エラーなら `e.name === 'FormulonError'`）で比較します。

`formulon.evaluateFormula(formula)` は新規ワークブックの `Sheet1!A1` を基準に読み取り専用で評価し、ネイティブ値を返します。1×1 の結果ならスカラー、それ以外の形なら行の配列です。`formulon.evaluateTypedFormula(formula)` は代わりにタグ付きの `Value` を返し、配列の結果は `ArrayValue` になります。解析できない数式は [`parseError` を持つ `FormulonError`](#parse-errors) を送出します。`setLogMinLevel(level)` と `setLogSink(sink)` はプロセス全体の状態を変更します。既定値の `LogLevel.Off` では何も出力しません。`sink(record: Uint8Array)` は JSON レコードを 1 件ずつ受け取り、その配列は呼び出し中だけ有効です。`null` を渡すと stderr への出力に戻ります。

`formulon.toNative(value)`、`formulon.enumName(table, value)`、`formulon.mergeFunctionMetadata(base, entry, locale)` は、WASM の状態に触れない純粋な JavaScript のヘルパーです。`toNative` は手元にある `Value` を変換します（[値](#value-kinds) を参照）。`enumName` は enum の序数に名前を返します（[enum テーブル](#enums) を参照）。`mergeFunctionMetadata` は [プロファイルと数式テキスト](#profiles-and-formula-text) で説明しています。

## Workbook と Sheet のハンドル {#handles}

API は次の階層に分かれています。下の一覧に出てくる名前は、どれも呼び出し先のオブジェクトで始まります。

| オブジェクト | 取得方法 | 担当する操作 |
| --- | --- | --- |
| `formulon` | `await createFormulon()` | ライブラリ関数、状態を持たないヘルパー（関数カタログ、ロケールと数式テキスト、照合、画像情報）、enum テーブル、`Workbook` クラス |
| `wb`（`Workbook`） | `formulon.Workbook.createDefault()`、`createEmpty()`、`createForProfile(id)`、`load(bytes)`（`Uint8Array`、`ArrayBuffer`、その他の型付き配列） | ワークブック全体の操作: 保存、再計算と計算設定、プロファイル、シート管理、定義名、テーブル、セルスタイル、テーマ、ユーザー、ピボットキャッシュ。`wb.ooxml` は [パーツ単位のメンバー](#ooxml) を持つ。ワークブックを反復するとシートを順に返す |
| `ws`（`Sheet`） | `wb.sheet(key)`、`wb.listSheets()`、`wb.addSheet(name?)`、`wb.copySheet(...)`、`wb.activeSheet()` | 1 枚のシートを対象にするすべての操作: セルと数式、セルの書式、タブの色、読み取り専用の評価、構造編集、行と列、表示、印刷設定、結合、コメント、入力規則、条件付き書式、描画・グラフ・ピボットテーブルの取得と `add*` / `remove*` / `list*` |
| `table`、`pivot`、`cache`、`drawing`、`picture`、`chart`、`shape`、`slicer` | `wb.table(ref)`、`ws.pivot(ref)`、`wb.pivotCache(id)`、`ws.drawing(id)`、`ws.picture(id)`、`ws.chart(id)`、`ws.shape(id)`、`ws.slicer(id)`、各 `list*`、各 `add*` が返すオブジェクト | 1 つのテーブル、ピボット、ピボットキャッシュ、描画オブジェクトに対する操作すべて。[ハンドルクラス](#handle-classes) を参照 |

セルとシートの操作はシート引数を取りません。`Sheet` ハンドルに対して呼び出します。行・列・各インデックスは 0 始まりです。セルを引数に取るメソッドは、`(row, col)` と A1 文字列のどちらでも受け取ります。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0) // Sheet1; a name also works: wb.sheet('Sheet1')
ws.setValue('A1', 2)
ws.setValue('A2', 3)
ws.setFormula('A3', '=SUM(A1:A2)')
console.log(ws.getValue('A3')) // 5
console.log(ws.getValue(2, 0), ws.name, ws.index) // 5 Sheet1 0
console.log(wb.sheet('sheet1') === ws) // true
```

`wb.sheet(key)` は `SheetRef` を受け取ります。`Sheet`、0 始まりのインデックス、名前（大文字小文字を区別しない）のいずれかです。ワークブックはシートごとにハンドルを 1 つだけ保持するため、`wb.sheet(0) === wb.sheet('Sheet1')` が成り立ち、`for (const ws of wb)` はハンドルをシート順に返します。

ハンドルは `addSheet`、`copySheet`、`ws.move`、`ws.rename`、`removeSheet` の後も同じシートを指し続けます。`removeSheet` の後は、そのハンドルの `workbook` を除くすべてのメンバーが `StatusCode.NotFound` の `FormulonError` を送出します。`wb.dispose()` の後は、すべてのハンドルが `StatusCode.BindingInvalidHandle` を送出します。

`Workbook` のシート管理メソッド（`removeSheet`、`setActiveSheet`）は任意の `SheetRef` を受け取ります。シートの名前変更と移動は `Sheet` ハンドルのメソッドです（`wb.sheet('Data').rename('Model')`、`wb.sheet(1).move(0)`）。

テーブル、ピボットテーブル、ピボットキャッシュ、描画オブジェクトも同じ規則に従います。`wb.table(ref)`、`ws.pivot(ref)`、`wb.pivotCache(id)`、`ws.chart(id)` などの取得はハンドルを返し、親の `add*` もハンドルを返し、オブジェクトに対する操作はハンドルのメソッドです（`ws.pivot('Sales').addDataField(spec)`、`ws.chart(1).setTitle('Revenue')`）。`add*`、`remove*`、`list*` は親に残ります。

親はオブジェクトごとにハンドルを 1 つだけ渡すので、何度取得しても同じオブジェクトが返り、ほかのオブジェクトが追加・削除されてもハンドルは対象に追随します。オブジェクトを削除すると、ハンドルのメンバーのうち、識別用のメンバー（`workbook` または `sheet`。クラスによっては `objectId`、`kind`、`cacheId`）以外はすべて `StatusCode.NotFound` を投げます。

`list*` の結果はハンドルの配列です。シリアライズするには、各要素を先に `getProperties()`（`Drawing` では `getDrawingProperties()`）に通します。

名前付きのコレクションはすべて、シート名と同じく Unicode の単純なケースフォールディングで名前を比較します。対象は定義名、テーブル、テーブルスタイル、セルスタイル、保護範囲、ピボット、スライサー、人物、GUID の ID です。`Budget` と `BUDGET` は衝突し（`StatusCode.AlreadyExists`）、`=ä` は名前 `Ä` に解決され、構造化参照とテーブルの列名も同じ規則で比較されます。GUID の ID は大文字小文字のどちらでも受け付け、大文字で保存します。

### A1 アドレスとブロックの読み書き {#a1}

セルを引数に取るメソッドは、`(row, col)` の組の代わりに A1 文字列 1 つも受け取ります（`ws.setNumber('A1', 5)`、`ws.evaluateCfFormula('B2', 'A1', '=TRUE')`）。セルの組を 2 つ取るメソッドは、両方を座標で渡すか両方を A1 で渡すかのどちらかで、混在させると `TypeError` になります。

シート名の接頭辞が付いた文字列、1 セルを期待する位置の範囲、アドレスではない文字列（`'Sheet1!A1'`、`'A1:B2'`、`''`、`'R1C1'`）は `StatusCode.InvalidArgument` の `FormulonError` を送出します。`$A$1`、小文字、先頭のゼロ付き（`'A01'`）は受け付けます。

矩形の引数は `CellRect` に加えて `'A1:B2'` も受け取り、`'A1'` のような 1 セルは 1×1 の矩形として扱います。それ以外の値は `TypeError` です（`Sheet.listShowPhoneticCells range must be a CellRect or an A1 string`）。

文字列の引数やフィールドは JavaScript の文字列だけを受け取り、`ArrayBuffer` や型付き配列を渡すと `TypeError`（`must be a string`）になります。

レコードは、セルや範囲を取る位置のどこでも A1 文字列を受け取ります。`PivotInput.anchor` は `'E1'`、入力規則や条件付き書式の範囲は `'A1:B10'`、印刷範囲は文字列で、範囲の配列を期待する位置には文字列 1 つを渡せます。宣言された個数を超える位置引数は `TypeError("Sheet.setNumber takes at most 2 arguments")` になります。

`ws.getValues(range?)` はブロックをネイティブ値の行として読み、空のセルは `null`、スピルした値も含みます。4,194,304 セルを超える範囲は `SecurityResourceLimit` です。`ws.getTypedValues(range)` は同じブロックをタグ付きの `Value` で返します。

`getValues`、`getTypedValues`、`getCellsInRange`、`iterRows`、`listCells` は、`range` を省略するか `null` にすると `ws.getUsedRange()` を対象にします。使用範囲のないシートは、行もセルも返さず、空のページになります。

`ws.setValues(a1, values)`（または `setValues(row, col, values)`）は、`number | string | boolean | null | Date | ExcelError | Value` の長方形の配列を `setValue` と同じ規則で書き込みます。先頭が `=` の文字列の扱いは [数式とテキスト](#formulas-text) にあります。最初のセルを書く前に、すべての要素と形を検証します。データテーブルと重なるなど、エンジン自身が途中で拒否した書き込みでは、それまでに書いたセルが残ります。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1, 'x'], [true, null]])
console.log(ws.getValues('A1:B2'))
// [ [ 1, 'x' ], [ true, null ] ]
```

`ws.listCells(range?)` は、値を持つセルだけを `RangeCell[]` で返します。対象はシート全体か、指定した範囲で、各要素は `row`、`col`、`formula`、`value`（ネイティブ値）、`kind` を持ちます。`ws.getUsedRange()` は値か数式を持つセルの外接矩形 `CellRect` を返し、空のシートでは `null` です。`ws.iterRows(range?)` は範囲（既定は使用範囲）の行をネイティブ値の配列として順に返します。

### 数式とテキスト {#formulas-text}

`setValue` や `setValues` に渡した `=` で始まる文字列は、`setFormula` と同じ経路・同じ失敗で数式として入力されます。`=` だけの文字列は構文エラーで、`+`、`-`、`@`、全角の `＝` で始まる文字列は通常のテキストです。信頼できない文字列は `ws.setText(cell, text)` に渡します。常にテキストとして保存し、数式としては解釈しません。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', '=1+1') // formula
ws.setText('A2', '=1+1') // the text "=1+1"
console.log(ws.getValue('A1'), ws.getValue('A2')) // 2 =1+1
```

### 日付 {#dates}

`ws.setValue(cell, date)` は JavaScript の `Date` を受け取り、ローカルの各成分（`getFullYear()` から `getSeconds()`。ミリ秒は切り捨て）をワークブックの日付システムに従ってシリアル値として保存します。表示形式が標準のセルには、組み込みの短い日付の書式も付きます。1 日単位なら ID 14、時刻を含むなら ID 22 で、書式の中身はプロファイルによって変わります（en-US では `m/d/yy` と `m/d/yy h:mm`、ja-JP では `yyyy/m/d` と `yyyy/m/d h:mm`）。

`ws.getDate(cell)` は数値のセルを、ローカルの壁時計の各フィールドがシリアル値の暦のフィールドと一致する `Date` として読み戻すので、`ws.setValue(cell, ws.getDate(cell))` は同じ値を書き戻します。夏時間の切り替えで存在しないローカル時刻は `new Date(y, m, d, h, mi, s)` と同じように解決し、存在する時刻がずれることはありません。空のセルは `null`、数値でないセルは `InvalidArgument` です。

`wb.setPinnedNow` も `Date` を受け取り、`formulon.convertCivilToSerial` の `hour`、`minute`、`second` は省略できます。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', new Date(2026, 0, 2, 12, 30))
console.log(ws.getValue('A1')) // 46024.520833333336
console.log(ws.getDate('A1').getHours()) // 12
```

### 色 {#colors}

色の入力は `ColorInput` で、`'#RRGGBB'` または `'#AARRGGBB'` の文字列か `Color` レコードです。読み取りは `kind`（`ColorKind`）、`argb`（AARRGGBB の数値）、`theme`、`tint`、`indexed` を持つ `Color` を返し、テーマ色やインデックス色は `wb.resolveColor` で実色にします。フォント、塗り、罫線、条件付き書式、データバー、スパークライン、グラフの軸・タイトル・ラベルで同じ型を使います。グラフと図形の塗りと線の色は、`Color` を `base` に持つ `DrawingColor` として読み、DrawingML の変換と Excel が描く色も含みます（[グラフ](/ja/workbook/charts#paint)）。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.updateCellFormat('A1', { fill: { foreground: '#FFF2CC' }, font: { color: '#C00000' } })
ws.setTabColor('#FF0000')
console.log(ws.getTabColor().kind === formulon.ColorKind.Rgb) // true
```

`ws.getTabColor()` はタブの `Color` か `null` を返します。`ws.setTabColor(color)` は `ColorInput` を受け取り、`null` で色を外します。

### 再計算と読み取り {#dirty}

`CalcMode.Auto`（既定）では、値の読み取り（`getValue`、`getValues`、`getTypedValue`、`listCells`、`getDisplayText`）と `save` が、編集で再計算待ちになったセルを先に計算します。そのため書き込みの後の読み取りは、`recalc()` を呼ばなくても新しい値を返します。この読み取りは反復計算の進捗コールバックを呼ぶことがあり、再計算のステータス（`StatusCode` の 4000〜4006）で失敗することもあります。`CalcMode.Manual` では `recalc()` までは何も計算せず、読み取りはキャッシュ値を返します（なければ `null`）。`wb.recalc()` は再計算待ちのセルを今すぐ計算し、`wb.hasDirtyCells()` は再計算待ちのセルがあれば `true` です。

読み込んだファイルのすべての数式が再計算待ちになるのは、Excel が開くときに再計算するファイル、つまり `fullCalcOnLoad` を設定しているか現在の `calcId` を持たず、Manual モードでないファイルだけです。この場合、最初の読み取りか `save` で再計算されます。

それ以外のファイルは保存された値のまま開き、再計算待ちになるのはファイルが再計算の印を付けた数式とキャッシュ値のない数式だけです。Manual モードで保存されたファイルは Manual モードのまま開きます（[ファイルに保存された値を読む](/ja/workbook/recalculation#reading-the-values-stored-in-a-file)）。

`wb.recalcFull()` は、計算モードにかかわらず、再計算待ちかどうかに関係なくすべての数式を計算し直します。再計算待ちで読み込まれるファイルの値を読むには、`load` の直後に `wb.setCalcMode(formulon.CalcMode.Manual)` を呼び、変更せずに保存するには `wb.setCalcOnSave(false)` も呼びます。

`NOW()` のような揮発性関数は、変更や `recalc()` が再計算したときに評価し直され、読み取りのたびには評価されません。`recalcViewport` は表示中のセルを計算しますが、再計算待ちのフラグは下げません。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', 1)
ws.setFormula('B1', 'A1+1')
console.log(wb.hasDirtyCells()) // true
console.log(ws.getValue('B1')) // 2
console.log(wb.hasDirtyCells()) // false
```

### 部分更新とコレクションの列挙 {#patches}

部分更新は 1 つのパッチレコードで行います。省略したキーは値を保ち、空のパッチは何も変更せず、`null` はパッチの型が消去可能と定めたキーだけを消去します。パッチを取る呼び出しは次のとおりです。

- `ws.updateView`、`ws.updateCellFormat`、`ws.updatePageSetup`、`ws.updatePageMargins`、`ws.updatePrintOptions`、`ws.updateHeaderFooter`、`ws.updateFormatDefaults`
- `wb.updateIterative`、`wb.updateTableStyleDefaults`
- `pivot.updateField`、`pivot.updateFieldItem`、`pivot.updateOptions`、`pivot.updateStyleOptions`
- `cache.updateOptions`
- `chart.updateLegend`、`chart.updateDisplay`

setter は getter が返すレコードも受け取り、設定できないフィールドは無視します。パッチの型にないキーは `TypeError` になり、消去の状態がないキーへの `null` も `TypeError` です。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.updateView({ zoomPct: 125, showGridLines: false, freezeCols: 2 })
ws.updateView({ freezeRows: 1 })
const view = ws.getView()
console.log(view.zoomPct, view.showGridLines, view.freezeRows, view.freezeCols) // 125 false 1 2
```

コレクションは `list*` メソッド 1 つで読み、毎回新しい配列を返します。`listFonts()`、`listFills()`、`listBorders()`、`listCellXfs()`、`listCellStyleXfs()`、`listDxfs()`、`ws.listPivots()`（ハンドル）、`pivot.listFieldItems(field)`、`cache.listFields()`、`cache.listFieldSharedItems(field)`、`ws.listCells()` です。件数の getter で残るのは `cache.getRecordCount` だけです。`getFont(index)` のような要素の getter は残ります。

テーブル、ピボット、条件付き書式のルール、保護範囲は、番号でも名前でも指定できます（`TableRef`、`PivotRef`、`CfRuleRef`、`ProtectedRangeRef`）。`ws.removePivot('Pivot1')`、`ws.removeTable('Sales')` のように書きます。テーブルは `displayName`、条件付き書式のルールは id で照合します。数字に見える文字列も名前として扱い、boolean は `TypeError` です。最初に一致したものが使われ、一致がなければ `StatusCode.NotFound` の `FormulonError`、範囲外の番号は `IndexOutOfRange` です。名前の解決は一覧をたどるため、名前でループして大量に削除すると 2 乗の時間がかかります。

## エラー

完了できなかったメソッドは `FormulonError` を送出します。`StatusCode` である `code` で分岐してください。`formulon.enumName(formulon.StatusCode, code)` で名前を取得できます。サブクラスはありません。

```js run [JavaScript]
import createFormulon, { FormulonError } from '@libraz/formulon'

const formulon = await createFormulon()
try {
  formulon.Workbook.load(new Uint8Array(0))
} catch (e) {
  if (e instanceof FormulonError) {
    console.log(e.code === formulon.StatusCode.InvalidArgument) // true
    console.log(formulon.enumName(formulon.StatusCode, e.code)) // InvalidArgument
    console.log(e.message) // Workbook.load bytes must not be empty
  }
}
```

| 失敗の種類 | 送出されるもの |
| --- | --- |
| エンジンが呼び出しを拒否した（空または破損したバイト列、不明なプロファイル ID） | 対応する `StatusCode` の `FormulonError` |
| 解析できない数式（どこから入力しても） | パーサーの `code`（1000〜1014）と `parseError` を持つ `FormulonError` |
| `dispose()` の後、または削除したシートのハンドルの使用 | `StatusCode.BindingInvalidHandle` または `StatusCode.NotFound` の `FormulonError` |
| 引数の欠落、型の誤り、オブジェクトが宣言された位置へのプリミティブまたは `null` | `TypeError`（エンジン呼び出しの前） |
| 有限でない値、小数、範囲外の整数 | `RangeError`（エンジン呼び出しの前） |
| 負の位置、または末尾を超えた位置 | `StatusCode.IndexOutOfRange`（シートは `SheetIndexOutOfRange`）の `FormulonError` |
| 負の座標（行・列）や数量（個数・長さ） | `StatusCode.InvalidArgument` の `FormulonError` |
| 自然キーの検索で見つからなかった場合（`getDefinedName`、`getComment`、`getDataTable`） | 例外ではなく `null` |
| 参照として解釈できないテキストでの `parseReference` | パーサーの `code` と `parseError` を持つ `FormulonError` |
| 名前や id が何にも解決されない場合（`removeTable('Missing')`、存在しない id での `ws.removeDrawing`、`ws.chart`） | `StatusCode.NotFound` の `FormulonError` |
| エンジン独自の上限（Excel の制限ではないもの）を超える入力や範囲（予算を超えるファイル、134,217,728 セルを超える書式付きの範囲） | `StatusCode.SecurityResourceLimit`（6005）の `FormulonError`。コンテキストは `part=<name> requested=<n> limit=<n>` の形です |
| 循環参照を含むワークブックで、`Auto` での編集を適用したあとに計算が失敗した | 計算のコードを持つ `FormulonError`。`context` に `edit=applied` が含まれます |
| 反復計算の進捗コールバックやホスト関数のコールバックから `Workbook` のメソッドを呼んだ | `StatusCode.GraphRecalcReentrant`（4005）の `FormulonError`。何も変更しません |

どちらのパッケージも、欠落した引数を `0`、`""`、`false`、空オブジェクトで補いません。したがって `ws.setNumber(0, 0)` は `TypeError` になります。Excel のセルエラーは値です。`ws.getValue('A1')` は `code`（`ErrorCode`）と、`'#DIV/0!'` のような文字列を返す `toString()` を持つ `ExcelError` を返します。`ErrorDisplayName[formulon.ErrorCode.Div0]` でもワークブックなしに同じ表記を取得できます。未知のコードにはエントリがなく、`undefined` を読みます。`getTypedValue` は同じセルを `{ kind: ValueKind.Error, errorCode }` で報告します。

### 数式の構文エラー {#parse-errors}

解析できない数式は、`code` がパーサーのステータス 1000〜1014 のいずれかで、`parseError` が `{ code, start, end, line, column }` の `FormulonError` を送出します。

| フィールド | 意味 |
| --- | --- |
| `code` | `ParseErrorCode`。 |
| `start`、`end` | 渡したテキストの UTF-16 オフセット（`end` は含まない）。 |
| `line`、`column` | 1 始まり。 |

数式をどこから入力しても同じエラーになります。対象は次のとおりです。

- セル
- `=` で始まる文字列
- アドホックな評価
- 定義名
- 条件付き書式や入力規則の数式
- テーブル列の数式
- ピボットの集計フィールド
- `parseReference`

レコード引数では、`context` がフィールド名（`field=formula2`）を示します。`#NAME?` は、構文が正しく未知の名前を含む数式にだけ使われます。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
try {
  ws.setFormula('A1', '=1+')
} catch (e) {
  console.log(e.code, e.parseError.column) // 1000 4
  console.log(formulon.enumName(formulon.ParseErrorCode, e.parseError.code)) // UnexpectedEof
}
```

## 値 {#value-kinds}

読み取りはネイティブ値（`NativeValue`）を返します。空のセルは `null`、そのほかは `number`、`boolean`、`string`、Excel エラーなら `ExcelError`、配列の結果なら 2 次元配列です。`ws.getValue`、`ws.getValues`、`ws.listCells` と `ws.getCellsInRange`（要素の `value` と `kind`）、`ws.iterRows`、`formulon.evaluateFormula`、`ws.evaluateFormula` が該当します。`ws.evaluateFormula` と `formulon.evaluateFormula` は 1×1 の結果ならスカラー、それ以外なら 2 次元配列を返し、`evaluateFormulaArray` は常に 2 次元配列を返します。`ws.setValue` は同じ型を書き戻せます。`ExcelError` はセルエラーとして保存され、`Date` も渡せます。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setFormula('A1', '=1/0')
ws.setNumber('A2', 42)
for (const cell of ['A1', 'A2', 'A3']) {
  const v = ws.getValue(cell)
  if (v instanceof formulon.ExcelError) console.log(cell, v.code, String(v))
  else console.log(cell, v)
}
// A1 1 #DIV/0!
// A2 42
// A3 null
```

タグ付きの読み取りは、ネイティブ値では失われる区別（テキストのセルと数値のセル、範囲内の空白とゼロ）を保ちます。`getTypedValue`、`getTypedValues`、`evaluateTypedFormula`、`evaluateTypedFormulaArray` です。`Value` は `kind`（`ValueKind`）で判別するユニオンです。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(JSON.stringify(formulon.ValueKind))
// {"Blank":0,"Number":1,"Bool":2,"Text":3,"Error":4,"Array":5,"Ref":6,"Lambda":7,"Picture":8}
```

`kind` がペイロードを決めます。数値は `value.number`、真偽値は `value.boolean`（`0` / `1` ではなく `boolean`）、テキストは `value.text`、エラーは `ErrorCode` の序数である `value.errorCode` を使い、画像は `value.pictureId`、配列は行を持ちます。`Ref` と `Lambda` の値はペイロードを持たず、ラムダの数式テキストは `ws.getLambdaText(row, col)` で読み取ります。`Value` を受け取るメソッドは `kind` とその種類が必要とするフィールドを読み、フィールドが欠けているか型が違う場合は `TypeError` を送出します。各エラーコードの意味は [エラーモデル](/ja/compatibility/errors) を参照してください。

`formulon.toNative(value)` は、手元にある `Value`（手で組み立てた値や型付き読み取りで保持した値）をネイティブ形式に変換します。空白は `null`、数値は `number`、真偽値は `boolean`、テキストは `string`、エラーは `ExcelError`、配列は行の配列です。参照とラムダの値はそのまま返り、`Value` 以外を渡すと `TypeError` を送出します。ネイティブ値の読み取りに変換は要りません。

### enum テーブル {#enums}

宣言ファイルは、次の enum グループも公開します。`formulon.enumName(table, value)` は序数に対応するキーを返し（`enumName(formulon.CfRuleType, 3)` は `'DataBar'`）、該当するキーがなければ `null` です。

| 分野 | enum |
| --- | --- |
| 値とステータス | `ValueKind`、`ColorKind`、`ParseErrorCode`（構文エラーの `parseError.code`）、`ErrorCode`（`Null = 0`、`Div0 = 1`、… `Python = 15`、`Unknown = 16`。`Value.errorCode` の値で、`setError` の引数にも使う）、`StatusCode`（`FormulonError` の `code`） |
| 寸法と表示 | `GeometryMode`（`Display = 0`、`Print = 1`）、`DisplayStatus`（`Ok = 0`、`Overflow = 1`、`InvalidFormat = 2`） |
| AutoFilter | `FilterKind`、`ComparisonOperator`（条件付き書式・入力規則と共通）、`DynamicFilterType`、`SortBy`、`SortMethod`、`DateTimeGrouping` |
| 入力規則 | `ValidationErrorStyle`（`Stop = 0`、`Warning = 1`、`Information = 2`） |
| 条件付き書式 | `CfRuleType`、`DatePeriod`、`CfValueObjectType`、`IconSetName`、`CfMatchKind`（`DifferentialFormat = 0`、`ColorScale = 1`、`DataBar = 2`、`IconSet = 3`） |
| データの入力規則の種類 | `ValidationType` |
| テーブル・グラフ・スパークライン | `TableTotalsRowFunction`、`TableStyleElementType`、`ChartLegendPosition`、`ChartTickLabelPosition`、`ChartDomain`、`BlanksAs` |
| ページ設定とテキスト | `PageOrder`、`PaperSize`（用紙コードの名前付き定数。フィールドは数値のまま）、`PhoneticType`、`PhoneticAlignment`、`WidthPlatform`、`FontScheme` |
| テーマとスタイル | `ColorContext`、`ColorResolution`、`ThemeSource`、`EffectiveStyleSource` |
| 画像と描画 | `ImageFormat`、`DrawingObjectKind`、`AnchorKind`、`AnchorEditAs` |
| ピボットテーブル | `PivotAxis`、`PivotAggregation`、`PivotShowValuesAs`、`PivotFilterKind`、`PivotDatePeriod`、`PivotCalendar`、`PivotSortOrder`、`PivotReportLayout`、`PivotCellKind`、`PivotCellExpansion`、`PivotShowAsBase`（`Previous`、`Next`）、定数 `PIVOT_VALUES_FIELD` |
| テキスト照合 | `CollationStrength`（`Compare = 0`、`Dynamic = 1`、`ClassicExact = 2`） |
| ワークブック状態 | `CalcMode`（ファイルに保存される設定です。`Auto` は読み取りや保存の前に再計算待ちのセルを計算し、`Manual` は `recalc()` のときだけ計算し、`AutoNoTable` はデータテーブルを除いた `Auto` です）、`CompatibilityVersion`、`RefMode`、`SheetVisibility`、`WorkbookFormat`、`ExternalLinkKind` |
| ログ | `LogLevel`（`Debug = 0`、`Info = 1`、`Warn = 2`、`Error = 3`、`Off = 4`） |

フィルター関連の enum は対応する OOXML の序数に従います。`ImageFormat` は `Unknown` に加えて `Png`、`Jpeg`、`Gif`、`Bmp` を表します。全メンバーは宣言ファイルを参照してください。

## ワークブックのライフサイクル

```js run [JavaScript]
import { readFile } from 'node:fs/promises'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const bytes = await readFile('input.xlsx')
const wb = formulon.Workbook.load(bytes)
try {
  console.log(wb.sheet(0).getValues()) // [ [ 10, 20, 30 ] ]
  const saved = wb.save()
  console.log(saved instanceof Uint8Array) // true
} finally {
  wb.dispose()
}
console.log(wb.disposed) // true
```

ワークブックは使い終えたら `dispose()` で解放します。`dispose()` は何度呼んでも安全で、`wb.disposed` で実行済みかどうかを確認できます。明示的なリソース管理に対応したランタイムでは、`using` 宣言でも同じ解放ができます。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
let kept
{
  using wb = formulon.Workbook.createDefault()
  wb.sheet(0).setText('A1', 'hello')
  kept = wb
} // wb.dispose() runs here
console.log(kept.disposed) // true
```

`wb.getMemoryUsage()` は、ワークブックが占めるヒープの推定バイト数（セルストア、共有文字列、パススルーパーツ、メタデータ）を返します。同じワークブックの反復計算の進捗コールバックの中や、ほかのメソッド呼び出しの実行中に `dispose()` を呼ぶと `StatusCode.GraphRecalcReentrant` の `FormulonError` を送出し、ハンドルは有効なままです。

## コンテナ形式 {#container-format}

`save(format?)` は `Uint8Array` を返します。`format` の既定値は `WorkbookFormat.Xlsx` です。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(JSON.stringify(formulon.WorkbookFormat)) // {"Xlsx":0,"Xlsb":1}

using wb = formulon.Workbook.createDefault()
wb.sheet(0).setNumber('A1', 42)
const xlsb = wb.save(formulon.WorkbookFormat.Xlsb)
using reloaded = formulon.Workbook.load(xlsb)
console.log(reloaded.sheet(0).getValue('A1')) // 42
```

`Workbook.load(bytes)` は `Uint8Array`、`ArrayBuffer`、そのほかの型付き配列や `DataView` を受け取ります。`Blob` は `await blob.arrayBuffer()` で読みます。別のフラグなしにどちらのコンテナも受け付けます。ローダーはファイル名ではなくパッケージのバイト列そのものから `.xlsb` か `.xlsx` かを判別するため、同じ呼び出しで両方を扱えます。

| 入力 | 結果 |
| --- | --- |
| 空の入力 | `StatusCode.InvalidArgument` で失敗します。 |
| 破損したアーカイブ | `StatusCode.Io*` のいずれかで失敗します。 |
| それ以外の種類の値 | `TypeError` を送出します。 |

`Workbook.load(bytes, { profileId })` は、数式を再計算待ちにせずにプロファイルを指定して読み込みます（[ワークブックの流れ](/ja/workbook/lifecycle)を参照）。JavaScript から XLSB を書くには `save(formulon.WorkbookFormat.Xlsb)` を使います。各コンテナで何が往復保存されるかは [ファイル形式のサポート](/ja/compatibility/file-format-support) を参照してください。

`saveWithDiagnostics(format?)` は、保存したバイト列（`bytes`）と、ライターが観測した損失・保留機能のカウンターをあわせて返します。`getDiagnostics()` はワークブックの読み込み時に記録したカウンターを返します。カウンターの対象範囲は限定的です。すべてゼロでも、文書化された損失が起きていないことを意味するだけで、パッケージをバイト単位で比較したことや、診断イベントがログに出ていないことまでは意味しません。

| 結果 | フィールド | 意味 |
| --- | --- | --- |
| `saveWithDiagnostics` | `downgradedFormulaCount` | キャッシュ値のリテラルとして出力した数式セル。XLSX では常にゼロ。 |
|  | `deferredFeatureCount` | 書き出しで省いた機能、またはそのままの形でだけ保った機能。XLSB では、レコードに落とし込めなかったシート機能、ブックの設定、ユーザー設定のテーブルスタイル、省略したユーザー設定のビュー。XLSX では、XLSB 由来でリーダーが読み取れなかったピボットテーブル、XLSB 由来で XLSX の形を持たないユーザー設定のビュー（自動改ページを含むもの）、XLSB のシートの印刷レコードのうちモデルで正確に表せないもの（種類ごとに数え、XLSB への保存のためだけに保ちます）。両方の形式で、リッチエラーを通常のエラーとして保存するときか、メタデータパーツを破棄するときに 1 回数える、保存されていたとおりに保ったリッチ値と、プリセットが定義していないため、または繰り返しのため省いた図形の調整ハンドル。[XLSB](/ja/workbook/xlsb) を参照。 |
|  | `droppedPartCount` | どちらのライターでも破棄したパススルーパーツ。保存されていたとおりに保ったリッチ値のメタデータのうち、もう一方の形式に変換できないものも、それを指すセルがなくなった時点で数えます。保存でモデルから書き直すパーツと、設計上省くパーツは数えません。スタイルパーツ、ピボットテーブルのパーツ、ノートの VML 描画、`.xlsb` のシートのバイナリインデックス、計算チェーン、揮発性依存関係、外部リンクのパーツが該当します。 |
|  | `droppedRelationshipCount` | `droppedPartCount` に数えたパーツとともに破棄したリレーションシップ（パッケージ、ブック、XLSB ではシートの範囲）。保存でもう一度書き出すパーツ、設計上省くパーツ、`deferredFeatureCount` で報告するパーツへのリレーションシップは数えません。 |
|  | `renumberedPartCount` | ライターが割り当てたパーツ ID で出力したテーブル。XLSB では常にゼロ。 |
| `getDiagnostics` | `undecodedFormulaCount` | デコードできなかった保存済み数式。XLSB のみ。 |
|  | `undecodedDefinedNameCount` | デコードできずに読み飛ばした定義名。XLSB のみ。 |
|  | `undecodedPartCount` | コンテンツタイプを解決できなかった XLSB のパッケージパーツ。 |
|  | `skippedFeatureCount` | 読み込み時に捨てた項目。参照が使えない結合、ハイパーリンク、データの入力規則、条件付き書式のブロック（XLSX）、Excel が開けない見出しの書式を持つテーブル列、ないウィンドウのシートビューや範囲外の既定の書式など Excel が開かない XLSB のレコード。 |
|  | `unknownContentTypeCount` | コンテンツタイプを認識できなかった OOXML のワークブックパーツ。 |

## 固定する時計

ワークブックの時計を固定していないと、`NOW()`、`TODAY()`、ピボットの相対期間フィルターはホストの時計を読みます。再計算の中で結果をそろえたいとき、またホストをまたいで再現したいときは、ワークブックを 1 つのローカル日時に固定します。`setPinnedNow` は `CivilTime` オブジェクトか `Date`（ローカルのゲッターで読みます）を受け取ります。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setFormula('A1', '=TEXT(NOW(),"yyyy-mm-dd hh:mm")')
wb.setPinnedNow({ year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 })
wb.recalc()
console.log(ws.getValue('A1')) // 2026-08-19 12:00
console.log(wb.getPinnedNow()) // { year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 }
wb.setPinnedNow(null) // follow the host clock again
console.log(wb.getPinnedNow()) // null
```

`getPinnedNow()` は、固定中なら `CivilTime` オブジェクトを、ホストの時計に従っているなら `null` を返します。`setPinnedNow()` は `year` を 1900〜9999、`month` を 1〜12 に対する実在の日、`hour` を 0〜23、`minute` / `second` を 0〜59 として検証します。不正なフィールドは正規化されず、`StatusCode.InvalidArgument` の `FormulonError` を送出します。値はタイムスタンプではなくローカルの日時フィールドなので、タイムゾーンの解釈はありません。固定や解除をしてもキャッシュ済みの数式の値は再計算されないため、明示的に `recalc()` を呼んでください。固定はワークブックのモデル状態で、ファイルの状態ではありません。保存しても記録されず、読み込み直したワークブックは固定されていません。

## プロファイルと数式テキスト {#profiles-and-formula-text}

新規ワークブックは `win-365-en_US` プロファイルを使います。`ProfileId` 型が 28 個の ID を列挙し、`wb.getProfileId()` と `wb.setProfileId(id)` で読み取りと選択をします。プロファイルはワークブックの状態で、ロケールに依存する評価、数値と日付の表示、テキスト比較、ローカライズされた Excel の名前を決めます。

数式の入力は英語の正規表記のままで、表示用の数式を保存する前に、テキストヘルパーで変換します。プロファイル ID はファイルに書き込まれないため、読み込み後にもう一度設定してください。

カタログには 28 個の ID があり、`{mac,win}-365-{ja_JP,en_US,de_DE,fr_FR,zh_CN,ko_KR,th_TH,es_ES,es_MX,pt_BR,ru_RU,zh_TW,it_IT,nl_NL}` です。すべての `mac-*` プロファイルと `win-365-ja_JP` のロケール情報は Excel で実測した値で、残り 13 個の Windows プロファイルは推定値です。

`Workbook.createDefault()` は、Calibri 11 を含む通常の 1 シートの既定値を維持します。`Workbook.createForProfile(profileId)` は、選んだプロファイルを記録したうえで、そのプロファイルの新規ワークブック既定値を適用します。本文フォントと必要に応じた読み仮名フォント、`Normal` スタイル名と最初のシート名、セル XF の配置、読み仮名の設定、ページ余白、Mac の行高さと基本列幅です。

テーマパーツは書き込まないため、作成直後のワークブックは既定の Office テーマを使うものとして読まれます。`win-*` プロファイルは表示倍率 100% の Windows 版 Excel を表します。新しいワークブックは標準フォントが取る既定の行の高さを明示し（`win-365-ja_JP` の 游ゴシック 11 は 18.75 pt）、列の寸法はエンジンの既定値です。不明な ID は `StatusCode.InvalidArgument` で失敗します。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'
using wb = formulon.Workbook.createForProfile(profile)
// Formula storage stays canonical; these helpers format text for a UI.
const shown = formulon.localizeFormula('=SUM(1.5,TRUE)', profile)
const stored = formulon.canonicalizeFormula(shown, profile)
const facts = formulon.getLocaleFacts(profile)
console.log(shown, stored, facts.decimalSeparator) // =SUMME(1,5;WAHR) =SUM(1.5,TRUE) ,
console.log(wb.getProfileId()) // mac-365-de_DE
```

`localizeFormula()` は、関数名、リストと配列の区切り、小数点、真偽値の名前、エラー名を書き換えます。文字列、外部ブックの修飾子、構造化参照の角括弧はそのまま残し、シート名の修飾子にはプロファイルの表示の規則で引用符を付け直します。3 番目の引数 `ReferenceNotationOptions` `{ r1c1, baseRow, baseCol }`（`wb.parseReference` と同じオプション）を渡すと、参照をプロファイルの R1C1 形式で書きます（[R1C1 形式の参照](/ja/workbook/language#r1c1)）。

`canonicalizeFormula()` は逆方向の書き換えで、保存用の英語の規則で引用符を付け、`r1c1` を付けると R1C1 形式を A1 形式に戻します。

どちらも純粋なテキスト変換で、数式の設定はしませんが、先に文法を検査します。解析できない数式はパーサーステータスと `parseError` を持つ `FormulonError` を投げ、UTF-16 のオフセットは渡したテキスト（`localizeFormula` では正規形、`canonicalizeFormula` ではローカライズ後のテキスト）を指します。

評価の挙動は `wb.setProfileId()` で切り替え、`ws.setFormula()` には保存形式（英語不変）のテキストを渡してください。

`formulon.getLocaleFacts()` は、選んだプロファイルの区切り文字、真偽値の名前、日付の順序、通貨、ローカライズされたエラー名を返します。`collationMeasured` は `mac-*` プロファイルで true、`win-365-ja_JP` を含むすべての Windows プロファイルで false です。

`formulon.compareText(a, b, strength, profileId)` は `-1`、`0`、`1` を返します。`formulon.getCollationClasses(values, strength, profileId)` は `{ classIds, classCount }` を返し、入力の `Value` ごとに 1 つの連番 ID を割り当てます。ID は SORT の昇順で、その呼び出しの中でだけ意味を持ちます。各 `CollationStrength` の畳み込みとクラスの規則は [テキスト照合](/ja/compatibility/text-collation) にあります。

`formulon.getFunctionMetadata(name)` が返すのは、ロケールに依存しない構造情報（正規名、引数の個数、利用可否）だけで、人間向けの `signature` と `description` は、ホストが統合するまで `null` です。`formulon.listFunctionNames()` はカタログを列挙し、`localizeFunctionName` と `canonicalizeFunctionName` は関数名を 1 つ変換します。ホスト独自の表示カタログは `formulon.mergeFunctionMetadata(base, entry, locale)` で統合します。BCP-47 の UI ロケールは、エンジンのプロファイル ID とは独立しています。

## 関数とメソッド {#main-workbook-methods}

参照元リビジョンの `src/wasm/formulon.d.ts` から生成した一覧です。`wb.ooxml` と `ws.ooxml` のメンバーは [パーツ単位のメンバー](#ooxml) にあります。

名前の接頭辞は、そのメンバーを何に対して呼ぶかを表します。

| 接頭辞 | 対象 |
| --- | --- |
| `formulon.` | `createFormulon()` が返すオブジェクトのメンバー。 |
| `Workbook.` | `formulon.Workbook` の静的ファクトリ。 |
| `wb.` | `Workbook` のインスタンスメソッド。 |
| `ws.` | `Sheet` のインスタンスメソッド。 |
| `table.`、`pivot.`、`cache.`、`drawing.`、`picture.`、`chart.`、`shape.`、`slicer.` | それぞれのハンドルクラスのメンバー。 |

`createFormulon` はパッケージのエクスポートです。説明列は宣言に付いたドキュメントコメントの最初の 1 文で、API 自身の英語のテキストをそのまま載せています。オーバーロードや setter に固有のコメントがなければ、そのオーバーロードか対応する getter の説明を使います。

各節のメソッドの表の下にある 2 つ目の表は、その節に属するエクスポートされた型の一覧です。インターフェース、クラス、列挙型のテーブル、型エイリアス、定数を載せています。行を開くと、インターフェースのフィールドや、列挙型のメンバーとその値が表示されます。フィールドの説明は、そのドキュメントコメントの最初の 1 文です。列挙型のテーブルと、その序数のユニオン型は同じ名前なので 1 行にまとめています。`Formulon`、`Workbook`、`Sheet` と各ハンドルのインターフェースにも行がありますが、メンバーは上のメソッドの表に載っています。どの節にも属さない型は [共通の型](#common-types) にあります。

::: info 参照元
この一覧は、ドキュメント対象 {{ reference.version }} のコアソースから生成しています。<a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">取得元のコミット</a>を固定し、WASM・Python・C の宣言を同じリビジョンで照合しています。デモは公開済みパッケージを使い、実行バージョンを別に表示します。
:::

### ライブラリ、診断、ログ {#library}

<ApiReferenceTable surface="wasm" family="library" />

<ApiReferenceTable surface="wasm" family="library" kind="types" />

### ワークブックのライフサイクルと入出力 {#lifecycle}

<ApiReferenceTable surface="wasm" family="lifecycle" />

<ApiReferenceTable surface="wasm" family="lifecycle" kind="types" />

### シートと構造 {#sheets}

<ApiReferenceTable surface="wasm" family="sheets" />

<ApiReferenceTable surface="wasm" family="sheets" kind="types" />

### セル {#cells}

<ApiReferenceTable surface="wasm" family="cells" />

<ApiReferenceTable surface="wasm" family="cells" kind="types" />

### 再計算 {#calculation}

<ApiReferenceTable surface="wasm" family="calculation" />

<ApiReferenceTable surface="wasm" family="calculation" kind="types" />

### ホスト関数 {#host-functions}

<ApiReferenceTable surface="wasm" family="host-functions" />

<ApiReferenceTable surface="wasm" family="host-functions" kind="types" />

### 読み取り専用の評価 {#evaluation}

<ApiReferenceTable surface="wasm" family="evaluation" />

### プロファイル、ロケール、テキスト {#profiles}

<ApiReferenceTable surface="wasm" family="profiles" />

<ApiReferenceTable surface="wasm" family="profiles" kind="types" />

### 定義名 {#names}

<ApiReferenceTable surface="wasm" family="names" />

<ApiReferenceTable surface="wasm" family="names" kind="types" />

### テーブル {#tables}

<ApiReferenceTable surface="wasm" family="tables" />

<ApiReferenceTable surface="wasm" family="tables" kind="types" />

### 依存関係、スピル、外部リンク {#dependencies}

<ApiReferenceTable surface="wasm" family="dependencies" />

<ApiReferenceTable surface="wasm" family="dependencies" kind="types" />

### シートの表示と保護 {#view}

<ApiReferenceTable surface="wasm" family="view" />

<ApiReferenceTable surface="wasm" family="view" kind="types" />

### 行、列、ジオメトリ {#rows-columns}

<ApiReferenceTable surface="wasm" family="rows-columns" />

<ApiReferenceTable surface="wasm" family="rows-columns" kind="types" />

### 表示テキスト {#display}

<ApiReferenceTable surface="wasm" family="display" />

<ApiReferenceTable surface="wasm" family="display" kind="types" />

### スタイル {#styles}

<ApiReferenceTable surface="wasm" family="styles" />

<ApiReferenceTable surface="wasm" family="styles" kind="types" />

### テーマと色 {#themes}

<ApiReferenceTable surface="wasm" family="themes" />

<ApiReferenceTable surface="wasm" family="themes" kind="types" />

### セルの結合 {#merges}

<ApiReferenceTable surface="wasm" family="merges" />

### コメントとハイパーリンク {#comments-links}

<ApiReferenceTable surface="wasm" family="comments-links" />

<ApiReferenceTable surface="wasm" family="comments-links" kind="types" />

### スレッド形式のコメントと人物 {#threaded-comments}

<ApiReferenceTable surface="wasm" family="threaded-comments" />

<ApiReferenceTable surface="wasm" family="threaded-comments" kind="types" />

### オートフィルター {#filters}

<ApiReferenceTable surface="wasm" family="filters" />

<ApiReferenceTable surface="wasm" family="filters" kind="types" />

### データの入力規則 {#validation}

<ApiReferenceTable surface="wasm" family="validation" />

<ApiReferenceTable surface="wasm" family="validation" kind="types" />

### 条件付き書式 {#conditional-formats}

<ApiReferenceTable surface="wasm" family="conditional-formats" />

<ApiReferenceTable surface="wasm" family="conditional-formats" kind="types" />

### 画像と描画オブジェクト {#images}

<ApiReferenceTable surface="wasm" family="images" />

<ApiReferenceTable surface="wasm" family="images" kind="types" />

### グラフ {#charts}

<ApiReferenceTable surface="wasm" family="charts" />

<ApiReferenceTable surface="wasm" family="charts" kind="types" />

### 印刷設定とページ分割 {#print}

<ApiReferenceTable surface="wasm" family="print" />

<ApiReferenceTable surface="wasm" family="print" kind="types" />

### ピボットテーブル {#pivots}

<ApiReferenceTable surface="wasm" family="pivots" />

<ApiReferenceTable surface="wasm" family="pivots" kind="types" />

### ピボットキャッシュ {#pivot-caches}

<ApiReferenceTable surface="wasm" family="pivot-caches" />

<ApiReferenceTable surface="wasm" family="pivot-caches" kind="types" />

### パーツ単位のメンバー {#ooxml}

`wb.ooxml` と `ws.ooxml` には、ファイルのパーツを直接読み書きするメンバーを置いています。日常の書式設定には要りません。`ws.updateCellFormat(range, patch)` と `ws.getCellFormat(cell)` を使い、列や行全体には `updateCellFormat('B:B', ...)` を使います。

- `wb.ooxml` は、インデックスで指すスタイルレコードの表（`listFonts`、`listFills`、`listBorders`、`listCellXfs`、`listDxfs`、`getFont`、`addFont`、`addNumberFormat`、`getNumberFormat`、`listCellStyleXfs`、`addCellStyleXf`、`addCellXf`）とパススルーパーツ（`listPassthroughs`、`hasPassthrough`）を持ちます。名前付きスタイルは `wb` 自身にあります（`listCellStyles`、`getCellStyle`、`setCellStyle`、`removeCellStyle`）。
- `ws.ooxml` は、セル・行・列の XF インデックス（`getCellXfIndex`、`listCellXfIndices`、`setCellXfIndex`、`getRowXfIndex`、`setRowXfIndex`、`getColumnXfIndex`、`setColumnXfIndex`、`setRangeXfIndex`、`getRangeXfBases`、`remapRangeXfs`）、セルの解決済みの書式（`getEffectiveStyle(row, col)`）、保存されているワークシートの XML 断片（`getAutoFilterXml`、`getPageSetupXml`、`getPageMarginsXml`、`getPrintOptionsXml`、`getHeaderFooterXml`、`getSheetPrXml`。いずれも setter 付き）を持ちます。

<ApiReferenceTable surface="wasm" family="ooxml" />

<ApiReferenceTable surface="wasm" family="ooxml" kind="types" />

### ハンドルクラス {#handle-classes}

テーブル、ピボットテーブル、ピボットキャッシュ、描画オブジェクトは、他のオブジェクトが追加・削除されても自分の対象に付いたままのハンドルです。親には `add*`、`remove*`、`list*` と取得用のメソッドが残り、`add*` はどれもハンドルを返します。以下の名前は、そのクラスを普通に代入する変数名で始まります。`Picture`、`Chart`、`Shape`、`Slicer` は `Drawing` を継承してそのメンバーも持ち、メンバーは `Drawing` の下に 1 度だけ載せています。

#### Table {#table-handle}

<ApiReferenceTable surface="wasm" family="table" />

<ApiReferenceTable surface="wasm" family="table" kind="types" />

#### Pivot {#pivot-handle}

<ApiReferenceTable surface="wasm" family="pivot" />

<ApiReferenceTable surface="wasm" family="pivot" kind="types" />

#### PivotCache {#pivot-cache-handle}

<ApiReferenceTable surface="wasm" family="pivot-cache" />

<ApiReferenceTable surface="wasm" family="pivot-cache" kind="types" />

#### Drawing {#drawing-handle}

<ApiReferenceTable surface="wasm" family="drawing" />

<ApiReferenceTable surface="wasm" family="drawing" kind="types" />

#### Picture {#picture-handle}

`Picture` は `Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="wasm" family="picture" />

<ApiReferenceTable surface="wasm" family="picture" kind="types" />

#### Chart {#chart-handle}

`Chart` は `Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="wasm" family="chart" />

<ApiReferenceTable surface="wasm" family="chart" kind="types" />

#### Shape {#shape-handle}

`Shape` は `Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="wasm" family="shape" />

<ApiReferenceTable surface="wasm" family="shape" kind="types" />

#### Slicer {#slicer-handle}

`Slicer` は `Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="wasm" family="slicer" />

<ApiReferenceTable surface="wasm" family="slicer" kind="types" />

### エラーの型 {#error-types}

ステータスコード、エラークラス、構文エラーの位置、セルエラーの序数です。各ステータスの意味は [エラーモデル](/ja/compatibility/errors) にあります。

<ApiReferenceTable surface="wasm" family="errors" kind="types" />

### 共通の型 {#common-types}

複数の節で使う型です。値、セルのアドレスと矩形、シートの参照などがあります。

<ApiReferenceTable surface="wasm" family="common-types" kind="types" />

## メソッドの補足 {#method-notes}

`ws.listCells(range?)` は、値を持つセルを行優先の順に `RangeCell[]` で列挙します。対象は数式セル、空でない値、スピル先のセルで、書式だけの空白セルは含みません。書式を持つセルは `ws.ooxml.listCellXfIndices()`、「ふりがなの表示」フラグを持つセルは `ws.listShowPhoneticCells()` で、空白セルも含めて列挙できます。カーソルと上限を持つページ読みの `ws.getCellsInRange()` とは別です。詳しくは [シート・セル・構造](/ja/workbook/operations#inspect-a-range) を参照してください。

`ws.setCellPhoneticRuns()` は、注釈を付けるセルテキストを UTF-16 で重ならないように順に分割した読みを受け取ります。`ws.setCellPhoneticProperties()` は、読みとは独立にフォント、かな種別、配置を変更します。値を書き込むメソッドはすべて、読みの run とそのプロパティの両方を消すため、セルのテキストを書いた後で呼んでください。

`wb.recalcParallel(threadCount)` は同期呼び出しで、`ParallelRecalcStats` を返します。既定の `@libraz/formulon` の入口ではこの呼び出しを直列に評価し、`workerThreadsStarted === 0` を報告します。`@libraz/formulon/threads` の入口ではワーカーを起動します。

| `threadCount` | 効果 |
| --- | --- |
| `0` | 自動検出（最大 8 ワーカー）。 |
| `1` | 呼び出しスレッドのまま。 |
| `2..8` | ワーカー数の上限。 |

`threadCount` は省略できます（0 は自動で、最大 8）。数値でない値は `TypeError`、小数や有限でない数は `RangeError`、負の数は `InvalidArgument`、8 を超える数は `SecurityResourceLimit` です。

`wb.recalcFullParallel(threadCount)` は `recalcFull()` を同じように実行し、同じ `threadCount` を受け取ります。件数を拒否した場合は何も再計算待ちにしません。

`wb.updateIterative({ enabled, maxIterations, maxChange })` は反復計算の設定を保存し、省略したキーは現在の値を保ちます。`wb.getIterative()` は設定を `IterativeSettings` オブジェクトで返します。`maxIterations` は `1..32767` でなければならず、それ以外は `InvalidArgument` を投げます。

`wb.setIterativeProgress(callback)` と `formulon.setLogSink(sink)` は関数か `null` を受け取ります。それ以外の値は `TypeError` を送出し、登録済みのコールバックはそのまま残ります。`setLogSink` はプロセス全体の状態です。

シンクはイベントごとに `{ level, event, ...fields }` の形の `LogEvent` を 1 つ受け取ります。`level` は `LogLevel` の序数で、ほかのキーはそのイベント固有のフィールドです。オブジェクトは毎回新しく作られ、シンクが所有します。シンクが送出した例外は破棄されます。WASM パッケージでは同期的に配信され、Native Node ではエンジンのスレッドで発生した記録が、それを生んだネイティブ呼び出しが戻った後にシンクへ届きます。

反復計算の進捗コールバックやホスト関数のコールバックの中から `Workbook` のメソッドを呼ぶと、`code` が `StatusCode.GraphRecalcReentrant`（4005）の `FormulonError` を送出し、何も変更しません。ホスト関数のコールバックから呼べるメソッドは `hasPendingHostCalls()` だけです。

`wb.setCalcMode(mode)` は `CalcMode` を受け取ります。これはファイルに保存される設定です。`Auto` は読み取りや保存の前に再計算待ちのセルを計算し、`Manual` は `recalc()` を呼んだときだけ計算します。`AutoNoTable` は `Auto` と同じですが、`wb.recalcDataTables()` を呼ぶまでデータテーブルの結果を飛ばします。循環参照を含むワークブックでは、`Auto` か `AutoNoTable` での編集は戻る前に計算し、どちらかのモードを選んだときも計算します。詳しくは [循環参照を含むワークブックの計算](/ja/workbook/calculation-settings#cycle-calculation) を参照してください。`getFullPrecision()`、`getCalcOnSave()`、`getRefMode()`、`getDate1904()` は対応する `<calcPr>` と `<workbookPr>` の設定を読み、それぞれ setter があります。そのほかの `<calcPr>` 属性は再保存しても保たれます。

`wb.getCompatibilityVersion()` と `wb.setCompatibilityVersion(version)` は、Excel の互換性バージョンを読み取り、設定します。値は `CompatibilityVersion` で、ファイルに保存されます。`LEN`、`MID`、`FIND`、`SEARCH`、`REPLACE` が文字単位で数えるか（新しいワークブックの `Version2`）、UTF-16 単位で数えるか（`Version1`。バージョンを持たないファイルから読み込んだワークブックもこれです）がこれで決まります。詳しくは[互換性バージョン](/ja/workbook/calculation-settings#compatibility-version)を参照してください。

`ws.isCellStale(row, col)`（A1 形式のアドレスも可）は、`Manual` または `AutoNoTable` のもとで、数式セルの値が入力の変更より古いままかどうかを、再計算せずに返します。`Auto` では常に `false` です。`ws.listCircularReferences()` は、解決されていない循環参照に含まれるシート上のセルを、行優先の順に `CellAddress` で返します。`Auto` では先に計算し、反復計算が有効な間は何も返しません。読み込んだワークブックは、再計算の前から循環を返します。詳しくは[再計算](/ja/workbook/calculation-settings#circular-references)を参照してください。

`wb.getLocation()` はワークブックの保存場所を `WorkbookLocation` `{ directory, fileName }` で返します（名前だけが設定されているときは `directory` が `null`）。場所がなければ `null` で、バイト列から読み込んだ直後は未設定です。`wb.setLocation({ directory, fileName })` で設定し、`null` で解除します。`directory` が空か絶対パスでなければ `InvalidArgument` です。フォルダーは POSIX（`/a/b`）、ドライブ（`C:/a`）、UNC（`//server/share/a`）のいずれかの正規形で保持します。

保存場所はメタデータで、ファイルシステムには一切触れません。次の値がこの値に従います。

- `CELL("filename")` と `CELL("address")`（[数式の言語](/ja/workbook/language#workbook-location)）
- ワークブック自身の名前を指す `Book.xlsx!Name` という書き方
- 保存ファイルに書くフォルダーのパスとハイパーリンクの相対パス

別の場所に保存する前には、Excel の「名前を付けて保存」と同じように保存先を設定してください。

`wb.activeSheet()` / `wb.setActiveSheet(sheet)` はアクティブなタブを読み書きし、`Sheet` ハンドルを返す／受け取ります。設定したシートはタブ選択状態がそのシートだけになり、非表示のシートは拒否されます。アクティブなシートを非表示にするか削除すると、右側で最初に見えるシートが、なければ左側で最も近い見えるシートがアクティブになります。

`ws.updateView(patch)` は `SheetView` のフィールドのどれでも書き込み、`ws.getView()` はレコード全体を返します。

| フィールド | 意味 |
| --- | --- |
| `topLeft`、`paneTopLeft` | スクロール起点。どちらも `CellAddress` か A1 のセル。 |
| `splitXTwips`、`splitYTwips` | ツイップ単位の分割位置。 |
| `freezeRows`、`freezeCols` | 固定。 |
| `show*` フラグ、`zoomPct`、`viewMode`、`rightToLeft`、`tabSelected`、`visibility` | そのほかのビューのフィールド。 |

新しいワークブックの最初のシートは `tabSelected: true` です。固定と分割は排他で、両方を設定するパッチは `TypeError` になります。分割は固定を置き換え、固定も分割を置き換え、`0` でどちらも解除します。パッチはマージ後の状態に対して検査してから書き込みます。エンジンが途中で失敗を報告した場合は、すでに適用したフィールドが残ります。

`ws.getSelection()` / `ws.setSelection({ active, ranges? })` はアクティブなペインの選択範囲を扱います。`active` は `CellAddress` か A1 のセルで、`ranges` は空にも省略にもできます。

`ws.setRowCollapsed()` と `ws.setColumnCollapsed()` は、`listRowOverrides()` と `listColumnOverrides()` が報告するアウトラインの `collapsed` フラグを設定します。アウトラインレベルが 7 を超えると `StatusCode.InvalidArgument` で失敗します。

`ws.addDataTable(input)`、`ws.getDataTable(row, col)`、`ws.removeDataTable(row, col)`（A1 文字列も受け付けます）は What-If のデータテーブル（`<f t="dataTable">`）を管理します。`recalc()` は、1 変数（列入力または行入力）と 2 変数のテーブルを、各値を入力セルに代入し、それを読むセルを再計算して、入力を元に戻す方法で埋めます。

結果セルへの書き込みは失敗し、テーブルやそのヘッダー行・列を横切る行・列の挿入と削除も `StatusCode.PreconditionFailed` で失敗します。

`addDataTable` は、次の場合に `StatusCode.DataTableInvalid`（8005）で失敗します。

- 入力セルが指定されていない
- 入力セルが結果範囲の内側にある
- 範囲がほかのテーブルと重なる

`ws.listShapes()`、`ws.addShape()`、`shape.update()`、`ws.removeDrawing()` は、シートの描画にある図形、テキストボックス、コネクタ、グループを扱います。更新は指定したフィールドだけを書き換え、図形の XML の残りは保ちます。レコードで表現できない図形は、`fill` か `line` の `other: true`、または空のフィールドで列挙され、保存してもそのまま通過します。

`ws.listSparklineGroups()`、`ws.addSparklineGroup()`、`ws.updateSparklineGroup()`、`ws.removeSparklineGroup()` は、シートの `x14:sparklineGroups` を管理します。グループは `SparklineGroupId`（`addSparklineGroup()` が返します）か位置で指定します。更新ではレコードの外側にある属性と子要素を保ちます。spec の `sparklines` 配列を渡すと保存済みのスパークラインを置き換え、省略すると保たれます。

`ws.listSlicers()`、`ws.addSlicer(table, column, spec)`、`slicer.update()`、`ws.removeDrawing()` はテーブルのスライサーを管理します。`table` は `TableRef`（インデックスまたは `displayName`）で、テーブルは別のシートにあってもかまいません。追加するとスライサーのパーツ、キャッシュ、拡張エントリ、定義名、描画フレームが作られます。スライサーを削除すると、ほかのスライサーが使っていなければキャッシュも削除されます。テーブルやシートを削除すると、それに結び付いたスライサーも削除されます。ピボットキャッシュに対するスライサーはそのまま通過し、列挙されません。

`wb.getWorkbookProtection()` / `wb.setWorkbookProtection()` は `<workbookProtection>` を読み書きし、`ws.listProtectedRanges()`、`ws.addProtectedRange()`、`ws.updateProtectedRange()`、`ws.removeProtectedRange()` はシートの `<protectedRange>` を管理します。パスワードのハッシュは、ホストが計算した値のまま保存します。どちらの保護もセルの編集では強制されません。

`ws.listTables()` はシートの `Table` ハンドルを返し、`table.getProperties()` はテーブルの名前、範囲、`headerRow` と `totalsRow` のフラグ、列を読み取ります。スタイル名とストライプの切り替えは `table.getStyleOptions()` で読み取ります。配列内の位置がシート内のテーブルインデックスで、`ws.table` と `ws.removeTable` は、このインデックス、テーブル名、ハンドルのいずれかを受け取ります。どのシートのテーブルでも `wb.table(name)` で取得できます。`table.update`、`rename`、`renameColumn`、テーブル AutoFilter のメソッドはハンドルのメンバーです。

`table.update({ columns })` は、キー `totalsRowFunction`、`totalsRowLabel`、`totalsRowFormula`、`calculatedFormula` を持つ `i` 番目の要素で `i` 番目の列を変更します。集計行が表示されている間は、そのセルも合わせて書き込まれます。拒否された要素は、その番号とフィールドがメッセージに入ります（`Table.update patch.columns[1].totalsRowFunction must be a number`）。テーブルの列数より長い `columns` 配列は `IndexOutOfRange` です。

`table.insertRows(first?, last?)` と `insertColumns(first?, last?)` は、次の引数を拒否します。

| 引数 | 結果 |
| --- | --- |
| 負の `first` や数を超える `first` | `IndexOutOfRange` |
| `first` より小さい `last` やグリッドの外の `last` | `InvalidArgument` |
| `first` のない `last` | `TypeError` |

`wb.getTableStyle()`、`setTableStyle()`、`removeTableStyle()`、`getTableStyleDefaults()`、`updateTableStyleDefaults()` は、カスタムの `<tableStyles>` と、テーブル・ピボットテーブルの既定スタイル名を管理します。スタイルを削除すると、それを使っていたテーブルとピボットテーブルは、スタイルの `table` / `pivot` フラグが許す範囲で既定のテーブルスタイル・ピボットテーブルスタイルに切り替わります。`pivot.getStyleOptions()` / `pivot.updateStyleOptions(patch)` はピボットテーブルのスタイルを読み書きします。

`wb.setDefinedName({ name, formula, scope?, comment?, hidden? })`（`scope` は `SheetRef` で、省略か `null` ならワークブックスコープ）は、同じスコープに同名の定義名がなければ追加し、あればすべての属性を置き換えます。そのため `comment` や `hidden` を省略すると既定値に戻ります。

`ws.setHyperlink(link)` は、`range` が必須の `HyperlinkInput` を受け取ります。`range` は `CellRect` か A1 の範囲で、1 セルなら `'B2'` です。範囲がちょうど一致するリンクはその場で置き換え、それ以外は末尾に追加します。重なり合うリンクは共存します。`ws.getHyperlink(cell)` はそのセルを含むリンクのうち最も早く追加されたものを読み、`ws.removeHyperlink(range)` は範囲と交わるリンクをすべて、それぞれ丸ごと削除します（交わるリンクがなければ `StatusCode.NotFound`）。

設定すると、範囲のすべてのセルに Excel の「ハイパーリンク」セルスタイルが付きます。フォントは標準のフォントに下線とテーマ色 10 を付けたものに置き換わり、塗りつぶし、表示形式、罫線、配置、保護はそのまま残ります。左上のセルが空なら、`display`、なければ格納したリンク先、なければ `location` を文字列として書き込みます。

`removeHyperlink` と `clearHyperlinks` は、削除したリンクの範囲のすべてのセルを書式 0 に戻します。残っているリンクが覆うセルも戻ります。書式を付ける範囲が 134,217,728 セルを超え、列全体でも行全体でもない場合は `StatusCode.SecurityResourceLimit` で失敗し、何も変わりません。

リンク先は Excel と同じ形で格納します。http、https、ftp の URL はスキームとホストを小文字にし、空のパスを `/` にします。ローカルのパスは `file:///` の URL になり、相対パスは `wb.getLocation()` のフォルダーを基準に解決します。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setHyperlink({ target: 'https://example.com/a', range: 'A1' })
ws.setHyperlink({ target: 'https://example.com/b', range: 'A1:B1' })
ws.setHyperlink({ target: 'https://example.com/c', range: 'A1' })
console.log(ws.listHyperlinks().map((h) => h.target)) // [ 'https://example.com/c', 'https://example.com/b' ]
console.log(ws.getHyperlink('B1').target) // https://example.com/b
console.log(ws.getValue('A1')) // https://example.com/a
ws.removeHyperlink('B1')
console.log(ws.listHyperlinks().map((h) => h.target)) // [ 'https://example.com/c' ]
console.log(ws.ooxml.getCellXfIndex('A1')) // 0
```

`ws.removeHyperlinkAt(hyperlinkIndex)` と `ws.insertHyperlinkAt(hyperlinkIndex, link)` は、`ws.listHyperlinks()` での位置で 1 つのリンクを指定します。`hyperlinkIndex` がリストの長さと等しければ末尾に追加します。この 2 つはリストだけを編集します。セルの文字列も書式も書き込まず戻さず、挿入するリンク先はそのまま格納します。組み合わせると、リストの編集を失うものなく元に戻せます。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setHyperlink({ target: 'https://Example.COM', range: 'A1' })
ws.insertHyperlinkAt(0, { target: 'https://Example.COM', range: 'C1' })
console.log(ws.listHyperlinks().map((h) => h.target)) // [ 'https://Example.COM', 'https://example.com/' ]
console.log(ws.getValue('C1'), ws.ooxml.getCellXfIndex('C1')) // null null
ws.removeHyperlinkAt(1)
console.log(ws.listHyperlinks().length, ws.ooxml.getCellXfIndex('A1')) // 1 1
```

`ws.getCommentVisible()` / `ws.setCommentVisible()` は、従来のメモを常時表示するかどうかを読み書きします。`ws.getCellShowPhonetic()` / `ws.setCellShowPhonetic()` はセルごとの「ふりがなの表示」フラグを読み書きします。保存ファイルに記録されるのは定数と空白セルだけで、数式セルには記録されません。

`ws.listShowPhoneticCells(range?)` は、フラグが立っている格納済みのセルを行優先の順に `CellAddress` で列挙します。フラグだけを持つ空白セルも含みます。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setText('A1', '東京')
ws.setCellShowPhonetic('A1', true)
ws.setCellShowPhonetic('C3', true)
console.log(ws.listShowPhoneticCells()) // [ { row: 0, col: 0 }, { row: 2, col: 2 } ]
console.log(ws.listCells().length) // 1
```

`SheetVisibility` は `Visible = 0`、`Hidden = 1`、`VeryHidden = 2` です。`ws.setVisibility(visibility)` はタブの状態全体を書き込み、`ws.getVisibility()` は 2 種類の非表示を区別します。表示中の唯一のシートを非表示にすると `StatusCode.PreconditionFailed` で失敗します。

`wb.addSheet()` と `ws.rename()` は、空の名前、UTF-16 で 31 文字を超える名前、`: \ / ? * [ ]` を含む名前、アポストロフィで始まるか終わる名前に対して `StatusCode.InvalidSheetName` で失敗します。大文字小文字を畳み込んだ結果がほかのシート名と一致する名前には、`StatusCode.AlreadyExists` で失敗します。既定を含む `win-*` プロファイルでは、大文字小文字を問わず `History` も拒否され、`mac-*` プロファイルは受け付けます。`ws.insertRows()`、`ws.deleteRows()`、`ws.insertColumns()`、`ws.deleteColumns()` は、データテーブル、従来の配列ブロック、ピボットテーブルを横切る場合と、それらやテーブルをグリッドの端の外へ押し出す場合に、`StatusCode.PreconditionFailed` で失敗します。

ワークシートの印刷設定は `ws.updatePageSetup()`、`ws.updatePageMargins()`、`ws.updatePrintOptions()`、`ws.updateHeaderFooter()`、`ws.setPrintArea()`、`ws.setPrintTitles()`、`ws.setRowBreak()`、`ws.setColumnBreak()` で組み立てます。`setPrintTitles({ rows, columns })` は軸ごとに `Span` か `'1:2'` のような A1 文字列を受け取り、`null` で印刷タイトルを削除します。`setRowBreak(row, input)` と `setColumnBreak(col, input)` はその位置の改ページを置き換え、`null` で削除します。`*Xml` の getter と setter は、モデル化されていない断片を読み書きし、`null` を渡すとその断片を削除します。ヘッダー／フッターの入力はデコード済みの Excel のセクション文字列を使うため、アンパサンドそのものは `&&` と書きます。

`ws.ooxml.setRangeXfIndex(range, xfIndex)` は、両端を含む 134,217,728 セルまでの矩形に 1 つのセルスタイル XF インデックスを適用します。それより大きく、行全体でも列全体でもない矩形は `StatusCode.SecurityResourceLimit` で失敗し、何も変わりません。セル XF の表を超える `xfIndex` は先に検査され、`StatusCode.IndexOutOfRange` になります。行全体や列全体は行・列の書式として書き込み、セルを増やしません。そのため `getCellXfIndex` はそこで `null` を返し、実際のスタイルは行や列の書式に従います。

`ws.ooxml.listCellXfIndices(range?)` は、セルの XF が 0 以外の格納済みセルを行優先の順に `XfCell` で列挙します。`getUsedRange()` と `listCells()` が含めない、使用範囲の外にある書式だけのセルも見つかります。「ふりがなの表示」フラグだけを持つ空白セルは、`ws.listShowPhoneticCells()` で列挙します。セル数の上限はないので、大きな矩形に書式を付けたシートは範囲ごとに読んでください。

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setNumber('A1', 1)
ws.updateCellFormat('C5', { font: { bold: true } })
console.log(ws.getUsedRange()) // { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }
console.log(ws.ooxml.listCellXfIndices()) // [ { row: 4, col: 2, xfIndex: 1 } ]
```

行と列のスタイル、`ws.ooxml.resetCellXfIndex()` と `ws.ooxml.setCellXfIndex(..., 0)` の違い、`ws.ooxml.getRangeXfBases()` / `ws.ooxml.getRangeXfBasesExcluding(range, excluded)` → `ws.ooxml.remapRangeXfs(range, mapping)` による属性だけの編集と、`ws.ooxml.snapshotRangeXfs()` / `ws.ooxml.restoreRangeXfs()` による元に戻す用の記録は [書式とワークブック設定](/ja/workbook/styles) に記載があります。`ws.ooxml.getEffectiveStyle().source` は、スタイルが `Cell`、`Row`、`Column`、`Default` のどれ由来かを報告します。

`ws.setFormula()` は、セルを変更する前に数式全体を検証します。不正な数式は、パーサーの `code` と `parseError` を持つ `FormulonError`（[数式の構文エラー](#parse-errors) を参照）を送出し、既存の数式、キャッシュ値、依存エッジはそのまま残ります。XLSX や XLSB ファイルにすでに保存されている不正な数式はファイル上のテキストとして保たれ、再計算後のセルは `#NAME?` エラー値になります。アドホックな `formulon.evaluateFormula()` の経路も、解析できないテキストには同じエラーを送出します。

`ws.getCellsInRange(range, { cursor, limit })` は、行優先の順序で `{ cells, nextCursor }` を返します。各 `RangeCell` は `row`、`col`、`formula`、`value`（ネイティブ値）、`kind` を持ちます。最初のページは `cursor` を省略し、`nextCursor` が `null` になるまで返された値を渡します。`limit` を省略するか `0` にすると、上限の 65,536 セルになります。第 2 引数は `PageOptions` オブジェクトで、`cursor` や `limit` を位置引数で渡すと `TypeError` を送出します。数式セル、空白でない値、スピル先のセルは含まれ、書式だけの空白セルは含まれません。`ws.getInvalidCells({ cursor, limit })` も同じオプションを取ります。

寸法のメソッドは、96 DPI の画面モデルに `GeometryMode.Display` を、ページ分割モデル（Windows のプロファイルでは DPI に依存しないモデル、Mac のプロファイルでは画面のモデル）に `GeometryMode.Print` を使います。表示系のメソッドは、無効な日付シリアルのように値が書式で表現できる範囲を超える場合に `########` とともに `DisplayStatus.Overflow` を、書式コードが不正な場合に `DisplayStatus.InvalidFormat` を返します。後者は標準の表示にフォールバックします。

`wb.setCellStyle(record)` は名前付きセルスタイルを追加または置換します。JavaScript のレコードは `{ name, styleXfIndex?, builtinId?, outlineLevel?, hidden?, customBuiltin? }` で、省略したフィールドは `styleXfIndex: 0`、`null` の `builtinId`（カスタムスタイル）、`outlineLevel: 0`、2 つのフラグは `false` になります。`styleXfIndex` が指すのはセルごとの `cellXfs` ではなく、名前付きスタイルの `cellStyleXfs` テーブルです。

`wb.getThemeFonts()` はテーマの 4 つの書体を返します。`wb.getThemeScriptFont({ scheme, script })` は 1 つのスクリプトのエントリを読み、`wb.setThemeScriptFont({ scheme, script, typeface })` は 1 つを変更または追加します。既定値と `Jpan` のフォールバック規則は [表示とレイアウト](/ja/workbook/presentation) に記載があります。

`cache.addFieldSharedItem(fieldIndex, value)` はキャッシュフィールドに共有項目を追加し、`pivot.addFieldItem(fieldIndex, { cacheIndex }, { visible })` は、手動フィルター項目をその共有項目インデックスで指定します。空白のピボットメンバーを特定できるのはインデックスによる形式だけです。`pivot.addFieldItem()` に空の名前を渡してもテキスト一致になるため、空白メンバーは特定できません。解決できないインデックスは受け付けられますが、何もフィルターしません。

軸に置いたフィールドはその時点で項目を並べるので、並んでいる項目に `addFieldItem` を呼ぶと `StatusCode.AlreadyExists` を投げます。並んでいる項目は `pivot.updateFieldItem(fieldIndex, itemIndex, { visible: false })` で隠します。並べ替えが `Manual` のフィールドは、`clearFieldItems(fieldIndex)` のあとに `addFieldItem` を呼んだ順に並びます。

入力規則の入力では、`allowBlank` を省略すると `false` になります。空のセルを許可するには `allowBlank: true` を渡してください。

AutoFilter の条件は、行の表示状態とは別に保存されます。一致するセルは `ws.evaluateAutoFilter()` で調べ、非表示の行は `ws.applyAutoFilter()` で更新します。`ws.clearAutoFilterCriteria()` は AutoFilter の範囲を残したまま条件を削除します。`ws.validateValue()` は提案された値を保存せずに検証し、`ws.getInvalidCells()` は既存の違反を列挙します。

`formulon.getImageInfo(bytes)` は、ワークブックに触れずに PNG、JPEG、GIF、BMP の寸法を読み取ります。`ws.listDrawings()` はアンカー付きオブジェクトを `Drawing` ハンドルとして文書順に返します。`picture.getProperties()` は画像のバイト列をコピーし、`ws.addPicture()` は既存の描画内容を保ち、`ws.removeDrawing()` は画像、グラフ、図形、スライサーのフレームを削除して、ほかのオブジェクトが参照していなければメディアも解放します。グラフのメソッドは [グラフ](/ja/workbook/charts) に記載があります。スレッドコメントのメソッドは返信を含み、ユーザーのリストは `wb.listPeople()` などで管理します。コメントやメンションが参照しているユーザーの削除は失敗します。

`ws.getPagination()` は、解決済みの印刷レイアウトを 1 つの `Pagination` オブジェクトで返します。`printArea`、`rowBreaks`、`columnBreaks`、`pageCount`、`paper`、`margins`、`printable`、`scalePct`、`pageOrder`、`printTitles`、`pages` を持ちます。`rowBreaks` と `columnBreaks` の各要素は `manual` を持ち、ユーザーが置いた改ページなら `true` です。`paper` はポイント単位の寸法、向き、保存された用紙コードが既知だったかどうかを報告します。`pages` は物理ページを印刷順に並べます。印刷範囲が宣言されていない場合、`printArea` は空のままで、ページ分割は使用範囲にフォールバックします（`ws.getPrintArea()` は `null` を返します）。手動改ページの配列は、改ページの配列と並行します。

`ws.evaluateFormula` と `ws.evaluateCfFormula` は、既存のワークブックに対して数式テキストを **変更せず、依存グラフにも参加せずに** 評価します。ローカルおよび他シートの参照、定義名、`ROW()` / `COLUMN()` の基準位置を解決します。条件付き書式の評価では、ルールのアンカーからの相対参照のずらしと、Excel と同じ述語の型変換も適用し、`evaluateCfFormula` は `boolean` を返します。

1×1 の結果はスカラー、それ以外の形は 2 次元配列のネイティブ値で返ります。`evaluateTypedFormula` はタグ付きの `Value` を返し、配列は `ArrayValue` になります。

アンカーのセル自身を読む数式は、Excel の Evaluate と同じく、どの計算モードでもそのセルの現在の値を読みます。循環参照にはなりません。

`ws.evaluateFormulaArray` は `ws.evaluateFormula` の配列全体版です。同じ読み取り専用の解決規則で、依存グラフには参加しませんが、常に結果全体をネイティブ値の行（`NativeValue[][]`。スカラーは 1×1 の配列）として返します。`evaluateTypedFormulaArray` はタグ付きの `Value` の行を返します。範囲を表す定義名は `Array` 値として評価され、スピル先のセルは `listCells()` で列挙されます。

次の図は、同じワークブックを通る 3 つの経路を対比しています。

<DiagramFlow label="変更する経路: setFormula から recalc" :steps="[
  { label: 'ws.setFormula()', note: '数式をセルに書き込む' },
  { label: 'wb.recalc()', note: '依存グラフに参加し依存先も再計算' }
]" caption="ワークブックに書き込み、依存グラフに参加するのは変更する経路だけです。" />

<DiagramFlow label="読み取り専用の経路: ws.evaluateFormula" :steps="[
  { label: 'ws.evaluateFormula()', note: '読み取り専用で参照・定義名を解決' },
  { label: 'ネイティブ値', note: '1×1 ならスカラー・それ以外は 2 次元配列' }
]" caption="1×1 の結果はスカラーで返り、=SEQUENCE(3) は 3 行で返ります。" />

<DiagramFlow label="配列全体の経路: ws.evaluateFormulaArray" :steps="[
  { label: 'ws.evaluateFormulaArray()', note: '同じ読み取り専用の解決規則' },
  { label: '値の行', note: '常に 2 次元・スカラーは 1×1' }
]" caption="配列呼び出しは結果全体を行として返します。スカラーは 1×1 の配列になります。" />

## 次に読むもの

- [ワークブックの流れ](/ja/workbook/lifecycle) ─ エンジン側のフロー
- [シート・セル・構造](/ja/workbook/operations) ─ シート / セル / 構造
- [表示とレイアウト](/ja/workbook/presentation) ─ 表示文字列、テーマ、スタイル、寸法、ページ分割
- [テーブルと AutoFilter](/ja/workbook/tables-autofilter) ─ テーブルハンドル、列、スタイル、AutoFilter の範囲
- [フィルターと入力規則](/ja/workbook/filters-validation) ─ AutoFilter と候補値の検証
- [コメントとメモ](/ja/workbook/comments) ─ スレッドコメント、人物、メモ
- [画像と描画](/ja/workbook/images) ─ 描画オブジェクト、画像のアンカー、セル内の画像
- [図形](/ja/workbook/shapes) ─ 図形、テキストボックス、コネクタ
- [スライサー](/ja/workbook/slicers) ─ テーブルスライサー
- [スパークライン](/ja/workbook/sparklines) ─ スパークライングループ
- [動的配列](/ja/workbook/dynamic-arrays) ─ 上記で触れたスピルの挙動
- [エラーモデル](/ja/compatibility/errors) ─ 各エラーコードの意味
- [ファイル形式サポート](/ja/compatibility/file-format-support) ─ XLSB が現在どこまで往復保存できるか
