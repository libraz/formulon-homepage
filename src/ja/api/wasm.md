---
description: '@libraz/formulon の WASM モジュールのリファレンスです。createFormulon、FormulonError、Value 型、Workbook と Sheet のハンドル、各メソッドを説明します。'
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# WASM API

正式な TypeScript 宣言はパッケージ同梱の `dist/formulon.d.ts` です。このページは主要 API の要約です。

::: tip 宣言ファイルを優先する
ページとインストール済みパッケージで内容が食い違う場合、対応バージョンの `dist/formulon.d.ts` を正としてください。
:::

::: info 用語: FormulonError
失敗したエンジン呼び出しが送出するエラーです。`code` は `StatusCode`、`message` は人間向けの説明文、`context` は `key=value` 形式の文字列です。`#DIV/0!` などの Excel のセルエラーは送出されず、`kind = ValueKind.Error` の `Value` として返ります。
:::

## モジュール {#module}

```ts
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const value = formulon.evaluateFormula('=SUM(1,2,3)')
if (value.kind === formulon.ValueKind.Number) console.log(value.number) // 6
```

`@libraz/formulon` は単一スレッドの実行入口です。通常のメモリを使うため、ブラウザでオリジン間分離なしに読み込めます。`recalcParallel` でワーカーを使う場合は `@libraz/formulon/threads` を読み込んでください。この入口は付属の `@libraz/formulon/formulon_threads.wasm` を使い、ブラウザではオリジン間分離が必要です。どちらの入口も同じ API と宣言ファイルを公開します。

`createFormulon(options?)` は `locateFile(path, prefix)`、`print(msg)`、`printErr(msg)` を受け取り、それ以外のキーは無視します。バンドラが `.wasm` ファイルを別の URL から配信する場合は `locateFile` を指定します。

解決された `Formulon` オブジェクトは凍結されています。`Workbook` クラス（静的ファクトリがワークブックを作ります）、`FormulonError` クラス、すべての enum テーブル、`ErrorDisplayName` テーブル、ライブラリ関数（`evaluateFormula`、`getVersion`、`getStatusName`、`setLogMinLevel`、`setLogSink`、`toNative`、`mergeFunctionMetadata`）を持ちます。ワークブックの状態を読まない関数もここにあり、`Workbook` なしで呼べます（`getFunctionMetadata`、`listFunctionNames`、`localizeFunctionName`、`canonicalizeFunctionName`、`localizeFormula`、`canonicalizeFormula`、`getLocaleFacts`、`listLocaleErrorNames`、`compareText`、`getCollationClasses`、`getImageInfo`）。enum テーブル、`ErrorDisplayName`、`FormulonError` はパッケージの名前付きエクスポートでもあります。`createFormulon()` を呼ぶたびに `Workbook` と `Sheet` のクラスが別々に作られるため、`instanceof` が成り立つのは同じ結果の中だけです。別の結果をまたぐ場合は `constructor.name`（エラーなら `e.name === 'FormulonError'`）で比較します。

`formulon.evaluateFormula(formula)` は新規ワークブックの `Sheet1!A1` を基準に読み取り専用で評価し、`Value` を返します。配列の結果は左上の要素だけです。`setLogMinLevel(level)` と `setLogSink(sink)` はプロセス全体の状態を変更します。既定値の `LogLevel.Off` では何も出力しません。`sink(record: Uint8Array)` は JSON レコードを 1 件ずつ受け取り、その配列は呼び出し中だけ有効です。`null` を渡すと stderr への出力に戻ります。

`formulon.toNative(value)` と `formulon.mergeFunctionMetadata(base, entry, locale)` は、WASM の状態に触れない純粋な JavaScript のヘルパーです。`toNative` は `Value` を素の JavaScript の値に変換します（[値の種類](#value-kinds) を参照）。`mergeFunctionMetadata` は [プロファイルと数式テキスト](#profiles-and-formula-text) で説明しています。

## Workbook と Sheet のハンドル {#handles}

API は次の階層に分かれています。下の一覧に出てくる名前は、どれも呼び出し先のオブジェクトで始まります。

| オブジェクト | 取得方法 | 担当する操作 |
| --- | --- | --- |
| `formulon` | `await createFormulon()` | ライブラリ関数、状態を持たないヘルパー（関数カタログ、ロケールと数式テキスト、照合、画像情報）、enum テーブル、`Workbook` クラス |
| `wb`（`Workbook`） | `formulon.Workbook.createDefault()`、`createEmpty()`、`createForProfile(id)`、`load(bytes)` | ワークブック全体の操作: 保存、再計算と計算設定、プロファイル、シート管理、定義名、テーブル、セルスタイル、テーマ、ユーザー、ピボットキャッシュ |
| `ws`（`Sheet`） | `wb.sheet(key)`、`wb.listSheets()`、`wb.addSheet(name)`、`wb.copySheet(...)`、`wb.getActiveSheet()` | 1 枚のシートを対象にするすべての操作: セルと数式、セルの書式、読み取り専用の評価、構造編集、行と列、表示、印刷設定、結合、コメント、入力規則、条件付き書式、描画・グラフ・ピボットテーブルの取得と `add*` / `remove*` / `list*` |
| `table`、`pivot`、`cache`、`drawing`、`picture`、`chart`、`shape`、`slicer` | `wb.table(ref)`、`ws.pivot(ref)`、`wb.pivotCache(id)`、`ws.drawing(id)`、`ws.picture(id)`、`ws.chart(id)`、`ws.shape(id)`、`ws.slicer(id)`、各 `list*`、各 `add*` が返すオブジェクト | 1 つのテーブル、ピボット、ピボットキャッシュ、描画オブジェクトに対する操作すべて。[ハンドルクラス](#handle-classes) を参照 |

セルとシートの操作はシート引数を取りません。`Sheet` ハンドルに対して呼び出します。行・列・各インデックスは 0 始まりです。セルを引数に取るメソッドは、`(row, col)` と A1 文字列のどちらでも受け取ります。

```ts
const wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0) // Sheet1。名前でも指定できます: wb.sheet('Sheet1')
ws.setValue('A1', 2)
ws.setValue('A2', 3)
ws.setFormula('A3', '=SUM(A1:A2)')
wb.recalc()
console.log(ws.getValue('A3')) // { kind: 1, number: 5 }
console.log(ws.getValue(2, 0), ws.name, ws.index) // 同じセルを行と列で指定
```

`wb.sheet(key)` は `SheetRef` を受け取ります。`Sheet`、0 始まりのインデックス、名前（大文字小文字を区別しない）のいずれかです。ワークブックはシートごとにハンドルを 1 つだけ保持するため、`wb.sheet(0) === wb.sheet('Sheet1')` が成り立ちます。ハンドルは `addSheet`、`copySheet`、`ws.move`、`ws.rename`、`removeSheet` の後も同じシートを指し続けます。`removeSheet` の後は、そのハンドルの `workbook` を除くすべてのメンバーが `StatusCode.NotFound` の `FormulonError` を送出します。`wb.dispose()` の後は、すべてのハンドルが `StatusCode.BindingInvalidHandle` を送出します。`Workbook` のシート管理メソッド（`removeSheet`、`setActiveSheet`）は任意の `SheetRef` を受け取ります。シートの名前変更と移動は `Sheet` ハンドルのメソッドです（`wb.sheet('Data').rename('Model')`、`wb.sheet(1).move(0)`）。

テーブル、ピボットテーブル、ピボットキャッシュ、描画オブジェクトも同じ規則に従います。`wb.table(ref)`、`ws.pivot(ref)`、`wb.pivotCache(id)`、`ws.chart(id)` などの取得はハンドルを返し、親の `add*` もハンドルを返し、オブジェクトに対する操作はハンドルのメソッドです（`ws.pivot('Sales').addField(spec)`、`ws.chart(1).setTitle('Revenue')`）。`add*`、`remove*`、`list*` は親に残ります。親はオブジェクトごとにハンドルを 1 つだけ渡すので、何度取得しても同じオブジェクトが返り、ほかのオブジェクトが追加・削除されてもハンドルは対象に追随します。オブジェクトを削除すると、ハンドルのメンバーのうち、識別用のメンバー（`workbook` または `sheet`。クラスによっては `objectId`、`kind`、`cacheId`）以外はすべて `StatusCode.NotFound` を投げます。`list*` の結果はハンドルの配列です。シリアライズするには、各要素を先に `getProperties()`（`Drawing` では `getDrawingProperties()`）に通します。

### A1 アドレスとブロックの読み書き {#a1}

セルを引数に取るメソッドは、`(row, col)` の組の代わりに A1 文字列 1 つも受け取ります（`ws.setNumber('A1', 5)`、`ws.evaluateCfFormula('B2', 'A1', '=TRUE')`）。セルの組を 2 つ取るメソッドは、両方を座標で渡すか両方を A1 で渡すかのどちらかで、混在させると `TypeError` になります。シート名の接頭辞が付いた文字列、1 セルを期待する位置の範囲、アドレスではない文字列（`'Sheet1!A1'`、`'A1:B2'`、`''`、`'R1C1'`）は `StatusCode.InvalidArgument` の `FormulonError` を送出します。`$A$1`、小文字、先頭のゼロ付き（`'A01'`）は受け付けます。矩形の引数は `CellRect` に加えて `'A1:B2'` も受け取り、`'A1'` のような 1 セルは 1×1 の矩形として扱います。

`ws.getValues(range)` はブロックを `Value` の行として読み、空のセルは `Blank`、スピルした値も含みます。4,194,304 セルを超える範囲は `InvalidArgument` です。`ws.setValues(a1, values)`（または `setValues(row, col, values)`）は、`number | string | boolean | null | Value` の長方形の配列を `setValue` と同じ規則で書き込みます。`null` は空白、`=` で始まるテキストはテキストのままです。最初のセルを書く前に、すべての要素と形を検証します。データテーブルと重なるなど、エンジン自身が途中で拒否した書き込みでは、それまでに書いたセルが残ります。

```ts
ws.setValues('A1', [[1, 'x'], [true, null]])
console.log(ws.getValues('A1:B2').map((row) => row.map((v) => v.kind)))
// [ [ 1, 3 ], [ 2, 0 ] ]  (Number, Text / Bool, Blank)
```

`ws.listCells(range?)` は、値を持つセルだけを `RangeCell[]` で返します。対象はシート全体か、指定した範囲です。

### 再計算と読み取り {#dirty}

再計算は明示的なままです。読み取り（`getValue`、`getValues`、`getDisplayText`）が返すのは、最後の全体 `recalc()` または `recalcParallel()` の時点の値です。`wb.hasDirtyCells()` は、それ以降に編集があれば `true` です。数式を持つワークブックは `load()` の直後から `true`、新規または値だけのワークブックは `false` を返します。`recalcViewport` は表示中のセルを計算しますが、このフラグは下げません。`NOW()` のような揮発性関数はフラグを立てません。

```ts
const wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', 1)
ws.setFormula('B1', 'A1+1')
console.log(wb.hasDirtyCells()) // true
wb.recalc()
console.log(wb.hasDirtyCells(), ws.getValue('B1').number) // false 2
```

### 部分更新とコレクションの列挙 {#patches}

部分更新は 1 つのパッチレコードで行います。省略したキーは値を保ち、`null` は消去できるキーを消去します。パッチを取る呼び出しは `ws.setView`、`pivot.updateField`、`pivot.updateItem`、`pivot.setStyleInfo`、`ws.setPrintOptions`、`ws.setHeaderFooter`、`chart.setLegend`、`ws.setCellFormat` と、従来からある `setIterative`、`pivot.setOptions`、`cache.setOptions`、`setFormatDefaults`、`chart.setDisplay` です。パッチの型にないキーは `TypeError` になり、消去の状態がないキーへの `null` も `TypeError` です。

```ts
ws.setView({ zoomScale: 125, showGridLines: false }) // ほかのビューのフィールドは値を保ちます
ws.setView({ freezeRows: 1 }) // freezeCols は現在の値のままです
```

コレクションは `list*` メソッド 1 つで読み、毎回新しい配列を返します。`listFonts()`、`listFills()`、`listBorders()`、`listCellXfs()`、`listCellStyleXfs()`、`listDxfs()`、`ws.listPivots()`（ハンドル）、`pivot.listFieldItems(field)`、`cache.listFields()`、`cache.listFieldSharedItems(field)`、`ws.listCells()` です。件数の getter で残るのは `cache.getRecordCount` だけです。`getFont(index)` のような要素の getter は残ります。

テーブル、ピボット、条件付き書式のルール、保護範囲は、番号でも名前でも指定できます（`TableRef`、`PivotRef`、`CfRuleRef`、`ProtectedRangeRef`）。`ws.removePivot('Pivot1')`、`wb.removeTable('Sales')` のように書きます。テーブルは `displayName`、条件付き書式のルールは id で照合します。数字に見える文字列も名前として扱い、boolean は `TypeError` です。最初に一致したものが使われ、一致がなければ `StatusCode.NotFound` の `FormulonError`、範囲外の番号は `IndexOutOfRange` です。名前の解決は一覧をたどるため、名前でループして大量に削除すると 2 乗の時間がかかります。

## エラー

完了できなかったメソッドは `FormulonError` を送出します。`StatusCode` である `code` で分岐してください。`formulon.getStatusName(code)` で名前を取得できます。

```ts
import createFormulon, { FormulonError } from '@libraz/formulon'

const formulon = await createFormulon()
try {
  formulon.Workbook.load(new Uint8Array(0))
} catch (e) {
  if (e instanceof FormulonError) {
    console.log(e.code === formulon.StatusCode.InvalidArgument) // true
    console.log(formulon.getStatusName(e.code), e.message)
  }
}
```

| 失敗の種類 | 送出されるもの |
| --- | --- |
| エンジンが呼び出しを拒否した（空または破損したバイト列、解析できない数式、不明なプロファイル ID） | 対応する `StatusCode` の `FormulonError` |
| `dispose()` の後、または削除したシートのハンドルの使用 | `StatusCode.BindingInvalidHandle` または `StatusCode.NotFound` の `FormulonError` |
| 引数の欠落、型の誤り、オブジェクトが宣言された位置へのプリミティブまたは `null` | `TypeError`（エンジン呼び出しの前） |
| 有限でない値、小数、範囲外の整数 | `RangeError`（エンジン呼び出しの前） |
| 自然キーの検索で見つからなかった場合（`getDefinedName`、`getComment`、`getDataTable`、`parseReference`） | 例外ではなく `null` |
| 名前や id が何にも解決されない場合（`removeTable('Missing')`、存在しない id での `ws.removeDrawing`、`ws.chart`） | `StatusCode.NotFound` の `FormulonError` |

どちらのパッケージも、欠落した引数を `0`、`""`、`false`、空オブジェクトで補いません。したがって `ws.setNumber(0, 0)` は `TypeError` になります。Excel のセルエラーは値です。`ws.getValue('A1')` は `{ kind: ValueKind.Error, errorCode }` を返し、`ErrorDisplayName[errorCode]` でワークブックなしに `#DIV/0!` のような表記を取得できます（`ErrorDisplayName[formulon.ErrorCode.Div0]`）。未知のコードにはエントリがなく、`undefined` を読みます。

## 値の種類 {#value-kinds}

```ts
enum ValueKind {
  Blank,
  Number,
  Bool,
  Text,
  Error,
  Array,
  Ref,
  Lambda
}
```

`ws.getValue(row, col)`（`ws.getValue('A1')` でも可）、`ws.evaluateFormula(row, col, formula)`、`ws.evaluateCfFormula(...)`、`formulon.evaluateFormula(formula)` は `Value` をそのまま返します。`kind` がペイロードを判別します。数値は `value.number`、真偽値は `value.boolean`（`0` / `1` ではなく `boolean`）、テキストは `value.text`、エラーは `ErrorCode` の序数である `value.errorCode` を使います。`errorText` フィールドはありません（各コードの意味は [エラーモデル](/ja/compatibility/errors) を参照）。`Array`、`Ref`、`Lambda` の値は `Value` 上にペイロードを持ちません。ラムダの数式テキストは `ws.getLambdaText(row, col)` で読み取り、配列の内容は `ws.evaluateFormulaArray()` で取得します。`Value` を受け取るメソッドは `kind` とその種類が必要とするフィールドを読み、フィールドが欠けているか型が違う場合は `TypeError` を送出します。

`formulon.toNative(value)` は `Value` を素の JavaScript の値に変換します。空白は `null`、数値は `number`、真偽値は `boolean`、テキストは `string` です。エラー、配列、参照、ラムダの値はそのまま返り、`Value` 以外を渡すと `TypeError` を送出します。`formulon.toNative(ws.getValue('A1'))` でセルをネイティブ値として読めます。

宣言ファイルは、次の enum グループも公開します。

| 分野 | enum |
| --- | --- |
| 値とステータス | `ValueKind`、`ErrorCode`（`Null = 0`、`Div0 = 1`、… `Python = 15`、`Unknown = 16`。`Value.errorCode` の値で、`setError` の引数にも使う）、`StatusCode`（`FormulonError` の `code`） |
| 寸法と表示 | `GeometryMode`（`Display = 0`、`Print = 1`）、`DisplayStatus`（`Ok = 0`、`Overflow = 1`、`InvalidFormat = 2`） |
| AutoFilter | `FilterKind`、`FilterOperator`、`DynamicFilterType`、`SortBy`、`SortMethod`、`DateTimeGrouping` |
| 入力規則 | `ValidationErrorStyle`（`Stop = 0`、`Warning = 1`、`Information = 2`） |
| 条件付き書式 | `CfMatchKind`（`DifferentialFormat = 0`、`ColorScale = 1`、`DataBar = 2`、`IconSet = 3`） |
| テーマとスタイル | `ColorContext`、`ColorResolution`、`ThemeSource`、`EffectiveStyleSource` |
| 画像と描画 | `ImageFormat`、`DrawingObjectKind`、`AnchorKind`、`AnchorEditAs` |
| ピボットテーブル | `PivotAxis`、`PivotAggregation`、`PivotShowValuesAs`、`PivotFilterType`、`PivotFilterValueKind`、`PivotDatePeriod`、`PivotCalendar`、`PivotSortOrder`、`PivotReportLayout`、`PivotCellKind`、定数 `PIVOT_SHOW_AS_BASE_PREVIOUS` / `PIVOT_SHOW_AS_BASE_NEXT` / `PIVOT_VALUES_FIELD` |
| テキスト照合 | `CollationStrength`（`Compare = 0`、`Dynamic = 1`、`ClassicExact = 2`） |
| ワークブック状態 | `CalcMode`（ファイルに保存される設定です。エンジンが再計算するのは `recalc()` のときだけで、`AutoNoTable` ではデータテーブルを飛ばします）、`RefMode`、`SheetVisibility`、`WorkbookFormat`、`ExternalLinkKind` |
| ログ | `LogLevel`（`Debug = 0`、`Info = 1`、`Warn = 2`、`Error = 3`、`Off = 4`） |

フィルター関連の enum は対応する OOXML の序数に従います。`ImageFormat` は `Unknown` に加えて `Png`、`Jpeg`、`Gif`、`Bmp` を表します。全メンバーは宣言ファイルを参照してください。

## ワークブックのライフサイクル

```ts
const wb = formulon.Workbook.load(bytes)
try {
  wb.recalc()
  const saved = wb.save() // Uint8Array
} finally {
  wb.dispose()
}
```

ワークブックは使い終えたら `dispose()` で解放します。`dispose()` は何度呼んでも安全で、`wb.disposed` で実行済みかどうかを確認できます。明示的なリソース管理に対応したランタイムでは、`using` 宣言でも同じ解放ができます。

```ts
{
  using wb = formulon.Workbook.createDefault()
  wb.sheet(0).setText('A1', 'hello')
} // ここで wb.dispose() が実行されます
```

同じワークブックの反復計算の進捗コールバックの中や、ほかのメソッド呼び出しの実行中に `dispose()` を呼ぶと `TypeError` を送出し、ハンドルは有効なままです。

## コンテナ形式 {#container-format}

`save(format?)` は `Uint8Array` を返します。`format` の既定値は `WorkbookFormat.Xlsx` です。

```ts
enum WorkbookFormat {
  Unknown = 0,
  Xlsx = 1,
  Xlsb = 2
}

const xlsb = wb.save(formulon.WorkbookFormat.Xlsb)
```

`Workbook.load(bytes)` は別のフラグなしにどちらのコンテナも受け付けます。ローダーはファイル名ではなくパッケージのバイト列そのものから `.xlsb` か `.xlsx` かを判別するため、同じ呼び出しで両方を扱えます。空の入力は `StatusCode.InvalidArgument`、破損したアーカイブは `StatusCode.Io*` のいずれかで失敗し、`Uint8Array` でない値は `TypeError` を送出します。各コンテナで何が往復保存されるかは [ファイル形式のサポート](/ja/compatibility/file-format-support) を参照してください。

`saveWithDiagnostics(format?)` は、保存したバイト列（`bytes`）と、ライターが観測した損失・保留機能のカウンターをあわせて返します。`getDiagnostics()` はワークブックの読み込み時に記録したカウンターを返します。カウンターの対象範囲は限定的です。すべてゼロでも、文書化された損失が起きていないことを意味するだけで、パッケージをバイト単位で比較したことや、診断イベントがログに出ていないことまでは意味しません。

| 結果 | フィールド | 意味 |
| --- | --- | --- |
| `saveWithDiagnostics` | `downgradedFormulaCount` | キャッシュ値のリテラルとして出力した数式セル。XLSX では常にゼロ。 |
|  | `deferredFeatureCount` | レコードに落とし込めなかったシート機能。XLSX では常にゼロ。 |
|  | `droppedPartCount` | どちらのライターでも破棄したパススルーパーツ。 |
|  | `droppedRelationshipCount` | 参照先パーツを破棄したために破棄したリレーションシップ。`droppedPartCount` と同じ損失を指す場合があります。 |
|  | `renumberedPartCount` | ライターが割り当てたパーツ ID で出力したテーブル。XLSB では常にゼロ。 |
| `getDiagnostics` | `undecodedFormulaCount` | デコードできなかった保存済み数式。XLSB のみ。 |
|  | `undecodedDefinedNameCount` | デコードできずに読み飛ばした定義名。XLSB のみ。 |
|  | `undecodedPartCount` | コンテンツタイプを解決できなかった XLSB のパッケージパーツ。 |
|  | `skippedFeatureCount` | 参照が使えず読み飛ばした OOXML の表示オーバーレイ項目。 |
|  | `unknownContentTypeCount` | コンテンツタイプを認識できなかった OOXML のワークブックパーツ。 |

## 固定する時計

ワークブックの時計を固定していないと、`NOW()`、`TODAY()`、ピボットの相対期間フィルターはホストの時計を読みます。再計算の中で結果をそろえたいとき、またホストをまたいで再現したいときは、ワークブックを 1 つのローカル日時に固定します。

```ts
wb.setPinnedNow({ year: 2026, month: 8, day: 19, hour: 12, minute: 0, second: 0 })
const pin = wb.getPinnedNow() // CivilTime | null
wb.recalc()
wb.setPinnedNow(null) // ホストの時計に戻す
```

`getPinnedNow()` は、固定中なら `CivilTime` オブジェクトを、ホストの時計に従っているなら `null` を返します。`setPinnedNow()` は `year` を 1900〜9999、`month` を 1〜12 に対する実在の日、`hour` を 0〜23、`minute` / `second` を 0〜59 として検証します。不正なフィールドは正規化されず、`StatusCode.InvalidArgument` の `FormulonError` を送出します。値はタイムスタンプではなくローカルの日時フィールドなので、タイムゾーンの解釈はありません。固定や解除をしてもキャッシュ済みの数式の値は再計算されないため、明示的に `recalc()` を呼んでください。固定はワークブックのモデル状態で、ファイルの状態ではありません。保存しても記録されず、読み込み直したワークブックは固定されていません。

## プロファイルと数式テキスト {#profiles-and-formula-text}

新規ワークブックは `win-365-en_US` プロファイルを使います。プロファイルはワークブックの状態で、ロケールに依存する評価、数値と日付の表示、テキスト比較、ローカライズされた Excel の名前を決めます。数式の入力は英語の正規表記のままで、表示用の数式を保存する前に、テキストヘルパーで変換します。プロファイル ID はファイルに書き込まれないため、読み込み後にもう一度設定してください。カタログには 28 個の ID があり、`{mac,win}-365-{ja_JP,en_US,de_DE,fr_FR,zh_CN,ko_KR,th_TH,es_ES,es_MX,pt_BR,ru_RU,zh_TW,it_IT,nl_NL}` です。すべての `mac-*` プロファイルと `win-365-ja_JP` のロケール情報は Excel で実測した値で、残り 13 個の Windows プロファイルは推定値です。

`Workbook.createDefault()` は、Calibri 11 を含む通常の 1 シートの既定値を維持します。`Workbook.createForProfile(profileId)` は、選んだプロファイルを記録したうえで、そのプロファイルの新規ワークブック既定値を適用します。本文フォントと必要に応じた読み仮名フォント、`Normal` スタイル名と最初のシート名、セル XF の配置、読み仮名の設定、ページ余白、Mac の行高さと基本列幅です。テーマパーツは書き込まないため、作成直後のワークブックは既定の Office テーマを使うものとして読まれます。`win-*` の行・列の寸法はエンジンの既定値です。不明な ID は `StatusCode.InvalidArgument` で失敗します。

```ts
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'
const wb = formulon.Workbook.createForProfile(profile)
try {
  // 数式の保存形式は不変です。これらのヘルパーは UI 向けにテキストを整形します。
  const shown = formulon.localizeFormula('=SUM(1.5,TRUE)', profile)
  const stored = formulon.canonicalizeFormula(shown, profile)
  const facts = formulon.getLocaleFacts(profile)
  console.log(shown, stored, facts.decimalSeparator)
} finally {
  wb.dispose()
}
```

`localizeFormula()` は、関数名、リストと配列の区切り、小数点、真偽値の名前、エラー名を書き換えます。文字列、引用符付きのシート名、外部ブックの修飾子、構造化参照の角括弧はそのまま残します。`canonicalizeFormula()` は逆方向の書き換えです。どちらも純粋なテキスト変換で、数式の検証や設定はしません。評価の挙動は `setExcelProfileId()` で切り替え、`ws.setFormula()` には保存形式（英語不変）のテキストを渡してください。

`formulon.getLocaleFacts()` は、選んだプロファイルの区切り文字、真偽値の名前、日付の順序、通貨、ローカライズされたエラー名を返します。`collationMeasured` は `mac-*` プロファイルで true、`win-365-ja_JP` を含むすべての Windows プロファイルで false です。

`formulon.compareText(a, b, strength, profileId)` は `-1`、`0`、`1` を返します。`formulon.getCollationClasses(values, strength, profileId)` は `{ classIds, classCount }` を返し、入力の `Value` ごとに 1 つの連番 ID を割り当てます。ID は SORT の昇順で、その呼び出しの中でだけ意味を持ちます。各 `CollationStrength` の畳み込みとクラスの規則は [テキスト照合](/ja/compatibility/text-collation) にあります。

`formulon.getFunctionMetadata(name)` が返すのは、ロケールに依存しない構造情報（正規名、引数の個数、利用可否）だけで、人間向けのシグネチャと説明のフィールドは空です。`formulon.listFunctionNames()` はカタログを列挙し、`localizeFunctionName` と `canonicalizeFunctionName` は関数名を 1 つ変換します。ホスト独自の表示カタログは `formulon.mergeFunctionMetadata(base, entry, locale)` で統合します。BCP-47 の UI ロケールは、エンジンのプロファイル ID とは独立しています。

## 関数とメソッド {#main-workbook-methods}

参照元リビジョンの `src/wasm/formulon.d.ts` から生成した一覧です。`formulon.` で始まる名前は `createFormulon()` が返すオブジェクトのメンバー、`Workbook.` で始まる名前は `formulon.Workbook` の静的ファクトリ、`wb.` で始まる名前は `Workbook` のインスタンスメソッド、`ws.` で始まる名前は `Sheet` のインスタンスメソッド、`table.`、`pivot.`、`cache.`、`drawing.`、`picture.`、`chart.`、`shape.`、`slicer.` で始まる名前はそれぞれのハンドルクラスのメンバーです。`createFormulon` はパッケージのエクスポートです。説明列は宣言に付いたドキュメントコメントの最初の 1 文で、API 自身の英語のテキストをそのまま載せています。コメントのない宣言では空欄です。

::: info 参照元
この一覧は、ドキュメント対象 {{ reference.version }} のコアソースから生成しています。<a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">取得元のコミット</a>を固定し、WASM・Python・C の宣言を同じリビジョンで照合しています。デモは公開済みパッケージを使い、実行バージョンを別に表示します。
:::

### ライブラリ、診断、ログ {#library}

<ApiReferenceTable surface="wasm" family="library" />

### ワークブックのライフサイクルと入出力 {#lifecycle}

<ApiReferenceTable surface="wasm" family="lifecycle" />

### シートと構造 {#sheets}

<ApiReferenceTable surface="wasm" family="sheets" />

### セル {#cells}

<ApiReferenceTable surface="wasm" family="cells" />

### 再計算 {#calculation}

<ApiReferenceTable surface="wasm" family="calculation" />

### 読み取り専用の評価 {#evaluation}

<ApiReferenceTable surface="wasm" family="evaluation" />

### プロファイル、ロケール、テキスト {#profiles}

<ApiReferenceTable surface="wasm" family="profiles" />

### 定義名 {#names}

<ApiReferenceTable surface="wasm" family="names" />

### テーブル {#tables}

<ApiReferenceTable surface="wasm" family="tables" />

### 依存関係、スピル、外部リンク {#dependencies}

<ApiReferenceTable surface="wasm" family="dependencies" />

### シートの表示と保護 {#view}

<ApiReferenceTable surface="wasm" family="view" />

### 行、列、ジオメトリ {#rows-columns}

<ApiReferenceTable surface="wasm" family="rows-columns" />

### 表示テキスト {#display}

<ApiReferenceTable surface="wasm" family="display" />

### スタイル {#styles}

<ApiReferenceTable surface="wasm" family="styles" />

### テーマと色 {#themes}

<ApiReferenceTable surface="wasm" family="themes" />

### セルの結合 {#merges}

<ApiReferenceTable surface="wasm" family="merges" />

### コメントとハイパーリンク {#comments-links}

<ApiReferenceTable surface="wasm" family="comments-links" />

### スレッド形式のコメントと人物 {#threaded-comments}

<ApiReferenceTable surface="wasm" family="threaded-comments" />

### オートフィルター {#filters}

<ApiReferenceTable surface="wasm" family="filters" />

### データの入力規則 {#validation}

<ApiReferenceTable surface="wasm" family="validation" />

### 条件付き書式 {#conditional-formats}

<ApiReferenceTable surface="wasm" family="conditional-formats" />

### 画像と描画オブジェクト {#images}

<ApiReferenceTable surface="wasm" family="images" />

### グラフ {#charts}

<ApiReferenceTable surface="wasm" family="charts" />

### 印刷設定とページ分割 {#print}

<ApiReferenceTable surface="wasm" family="print" />

### ピボットテーブル {#pivots}

<ApiReferenceTable surface="wasm" family="pivots" />

### ピボットキャッシュ {#pivot-caches}

<ApiReferenceTable surface="wasm" family="pivot-caches" />

### ハンドルクラス {#handle-classes}

テーブル、ピボットテーブル、ピボットキャッシュ、描画オブジェクトは、他のオブジェクトが追加・削除されても自分の対象に付いたままのハンドルです。親には `add*`、`remove*`、`list*` と取得用のメソッドが残り、`add*` はどれもハンドルを返します。以下の名前は、そのクラスを普通に代入する変数名で始まります。`Picture`、`Chart`、`Shape`、`Slicer` は `Drawing` を継承してそのメンバーも持ち、メンバーは `Drawing` の下に 1 度だけ載せています。

#### Table {#table-handle}

<ApiReferenceTable surface="wasm" family="table" />

#### Pivot {#pivot-handle}

<ApiReferenceTable surface="wasm" family="pivot" />

#### PivotCache {#pivot-cache-handle}

<ApiReferenceTable surface="wasm" family="pivot-cache" />

#### Drawing {#drawing-handle}

<ApiReferenceTable surface="wasm" family="drawing" />

#### Picture {#picture-handle}

`Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="wasm" family="picture" />

#### Chart {#chart-handle}

`Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="wasm" family="chart" />

#### Shape {#shape-handle}

`Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="wasm" family="shape" />

#### Slicer {#slicer-handle}

`Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="wasm" family="slicer" />

## メソッドの補足 {#method-notes}

`ws.listCells(range?)` は、値を持つセルを行優先の順に `RangeCell[]` で列挙します。対象は数式セル、空でない値、スピル先のセルで、書式だけの空白セルは含みません。カーソルと上限を持つページ読みの `ws.getCellsInRange()` とは別です。詳しくは [ワークブック操作](/ja/workbook/operations)を参照してください。

`ws.setCellPhoneticRuns()` は、注釈を付けるセルテキストを UTF-16 で重ならないように順に分割した読みを受け取ります。`ws.setCellPhoneticProperties()` は、読みとは独立にフォント、かな種別、配置を変更します。値を書き込むメソッドはすべて、読みの run とそのプロパティの両方を消すため、セルのテキストを書いた後で呼んでください。

`wb.recalcParallel(threadCount)` は同期呼び出しで、`ParallelRecalcStats` を返します。既定の `@libraz/formulon` の入口ではこの呼び出しを直列に評価し、`workerThreadsStarted === 0` を報告します。`@libraz/formulon/threads` の入口ではワーカーを起動します。`0` は自動検出（最大 8 ワーカー）、`1` は呼び出しスレッドのまま、`2..8` はワーカー数の上限です。未指定、小数、有限でない値、負の値、8 を超える値は `StatusCode.InvalidArgument` で失敗します。

`wb.setIterative({ enabled, maxIterations, maxChange })` は反復計算の設定を保存し、省略したキーは現在の値を保ちます。`wb.getIterative()` は設定を `IterativeSettings` オブジェクトで返します。`maxIterations` は `[1, 32767]` に丸められ、getter は丸めた値を報告します。

`wb.setIterativeProgress(callback)` と `formulon.setLogSink(sink)` は関数か `null` を受け取ります。それ以外の値は `TypeError` を送出し、登録済みのコールバックはそのまま残ります。反復計算の進捗コールバックの中から `Workbook` のメソッドを呼ぶと、`code` が `StatusCode.GraphRecalcReentrant`（4005）の `FormulonError` を送出し、何も変更しません。

`wb.setCalcMode(mode)` は `CalcMode` を受け取ります。これはファイルに保存される設定で、エンジンが再計算するのは `recalc()` を呼んだときだけです（`Auto` でも同じです）。`AutoNoTable` のとき、`recalc()` は `wb.recalcDataTables()` を呼ぶまでデータテーブルの結果を飛ばします。`getFullPrecision()`、`getCalcOnSave()`、`getRefMode()`、`getDate1904()` は対応する `<calcPr>` と `<workbookPr>` の設定を読み、それぞれ setter があります。そのほかの `<calcPr>` 属性は再保存しても保たれます。

`wb.getActiveSheet()` / `wb.setActiveSheet(sheet)` はアクティブなタブを読み書きし、`Sheet` ハンドルを返す／受け取ります。設定したシートはタブ選択状態がそのシートだけになり、非表示のシートは拒否されます。アクティブなシートを非表示にするか削除すると、右側で最初に見えるシートが、なければ左側で最も近い見えるシートがアクティブになります。`ws.setView(patch)` は `SheetView` のフィールド（スクロール起点の `topLeftRow` / `topLeftCol` と `paneTopLeftRow` / `paneTopLeftCol`、ツイップ単位の `splitX` / `splitY`、`freezeRows` / `freezeCols`、`show*` フラグ、`zoomScale`、`viewMode`、`rightToLeft`、`tabSelected`、`visibility`）のどれでも書き込み、`ws.getView()` はレコード全体を返します。固定と分割は排他で、両方を設定するパッチは `TypeError` になります。分割は固定を置き換え、固定も分割を置き換え、`0` でどちらも解除します。パッチはマージ後の状態に対して検査してから書き込みます。エンジンが途中で失敗を報告した場合は、すでに適用したフィールドが残ります。`ws.getSelection()` / `ws.setSelection()` はアクティブなペインの選択範囲を扱います。

`ws.setRowCollapsed()` と `ws.setColumnCollapsed()` は、`listRowOverrides()` と `listColumnOverrides()` が報告するアウトラインの `collapsed` フラグを設定します。アウトラインレベルが 7 を超えると `StatusCode.InvalidArgument` で失敗します。

`ws.addDataTable(spec)`、`ws.getDataTable(row, col)`、`ws.removeDataTable(row, col)`（A1 文字列も受け付けます）は What-If のデータテーブル（`<f t="dataTable">`）を管理します。`recalc()` は、1 変数（列入力または行入力）と 2 変数のテーブルを、各値を入力セルに代入し、それを読むセルを再計算して、入力を元に戻す方法で埋めます。結果セルへの書き込みは失敗し、テーブルやそのヘッダー行・列を横切る行・列の挿入と削除も `StatusCode.PreconditionFailed` で失敗します。`addDataTable` は、入力セルが指定されていない場合、入力セルが結果範囲の内側にある場合、範囲がほかのテーブルと重なる場合に、`StatusCode.DataTableInvalid`（8005）で失敗します。

`ws.listShapes()`、`ws.addShape()`、`shape.update()`、`ws.removeDrawing()` は、シートの描画にある図形、テキストボックス、コネクタ、グループを扱います。更新は指定したフィールドだけを書き換え、図形の XML の残りは保ちます。レコードで表現できない図形は `ShapePaint.Other` または空のフィールドで列挙され、保存してもそのまま通過します。

`ws.listSparklineGroups()`、`ws.addSparklineGroup()`、`ws.updateSparklineGroup()`、`ws.removeSparklineGroup()` は、シートの `x14:sparklineGroups` を管理します。更新ではレコードの外側にある属性と子要素を保ちます。spec の `sparklines` 配列を渡すと保存済みのスパークラインを置き換え、省略すると保たれます。

`ws.listSlicers()`、`ws.addSlicer(table, column, spec)`、`slicer.update()`、`ws.removeDrawing()` はテーブルのスライサーを管理します。`table` は `TableRef`（インデックスまたは `displayName`）で、テーブルは別のシートにあってもかまいません。追加するとスライサーのパーツ、キャッシュ、拡張エントリ、定義名、描画フレームが作られます。スライサーを削除すると、ほかのスライサーが使っていなければキャッシュも削除されます。テーブルやシートを削除すると、それに結び付いたスライサーも削除されます。ピボットキャッシュに対するスライサーはそのまま通過し、列挙されません。

`wb.getWorkbookProtection()` / `wb.setWorkbookProtection()` は `<workbookProtection>` を読み書きし、`ws.listProtectedRanges()`、`ws.addProtectedRange()`、`ws.updateProtectedRange()`、`ws.removeProtectedRange()` はシートの `<protectedRange>` を管理します。パスワードのハッシュは、ホストが計算した値のまま保存します。どちらの保護もセルの編集では強制されません。

`wb.listTables()` は `Table` ハンドルを返し、`table.getProperties()` は、テーブルのスタイル名とストライプの切り替え、ヘッダー行と集計行の行数、列を読み取ります。配列内の位置がワークブック全体のテーブルインデックスで、`wb.table`、`wb.removeTable`、`ws.addSlicer` は、このインデックスかテーブルの `displayName` を受け取ります。`table.update`、`renameColumn`、`setColumnTotals`、テーブル AutoFilter のメソッドはハンドルのメンバーです。`table.setColumnTotals(column, totals)` は 1 列の集計関数とラベルを設定します。集計行が表示されている間は、そのセルも合わせて書き込まれます。`wb.getTableStyle()`、`setTableStyle()`、`removeTableStyle()`、`getTableStyleDefaults()`、`setTableStyleDefaults()` は、カスタムの `<tableStyles>` と、テーブル・ピボットテーブルの既定スタイル名を管理します。`pivot.getStyleInfo()` / `pivot.setStyleInfo(patch)` はピボットテーブルのスタイルを読み書きします。`wb.setDefinedName({ name, formula, localSheetId?, comment?, hidden? })` は、同じスコープに同名の定義名がなければ追加し、あればすべての属性を置き換えます。そのため `comment` や `hidden` を省略すると既定値に戻ります。

`ws.getCommentVisible()` / `ws.setCommentVisible()` は、従来のメモを常時表示するかどうかを読み書きします。`ws.getCellShowPhonetic()` / `ws.setCellShowPhonetic()` はセルごとの「ふりがなの表示」フラグを読み書きします。保存ファイルに記録されるのは定数と空白セルだけで、数式セルには記録されません。

`SheetVisibility` は `Visible = 0`、`Hidden = 1`、`VeryHidden = 2` です。`ws.setView({ visibility })` はタブの状態全体を書き込み、`ws.getView().visibility` は 2 種類の非表示を区別します。表示中の唯一のシートを非表示にすると `StatusCode.InvalidArgument` で失敗します。

`wb.addSheet()` と `ws.rename()` は、空の名前、UTF-16 で 31 文字を超える名前、`: \ / ? * [ ]` を含む名前、アポストロフィで始まるか終わる名前、大文字小文字を畳み込んだ結果がほかのシート名と一致する名前に対して `StatusCode.InvalidSheetName` で失敗します。既定を含む `win-*` プロファイルでは、大文字小文字を問わず `History` も拒否され、`mac-*` プロファイルは受け付けます。`ws.insertRows()`、`ws.deleteRows()`、`ws.insertColumns()`、`ws.deleteColumns()` は、データテーブル、従来の配列ブロック、ピボットテーブルを横切る場合と、それらやテーブルをグリッドの端の外へ押し出す場合に、`StatusCode.PreconditionFailed` で失敗します。

ワークシートの印刷設定は `ws.setPageSetup()`、`ws.setPageMargins()`、`ws.setPrintOptions()`、`ws.setHeaderFooter()`、`ws.setPrintArea()`、`ws.setPrintTitles()`、`ws.addRowBreak()`、`ws.addColumnBreak()` で組み立てます。`*Xml` の getter と setter は、モデル化されていない断片を読み書きし、`null` を渡すとその断片を削除します。ヘッダー／フッターの入力はデコード済みの Excel のセクション文字列を使うため、アンパサンドそのものは `&&` と書きます。

`ws.setRangeXfIndex(range, xfIndex)` は、両端を含む矩形に 1 つのセルスタイル XF インデックスを適用し、存在しないセルを書式だけの空白セルとして作ります。

行と列のスタイル、`ws.clearCellXfIndex()` と `ws.setCellXfIndex(..., 0)` の違い、`ws.getRangeStyleBases()` → `ws.remapRangeStyle()` による属性だけの編集と、`ws.snapshotRangeStyle()` / `ws.restoreRangeStyle()` による元に戻す用の記録は [ワークブック操作](/ja/workbook/operations) に記載があります。`ws.getEffectiveStyle().source` は、スタイルが `Cell`、`Row`、`Column`、`Default` のどれ由来かを報告します。

`ws.setFormula()` は、セルを変更する前に数式全体を検証します。不正な数式は `StatusCode.ParserUnexpectedToken` の `FormulonError` を送出し、既存の数式、キャッシュ値、依存エッジはそのまま残ります。XLSX や XLSB ファイルにすでに保存されている不正な数式はファイル上のテキストとして保たれ、再計算後のセルは `#NAME?` エラー値になります。アドホックな `formulon.evaluateFormula()` の経路は入力の扱いが異なり、不正なテキストでも `#NAME?` をセルの値として返します。

`ws.getCellsInRange(range, cursor?, limit?)` は、行優先の順序で `{ cells, nextCursor }` を返します。各 `RangeCell` は `row`、`col`、`formula`、`value` を持ちます。最初のページは `cursor` を省略し、`nextCursor` が `null` になるまで返された値を渡します。`limit` を省略するか `0` にすると、上限の 65,536 セルになります。数式セル、空白でない値、スピル先のセルは含まれ、書式だけの空白セルは含まれません。`ws.getInvalidCells()` も同じカーソルと上限の規則です。

寸法のメソッドは、96 DPI の画面モデルに `GeometryMode.Display` を、DPI に依存しないページ分割モデルに `GeometryMode.Print` を使います。表示系のメソッドは、無効な日付シリアルのように値が書式で表現できる範囲を超える場合に `########` とともに `DisplayStatus.Overflow` を、書式コードが不正な場合に `DisplayStatus.InvalidFormat` を返します。後者は標準の表示にフォールバックします。

`wb.setCellStyle(record)` は名前付きセルスタイルを追加または置換します。JavaScript のレコードは `{ name, xfId?, builtinId?, iLevel?, hidden?, customBuiltin? }` で、省略したフィールドは `xfId: 0`、カスタムの `builtinId`、レベル `0`、2 つのフラグは `false` になります。`xfId` が指すのはセルごとの `cellXfs` ではなく、名前付きスタイルの `cellStyleXfs` テーブルです。

`wb.getThemeFonts()` はテーマの 4 つの書体を返します。`wb.getThemeScriptFont({ major, script })` は 1 つのスクリプトのエントリを読み、`wb.setThemeScriptFont({ major, script, typeface })` は 1 つを変更または追加します。既定値と `Jpan` のフォールバック規則は [表示とレイアウト](/ja/workbook/presentation) に記載があります。

`pivot.addFieldSharedItem(fieldIndex, cacheIndex, { visible })` は、手動フィルター項目を、結び付いたキャッシュフィールドの共有項目インデックスで指定します。空白のピボットメンバーを特定できるのはこの形式だけです。`pivot.addFieldItem()` に空の名前を渡してもテキスト一致になるため、空白メンバーは特定できません。解決できないインデックスは受け付けられますが、何もフィルターしません。

入力規則の入力では、`allowBlank` を省略すると `false` になります。空のセルを許可するには `allowBlank: true` を渡してください。

AutoFilter の条件は、行の表示状態とは別に保存されます。一致するセルは `ws.evaluateAutoFilter()` で調べ、非表示の行は `ws.applyAutoFilter()` で更新します。`ws.clearAutoFilter()` は AutoFilter の範囲を残したまま条件を削除します。`ws.validateValue()` は提案された値を保存せずに検証し、`ws.getInvalidCells()` は既存の違反を列挙します。

`formulon.getImageInfo(bytes)` は、ワークブックに触れずに PNG、JPEG、GIF、BMP の寸法を読み取ります。`ws.listDrawings()` はアンカー付きオブジェクトを `Drawing` ハンドルとして文書順に返します。`picture.getProperties()` は画像のバイト列をコピーし、`ws.addPicture()` は既存の描画内容を保ち、`ws.removeDrawing()` は画像、グラフ、図形、スライサーのフレームを削除して、ほかのオブジェクトが参照していなければメディアも解放します。グラフのメソッドは [グラフ](/ja/workbook/charts) に記載があります。スレッドコメントのメソッドは返信を含み、ユーザーのリストは `wb.listPeople()` などで管理します。コメントやメンションが参照しているユーザーの削除は失敗します。

`ws.getPagination()` は、解決済みの印刷レイアウトを 1 つの `Pagination` オブジェクトで返します。`printArea`、`rowBreaks`、`columnBreaks`、`pageCount`、`paper`、`margins`、`printable`、`scale`、`pageOrder`、`printTitles`、`pages`、`rowBreakManual`、`columnBreakManual` を持ちます。`paper` はポイント単位の寸法、向き、保存された用紙コードが既知だったかどうかを報告します。`pages` は物理ページを印刷順に並べます。印刷範囲が宣言されていない場合、`printArea` は空のままで、ページ分割は使用範囲にフォールバックします（`ws.getPrintArea()` は `null` を返します）。手動改ページの配列は、改ページの配列と並行します。

`ws.evaluateFormula` と `ws.evaluateCfFormula` は、既存のワークブックに対して数式テキストを **変更せず、依存グラフにも参加せずに** 評価します。ローカルおよび他シートの参照、定義名、`ROW()` / `COLUMN()` の基準位置を解決します。条件付き書式の評価では、ルールのアンカーからの相対参照のずらしと、Excel と同じ述語の型変換も適用します。スカラー呼び出しでの配列／スピルの結果は左上の要素に縮約されます（Excel の暗黙の積集合ではありません）。自分のアンカーセルを参照する数式は、`#REF!` を出さずにそのセルのキャッシュ値を読みます。

`ws.evaluateFormulaArray` は `ws.evaluateFormula` の配列全体版です。同じ読み取り専用の解決規則で、依存グラフには参加しませんが、結果全体を `EvalArray`（`rows`、`cols`、行優先の `cells: Value[][]`。スカラーは 1×1 の配列）として返します。範囲を表す定義名は `Array` 値として評価され、スピル先のセルは `listCells()` で列挙されます。

次の図は、同じワークブックを通る 3 つの経路を対比しています。

<DiagramFlow label="変更する経路: setFormula から recalc" :steps="[
  { label: 'ws.setFormula()', note: '数式をセルに書き込む' },
  { label: 'wb.recalc()', note: '依存グラフに参加し依存先も再計算' }
]" caption="ワークブックに書き込み、依存グラフに参加するのは変更する経路だけです。" />

<DiagramFlow label="読み取り専用の経路: ws.evaluateFormula" :steps="[
  { label: 'ws.evaluateFormula()', note: '読み取り専用で参照・定義名を解決' },
  { label: 'スカラーの Value', note: '配列は左上のみ・自己参照はキャッシュ値' }
]" caption="スカラー呼び出しは配列を左上の要素に縮約するため、=SEQUENCE(3) は 3 行ではなく 1 を返します。" />

<DiagramFlow label="配列全体の経路: ws.evaluateFormulaArray" :steps="[
  { label: 'ws.evaluateFormulaArray()', note: '同じ読み取り専用の解決規則' },
  { label: 'EvalArray', note: 'rows × cols の cells。スカラーは 1×1' }
]" caption="配列呼び出しは結果全体を返し、縮約しません。スカラーは 1×1 の配列になります。" />

## 次に読むもの

- [ワークブックの流れ](/ja/workbook/lifecycle) ─ エンジン側のフロー
- [ワークブック操作](/ja/workbook/operations) ─ シート / セル / 構造
- [表示とレイアウト](/ja/workbook/presentation) ─ 表示文字列、テーマ、スタイル、寸法、ページ分割
- [フィルターと入力規則](/ja/workbook/filters-validation) ─ AutoFilter と候補値の検証
- [コメントと画像](/ja/workbook/comments-images) ─ スレッドコメント、人物、描画オブジェクト、画像
- [動的配列](/ja/workbook/dynamic-arrays) ─ 上記で触れたスピルの挙動
- [エラーモデル](/ja/compatibility/errors) ─ 各エラーコードの意味
- [ファイル形式サポート](/ja/compatibility/file-format-support) ─ XLSB が現在どこまで往復保存できるか
