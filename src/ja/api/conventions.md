---
description: JavaScript と Python が共有する規則を説明します。値の読み取り、数式の入力、範囲、部分更新、検索、エラー、列挙型、層、オブジェクトの寿命を扱います。
outline: [2, 3]
---

# API の規約

JavaScript と Python の API は同じ規則に従っています。1 つのメソッドで覚えたことは、同じ族のほかのメソッドにも、もう一方の言語にも当てはまります。

Python の名前は JavaScript の名前を snake_case にしたものです（`updateCellFormat` は `update_cell_format`）。Python のキーワード引数の名前は、JavaScript のオブジェクトのキーと同じです。

このページでは各規則を 1 回だけ説明します。規則に従うメソッドの一覧は [WASM API](/ja/api/wasm) と [Python API](/ja/api/python) のページにあります。

## 値の読み取り

### 読み取りは計算済みの値を返す

既定の計算モード `CalcMode.Auto` では、読み取りの前に再計算待ちのセルがすべて計算されます。そのため `setFormula` の直後に `getValue` を呼んでも `recalc()` は要りません。`save` も同じで、書き出す前に再計算待ちのセルを計算します。`CalcMode.Manual` では `recalc()` を呼ぶまで計算されません。読み取りは直前の計算の値を返し、一度も計算されていないセルでは `null`（Python は `None`）を返します。`AutoNoTable` は `Auto` と同じで、データテーブルだけを飛ばします。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.setValue('A1', 2);
  ws.setFormula('A2', '=A1*10');
  console.log(ws.getValue('A2')); // 20
  wb.setCalcMode(formulon.CalcMode.Manual);
  ws.setValue('A1', 5);
  console.log(ws.getValue('A2')); // 20
  wb.recalc();
  console.log(ws.getValue('A2')); // 50
} finally {
  wb.dispose();
}
```

```python run [Python]
import formulon

with formulon.Workbook.create_default() as wb:
    ws = wb.sheet(0)
    ws["A1"] = 2
    ws["A2"] = "=A1*10"
    print(ws["A2"])  # 20.0
    wb.set_calc_mode(formulon.CalcMode.MANUAL)
    ws["A1"] = 5
    print(ws["A2"])  # 20.0
    wb.recalc()
    print(ws["A2"])  # 50.0
```

:::

`recalc()` は「再計算待ちのセルを今すぐ計算する」ための呼び出しです。`wb.hasDirtyCells()` で、再計算待ちのセルがあるかどうかを確認できます。`NOW()` や `RAND()` のような揮発性の関数は、変更か `recalc()` で再計算待ちになったときに再評価され、読み取りのたびには再評価されません。読み込んだファイルは数式が再計算待ちの状態で始まるので、`Auto` では最初の読み取りか保存でブック全体が再計算されます。ファイルに保存されている値をそのまま読むには、読み込み直後に `setCalcMode(CalcMode.Manual)` を呼びます。保存でも保つには、さらに `setCalcOnSave(false)` を呼びます。

読み取りが計算を伴うことがあるので、再計算のステータス（`StatusCode.Graph*`）で失敗する場合があります。反復計算の進捗コールバックやホスト関数のコールバックの中から読み取ると、`StatusCode.GraphRecalcReentrant` を投げます。

循環参照を含むワークブックでは、`Auto` での編集も Excel と同じく戻る前に計算します。そのため、変更を適用したあとに計算のステータスで失敗することがあります。このときエラーの `context` には `edit=applied` が含まれ、バインディングが持つハンドルはすでに変更を反映しています。詳しくは [循環参照を含むワークブックの計算](/ja/workbook/calculation-settings#cycle-calculation) を参照してください。

### ネイティブ値とタグ付きの値 {#native-values-and-typed-values}

`getValue`、`getValues`、`listCells`、`getCellsInRange`、`iterRows`、`evaluateFormula` はネイティブ値を返します。

| セルの内容 | JavaScript | Python |
| --- | --- | --- |
| 空 | `null` | `None` |
| 数値 | `number` | `float` |
| 真偽値 | `boolean` | `bool` |
| テキスト | `string` | `str` |
| Excel エラー | `ExcelError` | `ExcelError` |
| 配列の結果 | `NativeValue[][]` | 行の `list` |

`ExcelError` は `code`（`ErrorCode`）を持ち、`#DIV/0!` のように表示されます。Excel エラーは読み取る値であり、例外にはなりません。Excel の数値はすべて double なので、Python は数値を `float` で返します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.setValue('A1', '=1/0');
  const value = ws.getValue('A1');
  console.log(value instanceof formulon.ExcelError); // true
  console.log(String(value)); // #DIV/0!
  console.log(value instanceof formulon.ExcelError && value.code === formulon.ErrorCode.Div0); // true
  console.log(ws.getTypedValue('A1').kind === formulon.ValueKind.Error); // true
} finally {
  wb.dispose();
}
```

```python run [Python]
import formulon

with formulon.Workbook.create_default() as wb:
    ws = wb.sheet(0)
    ws["A1"] = "=1/0"
    value = ws["A1"]
    print(isinstance(value, formulon.ExcelError))  # True
    print(value)  # #DIV/0!
    print(value.code == formulon.ErrorCode.DIV0)  # True
    print(ws.get_typed_value("A1").kind == formulon.ValueKind.ERROR)  # True
```

:::

`kind` を持つタグ付きの `Value` は、`getTypedValue`、`getTypedValues`、`evaluateTypedFormula`、`evaluateTypedFormulaArray`（Python は `get_typed_value`、`get_typed_values`、`evaluate_typed_formula`、`evaluate_typed_formula_array`）で得ます。タグが必要な場面で使います。たとえば `"1"` というテキストのセルと数値のセルを区別するとき、型を失わずに格子を書き戻すときです。`setValues` は `getTypedValues` の結果を受け付け、`TextValue` は常にテキストとして書きます。すでに手元にある `Value` は `formulon.toNative(value)`（Python は `formulon.to_native(value)`）でネイティブ値にできます。

Python では `ws["A1"]`、`ws[row, col]`、`ws["A1:B2"]` がネイティブ値を読み書きします。範囲の形は行のリストです。`get_value` と `get_values` も同じ結果を返します。

### 数式を評価する

`formulon.evaluateFormula(formula)` と `ws.evaluateFormula(cell, formula)`（Python は `formulon.evaluate_formula`、`ws.evaluate_formula`）は結果の全体を返します。1×1 の結果ならスカラー、それ以外は 2 次元配列です。`ws.evaluateFormulaArray(cell, formula)` は常に 2 次元配列を返し、`evaluateTyped…` の各形はタグ付きの値を返します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
console.log(formulon.evaluateFormula('=SUM(1,2,3)')); // 6
console.log(formulon.evaluateFormula('=SEQUENCE(1,1)')); // 1
console.log(formulon.evaluateFormula('=SEQUENCE(2,2)')); // [ [ 1, 2 ], [ 3, 4 ] ]
```

```python run [Python]
import formulon

print(formulon.evaluate_formula("=SUM(1,2,3)"))  # 6.0
print(formulon.evaluate_formula("=SEQUENCE(1,1)"))  # 1.0
print(formulon.evaluate_formula("=SEQUENCE(2,2)"))  # [[1.0, 2.0], [3.0, 4.0]]
```

:::

## 値の書き込み

### 数式とテキスト

`setValue`、`setValues`、`set_value`、`set_values`、`ws["A1"] = …` に渡した文字列が `=` で始まるときは、数式として入力されます。経路も失敗の仕方も `setFormula` と同じです。`=` だけの文字列は構文エラーです。`+`、`-`、`@`、全角の `＝` で始まる文字列はテキストです。`setText`（Python は `set_text`）と、タグ付きの `TextValue` は、常にテキストとして保存します。

自分で書いていない文字列は `setText` で入力してください。ユーザーやファイルから届いた値が `=` で始まっていると、数式になってしまいます。

`setValues` が途中で構文エラーになったときは、失敗したセルより前のセルは書き込まれたままです。エラーの context に、失敗した位置が `row=` と `col=` で入ります。

### 構文エラー {#syntax-errors}

構文を解析できない数式は、入力した呼び出しを失敗させます。エラーは `FormulonError`（Python は `FormulaSyntaxError`。`ValueError` でもありますが、`InvalidArgumentError` ではありません）です。

- `code` は 1000 から 1014 のパーサーのステータスです。
- `parseError`（Python は同じ 5 項目を持つ `parse_error`）が位置を示します。`start` と `end` は、渡した文字列に対する UTF-16 のオフセットで、`line` と `column` は 1 始まりです。
- `parseReference` と A1 の引数も同じ形で失敗し、ステータスは 1004、範囲は文字列全体です。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.setValue('A1', '=SUM(1,2)');
  console.log(ws.getValue('A1')); // 3
  ws.setText('A2', '=SUM(1,2)');
  console.log(ws.getValue('A2')); // =SUM(1,2)
  try {
    ws.setValue('A3', '=SUM(1,');
  } catch (e) {
    console.log(e.code, e.parseError.start, e.parseError.end, e.parseError.column); // 1000 7 7 8
  }
} finally {
  wb.dispose();
}
```

```python run [Python]
import formulon

with formulon.Workbook.create_default() as wb:
    ws = wb.sheet(0)
    ws["A1"] = "=SUM(1,2)"
    print(ws["A1"])  # 3.0
    ws.set_text("A2", "=SUM(1,2)")
    print(ws["A2"])  # =SUM(1,2)
    try:
        ws["A3"] = "=SUM(1,"
    except formulon.FormulaSyntaxError as e:
        pe = e.parse_error
        print(pe.start, pe.end, pe.line, pe.column)  # 7 7 1 8
```

:::

`#NAME?` になるのは、構文が正しく、未知の名前を使っている数式です。ファイルから読み込んだ数式が構文エラーのときは、呼び出しではないので、従来どおり評価時に `#NAME?` になります。

### 日付 {#dates}

`setValue`、`setValues`、`ws[...] =` は、JavaScript の `Date`（ローカルのゲッターで読み、ミリ秒は切り捨てます。Python が naive な `datetime` を読むのと同じです）と、Python の `date`、`datetime`、`time` を受け付けます。

- API の `Date` 引数はどれも同じ読み方ですが、`ThreadedCommentInput.created` だけは UTC のゲッターで読みます。スレッド形式のコメントは時刻を UTC で保存するためです（[コメントとメモ](/ja/workbook/comments) を参照）。
- 値はブックの日付システムに従うシリアル値で保存されます。
- セルの実効の書式が General のときは、日付の書式も付きます。日付は組み込みの ID 14、時刻つきの日付は ID 22（ローカルの 0 時の JavaScript `Date` は日付として扱います）、時刻だけなら `h:mm:ss` です。
- ID 14 と 22 の中身はプロファイルによって変わり、en-US では `m/d/yy` と `m/d/yy h:mm`、ja-JP では `yyyy/m/d` と `yyyy/m/d h:mm` です。
- タイムゾーンつきの Python の `datetime` は `ValueError`、`timedelta` は `TypeError` です。

`getDate`（Python は `get_date`）は、日付のセルを `Date`（Python は `datetime`）として読み戻します。返す `Date` は、ローカルの壁時計の各フィールドがシリアル値の暦のフィールドと一致します（Python はそのフィールドを持つ naive な `datetime`）。そのため `ws.setValue(cell, ws.getDate(cell))` は同じ値を書き戻します。

- 空のセルは `null`、数値でないセルは `InvalidArgument` で失敗します。
- 夏時間の切り替えで存在しないローカル時刻は `Date` のコンストラクターと同じように解決し、存在する時刻がずれることはありません。
- 日付のセルを `getValue` で読むと数値のままです。日付は書式を持つ数値だからです。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.setValue('A1', new Date(2026, 10, 8));
  console.log(ws.getValue('A1')); // 46334
  console.log(ws.getDisplayText('A1').text); // 11/8/26
  console.log(ws.getDate('A1').toDateString()); // Sun Nov 08 2026
} finally {
  wb.dispose();
}
```

```python run [Python]
import datetime

import formulon

with formulon.Workbook.create_default() as wb:
    ws = wb.sheet(0)
    ws["A1"] = datetime.date(2026, 11, 8)
    print(ws["A1"])  # 46334.0
    print(ws.get_date("A1"))  # 2026-11-08 00:00:00
```

:::

### 色

- 渡す色は `ColorInput` で、`'#RRGGBB'` か `'#AARRGGBB'` の文字列、または `Color` オブジェクトです。
- 読み取る色は `Color` で、`kind`（`ColorKind`）、`argb`（AARRGGBB の数値）、`theme`、`tint`、`indexed` を持ちます。意味を持つのは `kind` に対応するフィールドだけです。
- フォント、塗り、罫線、条件付き書式、スパークライン、図形、グラフの部品、タブの色（`ws.getTabColor()`、`ws.setTabColor(color | null)`）で、同じ 2 つの型を使います。
- テーマ色やインデックス色は、読み取りでは RGB に解決されません。解決した色は `wb.resolveColor` で得ます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.updateCellFormat('A1', { font: { color: '#C00000' } });
  const color = ws.getCellFormat('A1').font.color;
  console.log(color.kind === formulon.ColorKind.Rgb); // true
  console.log(color.argb.toString(16)); // ffc00000
} finally {
  wb.dispose();
}
```

```python run [Python]
import formulon

with formulon.Workbook.create_default() as wb:
    ws = wb.sheet(0)
    ws.update_cell_format("A1", font={"color": "#C00000"})
    color = ws.get_cell_format("A1").font.color
    print(color.kind == formulon.ColorKind.RGB)  # True
    print(hex(color.argb))  # 0xffc00000
```

:::

## 行・列・範囲

行や列のスパンはすべて、挿入と削除を含めて両端を含む閉区間 `(first, last)` です。`insertRows(first, last)` は行 `first` の前に `last - first + 1` 行を挿入し、`setRowHeight(first, last, height)` も同じ範囲を指定します。`first` が `last` より大きいと `InvalidArgument` です。どちらの形も、行なら `'3:5'`、列なら `'C:E'` のスパン文字列を受け付けます。

矩形の引数は `CellRect` か `'A1:B2'` のような A1 文字列を取り、それ以外の値はどのバインディングでも `TypeError` です（`Sheet.listShowPhoneticCells range must be a CellRect or an A1 string`）。

- レコードのフィールドがセルや範囲を持つ場合も、A1 文字列を受け付けます。`PivotInput.anchor: 'E1'`、検証や条件付き書式の `ranges`、印刷範囲が該当します。
- 範囲の配列を取るフィールドは、文字列 1 つも受け付けます。
- `SheetRect` のフィールドは `'Sheet1!A1:B2'` を取り、シート名がなければレコード自身のシートで解決します。
- 空白で区切った複数の領域の文字列は受け付けません。
- 数値のままなのは、EMU のオフセットを伴うアンカー（`DrawingAnchorInput`）と、`ReferenceNotationOptions` の基準セルです。

- 矩形 1 つを持つフィールドは `range`、矩形のリストを持つフィールドは `ranges` という名前で、どのレコードでも Python のキーワード引数でも同じです（`TableInput.range`、`ArrayFormula.range`、`ParsedReference.range`、`ProtectedRangeInput.ranges`、`get_values(range)`）。
- 自分のシート上の矩形は `CellRect`、シート名を伴う矩形は `SheetRect` です。
- 単一のセルは `CellAddress`（`{ row, col }`）で、`cell`、`active`、`topLeft`、`location` といった名前のフィールドに入り、入力では `'B2'` のような A1 形式のセルも受け付けます。
- 定義名の `scope` は `SheetRef`、ワークブックスコープなら `null` です。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.setValue('A3', 'moved');
  ws.insertRows(2, 4); // first, last: three rows before row index 2
  console.log(ws.getValue('A6')); // moved
  ws.setRowHeight('3:5', 30); // first, last: rows 3 to 5, as a span string
  ws.setColumnWidth('C:E', 14);
  console.log(ws.getRowHeightPt(2), ws.getRowHeightPt(4)); // 30 30
} finally {
  wb.dispose();
}
```

```python run [Python]
import formulon

with formulon.Workbook.create_default() as wb:
    ws = wb.sheet(0)
    ws["A3"] = "moved"
    ws.insert_rows(2, 4)  # first, last: three rows before row index 2
    print(ws["A6"])  # moved
    ws.set_row_height("3:5", 30)  # first, last: rows 3 to 5, as a span string
    ws.set_column_width("C:E", 14)
    print(ws.get_row_height_pt(2), ws.get_row_height_pt(4))  # 30.0 30.0
```

:::

セルのブロックを読む方法は 4 つあります。

- `getValues(range?)` はすべての位置に枠のある密な格子を返します。
- `listCells(range?)` は値か数式を持つセルだけを列挙します。
- `getCellsInRange(range?, { cursor, limit })` は大きな範囲をページングして読みます。
- `iterRows(range?)`（Python は `iter_rows`）はネイティブ値の行を順に返します。

`getTypedValues(range?)` は `getValues` の型付き版です。`getUsedRange()` は、値か数式を持つセルの外接矩形（書式は含みません）か `null` を返します。

5 つのブロック読み取りは既定値を共有し、`range` を省略するか `null` にすると使用範囲を指します。使用範囲のないシートでは、`getValues` は `[]`、`iterRows` は行なし、`listCells` はセルなし、`getCellsInRange` は `nextCursor: null` の空のページを返します。違いは [シート・セル・構造](/ja/workbook/operations) で比べています。

宣言より多くの位置引数を渡すと `TypeError`（`takes at most <n> arguments`）を投げます。

`Workbook.load` は `Uint8Array`、`ArrayBuffer`、型付き配列のビューを受け付けます。`Blob` は先に `await blob.arrayBuffer()` で読みます。

`Workbook` は反復可能で、`for (const ws of wb)` でシートを順に得られます。

## 末尾の引数の省略

既定値が自明な末尾の引数は省略できます。

- `getPrecedents(cell)` と `getDependents(cell)` は 1 段だけたどります（`depth` は 1）。
- `recalcParallel()` はスレッド数を自分で決めます（`threadCount` は 0、最大 8）。
- `copySheet(index)` は複製を末尾に追加します。
- `evaluateCfRange(range)` は期間指定のルールを今日の日付で評価します。今日の日付は、ワークブックに固定した日時があればその日付、なければホストの日付です。

Python も同じ既定値を取ります（`get_precedents`、`get_dependents`、`copy_sheet`、`evaluate_cf_range`）。メソッドが宣言するより多い引数を渡すと、メソッド名と引数の上限を含む `TypeError` が投げられます。

## set・update・パッチ

`update` と `update<X>` は、渡したキーだけを変更します。引数はパッチ（`TablePatch`、`ShapePatch` など）で、省略したキーは値が保たれます。`set<X>` は引数の型で意味が決まります。レコードを渡すと全体を置き換え、入力レコードを渡すと省略した部分に既定値が入ります。

- シートやワークブックに 1 つだけ持つレコード（シート保護、オートフィルター、固定時刻、テーマ、グラフのタイトルや凡例）は、`set<X>(record)` で置き換え、`set<X>(null)` で削除します。これらに `remove<X>` はなく、`update<X>(patch)` はマージです。`ws.setSheetProtection(null)` はシートの保護を外し、`ws.updateSheetProtection({ allowFormatCells: true })` はフラグを 1 つだけ変更します。
- `reset<X>` は既定値に戻します（`resetRowHeight`、`resetColumnWidth`、`resetTheme`、XF 層の `ws.ooxml.resetCellXfIndex`）。`remove<X>` は対象がなければ `StatusCode.NotFound` で失敗し、`clear<X>` は消すものがなければ何もしません。
- パッチで `null`（Python は `None`）を受け付けるのは、消去できるキーだけです。パッチ型の `Clearable` パラメーター、つまり `Patch<T, Clearable>` に挙げたキーがそれにあたります（`SheetProtectionPatch` が消去できるのは `algorithmName`、`hashValue`、`saltValue`、`legacyPasswordHash`、`spinCount` です）。`null` はそのキーを消去します。TypeScript ではほかのキーに `null` を渡すとコンパイルエラー、実行時には `TypeError` です。
- 空のパッチは何も変更しません。
- 未知のキーは、どの深さでも `TypeError` です。`{ font: { bogus: 1 } }` のような綴りの誤りは、無視されずに失敗します。ゲッターが返すレコードのキーは既知です。レコードにあってパッチにないキー（`objectId`、`kind`、`columns`）は無視されます。
- 入力レコード（`TableInput`、`ChartInput`、`FontInput`、`CommentInput` などの `*Input` 型）は、設定する内容を書き、残りは既定値になります。省略したキーは文書化された既定値を取り、`null` は型が認める場所でだけ受け付けます。セッターはゲッターが返すレコードも受け付けるので、`ws.setComment('A1', ws.getComment('B1'))` や `wb.setWorkbookProtection(wb.getWorkbookProtection())` に変換は要りません。設定できないキーは無視されます。入力レコードの未知のキーは `TypeError` です。

```js run [JavaScript]
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.updateCellFormat('A1:B1', { font: { bold: true } }); // other format keys keep their values
  console.log(ws.getCellFormat('A1').font.bold); // true
  ws.updateCellFormat('A1:B1', { font: { bold: null } }); // null clears a clearable key
  console.log(ws.getCellFormat('A1').font.bold); // null
} finally {
  wb.dispose();
}
```

Python の部分更新は、既定値が `UNCHANGED` のキーワード専用引数を取ります。値を渡すと設定され、引数を省略すると保たれ、消去できるキーに `None` を渡すと消去されます。ほかの場所の `None` は `TypeError` です。`None` を「変更しない」の意味では使いません。

```python run [Python]
import formulon

with formulon.Workbook.create_default() as wb:
    ws = wb.sheet(0)
    ws.update_view(zoom_pct=125)  # other view fields keep their values
    print(ws.get_view().zoom_pct, ws.get_view().show_grid_lines)  # 125 True
    ws.set_values("A1", [["Region"], ["East"]])
    table = ws.add_table(formulon.TableInput(range="A1:A2", name="Sales"))
    table.update_style_options(style_name=None)  # None clears the table style
    print(table.get_style_options().style_name)  # None
```

Python でレコードを取る add や set は dataclass を取り（`ws.set_auto_filter(AutoFilterInput("A1:C9"))`、`ws.add_chart(ChartInput(type=ChartPlotType.BAR, range="A1:B5"))`、`cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:B5"))`）、ゲッターが返すレコードも代わりに渡せます。`update_*` はキーをキーワード専用で取ります。`set_theme_colors`、`set_theme_script_font`、`set_cell_phonetic_properties`、`set_selection`、グラフの `set_source`、`set_field_date_group` も同じ形です。

## 検索: null か NotFound か

自分のキーでレコードを探すゲッターは、一致するものがなければ `null`（Python は `None`）を返します。`wb.getDefinedName('Rate')` がそうです。ハンドルや結果を返す呼び出し（`wb.sheet('Missing')`、`wb.table('Missing')`、`ws.pivot('Missing')`、描画のハンドル、`chart.getData()`）は、代わりに `StatusCode.NotFound` の `FormulonError` を投げます。コレクションの末尾を超える位置は `StatusCode.IndexOutOfRange` です。

Python の `wb[key]` は、シーケンスと同じく負のインデックスを末尾から数えます。`wb[-1]` は最後のシートです。`wb.sheet(-1)` など位置を取る呼び出しは、負の位置を先頭より前として `IndexOutOfRangeError` を送出します。

## エラー: 誤った呼び出しと拒否された値 {#errors-a-wrong-call-and-a-refused-value}

引数のエラーは、WebAssembly パッケージ、ネイティブパッケージ、Python のどれでも `<Class>.<method> <path> <constraint>` の形で表示されます。

```text
Sheet.updateView patch.zoomPct must be an integer
Sheet.remove_validation validation 99 is out of range (0 items)
```

`<Class>` は呼び出しを行ったクラスです（`Sheet`、`WorkbookOoxml`、`PivotCache`、`Picture`、`Chart`。静的ファクトリは `Workbook.load`、モジュール関数は `Formulon.<fn>`）。`<path>` は引数名で、入れ子の値ではレコードのフィールドが続きます（`patch.sparklines[2].location`）。`<constraint>` は次の固定された語彙から選ばれます。

| 制約 | 意味 |
| --- | --- |
| `must be a boolean`、`a number`、`a string`、`an object`、`an array` | 値の型が違う |
| `must be an integer` | 整数が必要な所に、小数、NaN、無限大がある |
| `is required` | 必須のキーや引数がない |
| `has no field <key>` | レコードに未知のキーがある |
| `must not be null` | クリアできないキーに `null` を渡した |
| `is too large` | 32 bit を超える整数 |
| `must not be negative` | 個数、長さ、座標が負 |
| `must be in <lo>..<hi>` | 引数が受け付ける範囲の外 |
| `must not be empty` | 空を認めない所に空の文字列や配列を渡した |
| `<v> is out of range (<n> items)` | `<n>` 件のコレクションの末尾を超える位置 |
| `takes at most <n> arguments` | メソッドの宣言より多い位置引数 |

エラーのクラスは制約に従って決まります。

| ケース | JavaScript | Python |
| --- | --- | --- |
| 型が違う | `TypeError` | `TypeError` |
| 小数、NaN、無限大 | `RangeError` | `TypeError`（整数が必要な所の `float` と `bool` もすべて） |
| 32 bit を超える整数 | `RangeError` | `ValueError` |
| 位置（シートのインデックス、コレクションのインデックス）が負または末尾を超える | `StatusCode.IndexOutOfRange` を持つ `FormulonError`（シートは `StatusCode.SheetIndexOutOfRange`） | `IndexOutOfRangeError`（シートは `StatusCode.SHEET_INDEX_OUT_OF_RANGE`） |
| 座標（行や列）や数量（個数や長さ）が負、またはグリッドや上限の外 | `StatusCode.InvalidArgument` を持つ `FormulonError` | `InvalidArgumentError` |

`TypeError` と `RangeError` は、エンジンが動く前に投げられます。表現はできてもエンジンが受け付けない値は、ステータスコードを持つ `FormulonError`（Python は対応するサブクラス）で、たとえば `AlreadyExists` や `PreconditionFailed` です。比較にはクラスと `code` を使い、文面には頼らないでください。メッセージは表示用です。

真偽値の引数やフィールドは `true` と `false` だけを受け付けます。`setDate1904('yes')`、`setCalcOnSave(null)`、`parseReference(text, { r1c1: 1 })`、`updateView({ showGridLines: 1 })` は `TypeError` を投げ、Python の対応する呼び出し（`set_date1904(1)`、`format_reference(range, absolute=1)`）も同じです。値が真または偽として解釈されることはありません。

文字列の引数やフィールドは JavaScript の文字列だけを受け付けます。`ArrayBuffer` や 1 バイト単位の型付き配列を渡すと、WebAssembly 版でもネイティブ版でも `TypeError`（`must be a string`）になります。

`recalcParallel()` が例です。`threadCount` は省略できます（0 は自動で、最大 8）。数値でない値は `TypeError`、小数や有限でない数は `RangeError`、負の数は `InvalidArgument`、8 を超える数は `SecurityResourceLimit` です。

`#DIV/0!` のような Excel エラーはどちらでもなく、読み取る値です。[数式を評価する](/ja/start/evaluate) で例を示しています。構文を解析できない数式は、位置つきで拒否される値です。[構文エラー](#syntax-errors)を参照してください。

`=1/0` や `=SQRT(-1)` を評価し、`IFERROR` で包んだ結果と、16 バイトのノイズを読み込んだときに投げられる失敗を見比べられます。

<ErrorsDemo />

## 列挙型

C ライブラリが値の集合を定義しているものは、数値の表です。JavaScript では対応する union 型を持つ const オブジェクト（`FillPattern.Solid`）、Python では `IntEnum`（`FillPattern.SOLID`）になります。文字列の表になるのは、テーブルの集計関数のように、C ライブラリも文字列を使うものだけです。

似て見えても、意図して別にしてある表があります。

- `ReadingOrder`（セルの配置）と `CfDataBarDirection`（データバー）は、どちらも読み方向を表すので、同じ 3 つの方向を持ちます。機能ごとの用語で読めるように、名前は別です。
- `AnchorKind` は、オブジェクトのアンカーの種類を表します。`AnchorEditAs` は、2 セルアンカーが行・列の編集にどう追随するかを表します。
- `DatePeriod`（条件付き書式の期間）、`DynamicFilterType`（オートフィルター）、`PivotFilterKind`（ピボットのフィルター）は、含むメンバーが違うので別の表です。3 つが共有する期間は、どの表でも同じ綴り（`Today`、`ThisMonth`、`NextQuarter`）です。
- `Col` は座標の名前（`firstCol`、`lastCol`）にだけ現れます。列挙のメンバーは省略せずに書きます（`PivotAxis.Column`、`ChartBarDirection.Column`、`PivotShowValuesAs.PercentOfColumn`）。
- `ChartDataSource.kind` は文字列ではなく、`ChartSourceKind` の数値（`None`、`Ref`、`Literal`）です。

条件付き書式のルール・期間・値オブジェクトの数値、検証の種類、比較演算子（条件付き書式・検証・オートフィルターで共通の `ComparisonOperator`）、アイコンセット（`IconSetName`）、パーサーのコード（`ParseErrorCode`）も表になっています。`formulon.enumName(table, value)`（Python は `enum_name`）は、数値からメンバー名を返します（`enumName(CfRuleType, 1)` など）。

## パーツ単位のメンバー

`wb.ooxml` と `ws.ooxml`（Python も `wb.ooxml`、`ws.ooxml`）には、ファイルのパーツを扱うメンバーを置いています。引数はインデックス番号や XML 断片です。

- ワークブック: セル XF、フォント、塗り、罫線、表示形式、DXF、セルスタイル XF の各テーブル（`getCellXf`、`addCellXf`、`listFonts`、`addNumberFormat` など、各族のメソッド）、名前付きセルスタイル、パススルーのパーツ。
- シート: 保存されている XML 断片（`getPageSetupXml` とその setter。オートフィルタ、余白、印刷オプション、ヘッダーとフッター、シートのプロパティも同様）、セル・行・列の XF インデックス、列と行のスタイル。

日常の作業に必要なものは、`wb` と `ws` に直接あります。`updateCellFormat` と `getCellFormat` は書式を名前で変更・読み取りし、`updateCellFormat('B:B', …)` は列全体を整えます。`setDefaultFont` とテーマのメンバーは変わらず `wb` と `ws` にあります。

エンジンが描画に使うスタイルを返す `ws.ooxml.getEffectiveStyle(row, col)` や `ws.ooxml.resetCellXfIndex(row, col)` など、XF 層の読み取りとリセットは `ooxml` にあります。ファイル自身のテーブルを扱う作業のときに `ooxml` を使ってください。`ooxml` プロパティは常に同じオブジェクトを返し、メンバーは `wb` や `ws` には重ねて置いていません。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  console.log(wb.ooxml.getFont(0).name); // Calibri
} finally {
  wb.dispose();
}
```

```python run [Python]
import formulon

with formulon.Workbook.create_default() as wb:
    print(wb.ooxml.get_font(0).name)  # Calibri
```

:::

## シートの指定とハンドル

key は `SheetRef` で、シートを対象にするワークブックのメソッドはすべて、次の 3 つの形式を受け付けます。

| 形式 | 例 | 備考 |
| --- | --- | --- |
| 番号 | `wb.sheet(0)` | 0 始まりの位置。最後のシートを超える番号は `StatusCode.SheetIndexOutOfRange`（Python は `IndexOutOfRangeError`）で失敗します |
| 名前 | `wb.sheet('Data')` | 大文字小文字を区別せずに比較します。存在しない名前は `StatusCode.NotFound`（Python は `NotFoundError`）で失敗します |
| ハンドル | `wb.setActiveSheet(ws)` | 同じワークブックの `Sheet` です。別のワークブックのハンドルは `TypeError` になります |

ハンドルが指すのは位置でも名前でもなく、シートそのものです。

- ワークブックはシートごとに 1 つのハンドルを保持します。そのため、番号 0 の `Sheet1` では `wb.sheet(0) === wb.sheet('Sheet1')` が成り立ちます（Python は `is`）。
- ハンドルは、シートの追加、コピー、移動、名前変更のあとも同じシートを指します。現在の位置と名前は `ws.index` と `ws.name` で読めます。
- `removeSheet` のあとは、そのハンドルのあらゆる呼び出しが `StatusCode.NotFound` で失敗します。ワークブックを破棄（Python では close）したあとは、`StatusCode.BindingInvalidHandle`（Python は `WorkbookClosedError`）で失敗します。

シート以外のオブジェクトも同じ形で扱います。テーブル、ピボットテーブル、ピボットキャッシュ、グラフ、画像、図形、スライサーもハンドルで、`ws.table(ref)`、`ws.pivot(name)`、`wb.pivotCache(id)`、`ws.chart(id)`、`ws.picture(id)`、`ws.shape(id)`、`ws.slicer(id)` で取得します。

- 親のオブジェクトには `add*`、`remove*`、`list*` と取得用のメソッドがあり、`add*` はどれもハンドルを返します。オブジェクトに対する操作はハンドルのメソッドです（`ws.pivot('Sales').addDataField(spec)`、`ws.chart(1).setTitle('Revenue')`）。
- グラフ、画像、図形、スライサーは `Drawing` のメンバーを共有します（`ws.drawing(id)`）。
- ハンドルは、ほかのオブジェクトが追加・削除されても対象に追随し、対象が削除されると `StatusCode.NotFound` を投げます。
- Python にも同じクラスがあります。`formulon.Table`、`Pivot`、`PivotCache`、`Drawing`、`Picture`、`Chart`、`Shape`、`Slicer` です。

## 寿命 {#lifetime}

`wb.dispose()`（Python は `wb.close()` か `with` ブロック）は、呼んだ時点でワークブックを解放します。その後は、ワークブックや `Sheet` ハンドルのどの呼び出しも `StatusCode.BindingInvalidHandle`（Python は `WorkbookClosedError`）で失敗します。`dispose()` を忘れたワークブックは、どちらの npm パッケージでも、ガベージコレクターが回収したときに解放されることがあります。これはベストエフォートです。回収が遅れることも、起きないこともあるので、メモリを決まった時点で戻したいときは `dispose()` で解放してください。

## 意図して残している規則

### `add*` の戻り値は 3 通り {#add-return-forms}

- 追加したものを続けて操作するオブジェクトなら、ハンドルを返します（`addSheet`、`addTable`、`addPivot`、`addChart`、`addShape`、`addSlicer`、`addPicture`、`addPivotCache`）。
- 以降の呼び出しがその番号でレコードを指すなら、新しいレコードのインデックスか ID を返します（`addValidation`、`addCfRule`、`addProtectedRange`、`addSparklineGroup`、`addFont`、`addCellXf`）。
- 位置やキーのほかに識別するものがないレコードなら、作ったものを返します。`addMerge` は保存された `CellRect`、`addDataTable` は結果範囲の左上の `CellAddress`、`addPerson` は保存された ID です。
### Python は `get_` と `set_` のメソッドを保つ {#python-get-set}

名前は JavaScript の名前の snake_case 形で、多くのゲッターがセル・範囲・キーを引数に取るためです。プロパティでは引数を渡せません。組み込み名と同じ名前の引数は、その名前のままです。
### `setComment` は置き換え、`setHyperlink` は同じ範囲のリンクを置き換える {#set-comment-and-hyperlink}

セルに付けられるコメントは 1 つなので、`setComment(cell, comment)` は設定するか置き換えます。

ハイパーリンクは Excel と同じく重なり合えます。

- `setHyperlink(link)` は `link.range` とまったく同じ範囲のリンクを置き換え、それ以外は追加します。
- `removeHyperlink(range)` は範囲と交わるリンクをすべて削除します。
- リンクを 1 つだけ削除するには、`listHyperlinks()` での位置を `removeHyperlinkAt(hyperlinkIndex)` に渡します。
### テーブルとピボットはシートに属する {#tables-and-pivots-belong-to-the-sheet}

`ws.addTable(input)`、`ws.table(ref)`、`ws.pivot(ref)` は同じ形で動き、テーブルのインデックスはそのシート内だけで通用します。テーブル名はワークブック内で一意なので、`wb.table(name)` がワークブック全体を名前で探す唯一のメソッドで、どこからでも見つかります。
### 負の位置はエラー {#negative-position}

位置を取る呼び出しでは `StatusCode.IndexOutOfRange`（シートは `SheetIndexOutOfRange`）です。Python の `wb[-1]` だけは、シーケンスと同じく最後のシートを返します。
### JavaScript のエラークラスは 1 つ {#one-error-class}

`FormulonError` が `code`、`message`、`context`、構文エラーでは `parseError` を持ちます。Python は同じステータスにサブクラスを用意しています。
### 別のシートのセルを指すには、シートのハンドルを使う {#cell-argument-sheet}

`wb.sheet('Sheet1').getValue('A1')` で別のシートのセルを読めます。`ws.getValue('Sheet1!A1')` は拒否され、エラーでシートのハンドルを使うよう案内されます。

## 次に読むもの

- [ユースケース](/ja/tasks/)では、これらの規則を短いレシピで使っています。
- [アップグレード](/ja/api/upgrading)には、現在のリリースでの変更点をまとめています。
