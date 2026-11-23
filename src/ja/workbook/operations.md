---
description: 'WASM、Native Node、Python の API で行うワークブックの構造編集です。シート、セル、行と列、範囲の読み取り、セルの挿入と削除、アドホック数式評価を扱います。'
---

# シート・セル・構造

`Workbook` と `Sheet` のハンドルは、セルの変更と再計算に加えて、構造編集も扱います。WASM、Native Node、Python は同じ C ABI に沿って広い API を公開し、CLI は再計算と調査に絞っています。

シート、名前、テーブル、スタイル、設定などワークブック全体に関わる操作は `wb` で呼びます。1 枚のシートを対象にする操作は、`ws = wb.sheet(key)` で得た `Sheet` ハンドルで呼びます。

呼び出しが失敗すると、以下に示す `StatusCode` を `code` に持つ `FormulonError` が投げられます。Python では `StatusCode.INVALID_SHEET_NAME` のように大文字のスネークケースで表します。

::: info 用語: 0 始まりの座標
バインディングは `Sheet` ハンドル上の `(row, col)` をすべて 0 から始まる整数で扱います。`Sheet1!A1` は `wb.sheet(0)` 上の `(0, 0)` です。ロケール依存のアドレス解析を避け、C ABI と一致させるためです。

セルを引数に取るメソッドは、座標の組の代わりにそのシートの A1 文字列 1 つも受け取ります（`ws.setValue('A1', 42)`）。矩形を取るメソッドは `'A1:B2'` も受け取ります。シート名付きの文字列や、1 セルを期待する位置の複数セルの文字列は `StatusCode.InvalidArgument` を投げます。
:::

## シート

::: code-group

```js run [JavaScript]
import createFormulon, { StatusCode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
wb.addSheet('Inputs')
wb.sheet(0).rename('Model')
wb.sheet(1).move(0)
console.log(wb.listSheets().map((s) => s.name)) // [ 'Inputs', 'Model' ]
wb.removeSheet('Inputs')
console.log(wb.listSheets().map((s) => s.name)) // [ 'Model' ]
try {
  wb.addSheet('MODEL') // names compare case-insensitively
} catch (e) {
  console.log(formulon.enumName(StatusCode, e.code)) // AlreadyExists
}
```

```python run [Python]
from formulon import AlreadyExistsError, Workbook

with Workbook.create_default() as wb:
    wb.add_sheet("Inputs")
    wb[0].rename("Model")
    wb[1].move(0)
    print([s.name for s in wb.list_sheets()])  # ['Inputs', 'Model']
    wb.remove_sheet("Inputs")
    print([s.name for s in wb.list_sheets()])  # ['Model']
    try:
        wb.add_sheet("MODEL")  # names compare case-insensitively
    except AlreadyExistsError as e:
        print(e.code.name)  # ALREADY_EXISTS
```

:::

### シート名

名前なしの `addSheet()`（Python は `add_sheet()`）は、プロファイルの最初のシート名に、2 から始まる未使用の最小の番号を付けた名前（`Sheet2`、`Tabelle2`）を大文字小文字を区別せずに付けます。

`addSheet` と `sheet.rename` は、次の名前を拒否します。

| 条件 | 結果 |
| --- | --- |
| 空の名前、31 UTF-16 単位を超える名前、`: \ / ? * [ ]` のいずれかを含む名前、先頭または末尾がアポストロフィの名前 | `StatusCode.InvalidSheetName` |
| 大文字小文字を区別せずに他のシートと重複する名前 | `StatusCode.AlreadyExists`（Python は `AlreadyExistsError`） |

既定を含む `win-*` の Excel プロファイルでは、大文字小文字を問わず `History` も拒否します。Mac プロファイルは Mac 版 Excel と同じく受け付けます。

先頭または末尾にアポストロフィがある名前を持つ `.xlsx` / `.xlsb` ファイルは、Excel が開けないため `StatusCode.IoSheetCorrupt` で読み込みに失敗します。

### アクティブなシート

`wb.activeSheet()` はワークブックが開くシートの `Sheet` ハンドルを返し、`wb.setActiveSheet(sheet)` で変更します。Python では `active_sheet()` と `set_active_sheet(sheet)` です。

アクティブなシートはシートの挿入、削除、移動に追随し、設定すると `tabSelected` もそのシートへ移ります。アクティブなシートを非表示にするか削除すると、右隣の表示中のシートが、なければ左側で最も近い表示中のシートがアクティブになります。

`<bookViews>` のないワークブックは、Excel と同じく最初のシートをアクティブとして返します。読み込みでは Excel の開くときの規則も適用します。

- 非表示のアクティブシートは、そのシートだけ表示に戻します。
- 完全に非表示のシートがアクティブなら、最初の表示中のシートをアクティブにします。
- 選択されていないアクティブシートは、ただ 1 つの選択タブになります。

| 条件 | 結果 |
| --- | --- |
| 非表示または完全非表示のシート | `StatusCode.PreconditionFailed` で拒否 |
| 表示中の唯一のシートを非表示にする、または削除する。唯一のシートを削除する | `StatusCode.PreconditionFailed`、ワークブックは変更されない |

### Excel プロファイルのワークブックに追加するシート

Excel プロファイルから作成したワークブックに追加したシートは、最初のシートの行メトリクス、ページ余白、`phoneticPr` を引き継ぎます。これらは作成時点で固定されるため、後からプロファイルを変更（`wb.setProfileId()` / `wb.set_profile_id()`）しても、追加するシートが受け取る内容は変わりません。プレーンなワークブックと読み込んだワークブックは、何も引き継がないシートを追加します。

### コピー、配置、移動

`wb.copySheet(source, { insertBefore, newName })` はシートを複製し、新しい `Sheet` を返します。Python は `copy_sheet('Data', insert_before=None, new_name='Data copy')` です。

`insertBefore` はシート、名前、位置（`SheetRef`）のいずれかで、コピーはその前に入ります。省略、`null`、シート数のいずれかなら最後のシートの後ろに追加されます。

`addSheet(name?, { insertBefore? })` も同じ方法で新しいシートを置き、`Sheet.move(insertBefore)` はシートを移動します。移動では、`insertBefore` は移動前の並びでの位置で、`null` なら末尾に移し、自分自身の前や次のシートの前への移動は何も変えません。

`wb` はシートを順に返すイテラブルで、`for (const ws of wb)`、`for ws in wb` と書けます。

### タブの色

`ws.getTabColor()` はタブの色を `Color` で返し、色がなければ `null` です。`ws.setTabColor(color)` は `'#RRGGBB'` 文字列か `Color` を受け取り、`null` で色を外します。Python では `get_tab_color()` と `set_tab_color()` です。

### 表示状態

シートの表示状態は 3 状態です。JavaScript は `SheetVisibility.Visible`、`Hidden`、`VeryHidden` と `ws.setVisibility(visibility)`、Python は `ws.set_visibility(visibility)` を使います。`ws.getVisibility()` / `get_visibility()` が報告し、ビューのレコードに `visibility` キーはありません。

| 条件 | 結果 |
| --- | --- |
| 列挙にない値 | `StatusCode.InvalidArgument` |
| 表示中の唯一のシートを非表示にする | `StatusCode.PreconditionFailed` |

## セル

`Sheet` ハンドルで値を設定し、そのまま読み出します。各例は、そのコードブロック内でワークブックのライフサイクルを完結させています。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setNumber('A1', 10)
ws.setBool('B1', true)
ws.setText('C1', 'sku-001')
ws.setFormula('D1', '=SUM(A1:A10)')
ws.setBlank('E1')
ws.setValue('F1', '=A1*2') // a string that starts with "=" is a formula
ws.setValue('G1', new Date(2026, 7, 19))
console.log(ws.getValue('D1')) // 10
console.log(ws.getValue('C1')) // sku-001
console.log(ws.getValue('F1')) // 20
console.log(ws.getDate('G1').toDateString()) // Wed Aug 19 2026
console.log(ws.getTypedValue('G1')) // { kind: 1, number: 46253 }
```

```python run [Python]
import datetime

from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_number("A1", 10)
    ws.set_bool("B1", True)
    ws.set_text("C1", "sku-001")
    ws.set_formula("D1", "=SUM(A1:A10)")
    ws.set_blank("E1")
    ws["F1"] = "=A1*2"  # a string that starts with "=" is a formula
    ws["G1"] = datetime.date(2026, 8, 19)
    print(ws["D1"])  # 10.0
    print(ws["C1"])  # sku-001
    print(ws["F1"])  # 20.0
    print(ws.get_date("G1"))  # 2026-08-19 00:00:00
    print(ws.get_typed_value("G1"))  # Value(NUMBER, 46253.0)
```

:::

### 値の読み取り

読み出し値はネイティブ値です。

- 空白セルは `null`（Python は `None`）
- 数値は数値（Python は `float`）
- 真偽値
- 文字列
- `ExcelError`
- 2 次元配列

種類が重要な場合は、`kind` を持つ型付きの `Value` を返す `getTypedValue` / `get_typed_value` を使います。たとえば空白セルと空文字列の区別です。

Auto 計算モードでは、読み出しの前に再計算待ちのセルを計算するので、編集と読み出しの間に `recalc()` は要りません。詳しくは [再計算](/ja/workbook/recalculation) を参照してください。

### 値の書き込み

`ws.setValue(cell, value)`（Python は `ws["A1"] = value`）は、数値、文字列、真偽値、`null`、`Date`（Python は `date`、`datetime`、`time`）を、対応する型付きの設定メソッドで保存します。

`=` で始まる文字列は数式で、`setFormula` と同じ経路で入力され、同じ失敗の仕方をします。`'='` だけの文字列は構文エラーです。`+`、`-`、`@`、全角の `＝` で始まる文字列は文字列として保存されます。

信頼できないテキストは、必ず文字列として保存する `ws.setText(cell, text)` / `set_text` に渡してください。

### 日付

`Date` や Python の日付は、ワークブックの日付システム（`getDate1904()`）に従ったシリアル値で保存されます。セルの書式が標準のときは日付の書式も付きます。

| 値 | 書式 |
| --- | --- |
| 0 時ちょうどの日付 | 組み込みの ID 14 |
| 日時 | 組み込みの ID 22 |
| Python の `time` | `h:mm:ss`（ID 21） |

ID 14 と 22 の中身はプロファイルによって変わり、en-US では `m/d/yy` と `m/d/yy h:mm`、ja-JP では `yyyy/m/d` と `yyyy/m/d h:mm` です。数値書式がすでにあるセルはそれを保ちます。

JavaScript は `Date` をローカルのゲッター（`getFullYear()` から `getSeconds()`。ミリ秒は切り捨て）で読みます。Python が naive な `datetime` を読むのと同じです。

`ws.getDate(cell)` / `get_date` は、ローカルの日時の成分がシリアル値の暦の成分と一致する `Date`（Python は `datetime`）を返すので、`ws.setValue(cell, ws.getDate(cell))` は同じ値を書き戻します。夏時間の切り替えで存在しないローカル時刻は `Date` コンストラクターと同じ規則で解決し、存在する時刻がずれることはありません。空のセルでは `null` を返し、数値でないセルでは `InvalidArgument` を投げます。

### 数式の設定

::: tip 数式を設定しても、その場では計算されない
`setFormula()` はモデルを書き換えるだけで、次に値を読むまでそのセルは再計算待ちです。

再計算待ちのセルがあるかどうかは `wb.hasDirtyCells()`（Python は `has_dirty_cells()`）で分かります。Manual 計算モードでは、`recalc()` を呼ぶまでセルは `null` と読まれます。
:::

### エラー値

`ws.setError(cell, errorCode)`（Python は `set_error`）は、`#N/A` のような Excel のエラーリテラルをセルの値として保存します。`ErrorCode` は必須で、省略したコードは `#NULL!` として書かれず、拒否されます。読み取ると `ExcelError` が返ります。

## 範囲を調べる {#inspect-a-range}

### 数式の読み取り

`ws.getFormula(row, col)`（または `ws.getFormula('B3')`）は入力時の文字列ではなく、Excel が保存する表記へ正規化した A1 形式の数式を返します。たとえば次のようになります。

- `1.50` は `1.5` になります。
- 数値リテラルに接する単項の `+5` は `5` になります。
- Excel が削除する空白も取り除かれます。
- 動的配列以前の数式には Excel の暗黙の交差 `@` が含まれます。

`@` の位置は Excel が保存する位置と同じです。

- `LOOKUP` や `INDEX` の配列の引数の中には付きません。
- 演算式に対する `INDEX` の前には付きます（`=@INDEX(A1:A5*2,3)`）。
- 配列定数や配列定数に対する演算は、`SUM` の中のように引数が配列を受け付ける位置では `@` が付きません。そのため `SUM(COUNTIFS(r1,{">","="}&0,r2,{"<","<"}&0))` は条件の組ごとに数えて合計します。
- 最上位では引き続き交差が適用され、`={1,2}+1` は `=@{1,2}+1` として読み戻されます。

この正規化は定義名、条件付き書式、入力規則の数式にも適用されます。戻り値には常に先頭の `=` が付きます。

`ws.getFormulaR1C1(row, col)` は保存された数式を解析して、セルを基準にした R1C1 形式で返します。こちらも先頭に `=` が付きます。どちらも文字列を返し、数式がない場合は `null` です。Python は `get_formula()` / `get_formula_r1c1()` を使い、文字列か `None` を返します。

### 入力時の数式検証

公開されている数式設定メソッドは、空でない不正な数式をワークブックへ変更を加える前に拒否します。セル数式、定義名、条件付き書式の数式、入力規則の数式では、パーサーのステータス（1000〜1014。多くは `StatusCode.ParserUnexpectedToken`）の `FormulonError` を投げ、`parseError`（`{ code, start, end, line, column }`）を伴います。`code` は `ParseErrorCode`、`start` と `end` は渡したテキストへの UTF-16 オフセットです。

Python は `FormulaSyntaxError`（`FormulonError` かつ `ValueError` で、`InvalidArgumentError` ではありません）を送出し、`parse_error`（`code`、`start`、`end`、`line`、`column` を持つ `ParseError`）を持ちます。

入力時にはタブ、復帰文字、組み込み関数名と `(` の間の空白も拒否します。そのほかの拒否は次のとおりです。

| 入力 | 結果 |
| --- | --- |
| Excel の数値範囲外にあるゼロ以外の数値リテラル（`1E308`、`1E-310` など） | `StatusCode.ParserInvalidNumber`（計算時に `#NUM!` や `0` になる代わり） |
| 別のブックへの参照で、シート名、または範囲のどちらかの端のシート名が UTF-16 で 31 単位を超えるもの（`=[Src.xlsx]` に 32 文字のシート名と `!A1` を続けたものなど） | `StatusCode.ParserInvalidReference`。ファイルから読み込んだ数式では、そのような名前もファイルに保存されたとおりに保たれます |
| 参照ではないテキストへの `wb.parseReference(text)`（Python は `parse_reference`） | `null` を返さず `StatusCode.ParserInvalidReference` |

入力ファイルにすでに保存されていた不正な数式はラウンドトリップのため文字列を保持し、評価すると `#NAME?` になり、`getFormulaR1C1()` は `StatusCode.ParserUnexpectedToken` を投げます。数式設定メソッドがこの状態を作ることはありません。それ以外で `#NAME?` になるのは、構文は正しく未知の名前を参照している数式です。

### 範囲内のセルの読み取り

`ws.getCellsInRange(range?, cursor, limit)` は `{ cells, nextCursor }` を行順で返します。range は `CellRect` か `'A1:B2'` で、省略すると使用範囲です。各セルには `row`、`col`、`formula`、現在の値 `value`（ネイティブ値）があります。範囲は `firstRow`、`firstCol`、`lastRow`、`lastCol` で指定し、両端を含みます。

最初はカーソルを省略し、以後は `nextCursor` を渡して、`null` になったら終了します。`limit` を省略するか `0` にすると、最大 65,536 件を取得します。

数式、空白以外の値、スピル先のセルが対象で、書式だけの空白セルは含みません。Auto 計算モードでは、列挙の前に再計算待ちのセルを計算します。

Python の `ws.get_cells_in_range(range, cursor=None, limit=None)` は `CellRect` または A1 形式の文字列を受け取り、`cells` と `next_cursor` を持つ `CellsInRange` を返します。終了時のカーソルは `None` です。

カーソルはページ番号ではなく、続きから読み出すための値として扱ってください。JavaScript のカーソルは非負の安全な整数である必要があります。

`ws.getMergesInRange(range)` / `get_merges_in_range()` は指定矩形と交差する結合範囲を列挙します。

### 外部リンク

`wb.listExternalLinks()` / `wb.list_external_links()` は外部リンクレコードを `bookNumber` の順に列挙します。`bookNumber`（Python は `book_number`）は数式テキストの `[n]` の `n`（1 始まり）です。C 層では `fm_workbook_get_external_link_count` と `fm_workbook_get_external_link_at` を使います。

読み込んだブックは、Excel が開くときと同じく、リンクを最初に使われた順に番号付けします。

1. 定義名が先です。
2. 次にアクティブシート（最初のブックビューのアクティブなタブ、なければ最初のシート）のセルの数式です。
3. 続いてほかのシートの数式をタブの順に、行ごとにたどります。
4. どこからも使われていないリンクは最後になります。

このため番号はファイル内のパート名と一致しないことがあり、保存では各リンクのパートを自分の番号のパスに書き出します。条件付き書式や入力規則の数式など、エンジンが番号を振り直せない場所が指すリンクは、それより小さい番号のリンクとともに番号を保ちます。

セル、定義名、条件付き書式、入力規則の数式に未登録のブックを角括弧形式またはパス形式で書くと、既存リンクの番号を変えずにレコードを追加します。大文字・小文字だけが異なる既存ブックは同じレコードを再利用します。

### セルの列挙とストリーム

`ws.listCells(range?)` は、値または数式を持つセルを、使用範囲か 1 つの範囲（`CellRect` または `'A1:B2'`）について行優先の順に `RangeCell[]` で返します。各 `RangeCell` は `row`、`col`、`formula`、`value`（ネイティブ値）、`kind`（値の `ValueKind`）を持ちます。対象は数式セル、空でない値、スピル先のセルです。Python の `list_cells()` は `RangeCell` レコードを返します。

`setBlank` で書き込んだセルや書式だけのセルなど、空白のセルは含みません。`getCellsInRange` と違ってカーソルも上限もなく、シートのセルを列挙する方法はこれだけで、件数とインデックスの組はありません。

ブロックを密な配列で読むには `ws.getValues(range?)` / `get_values(range=None)`（[A1 アドレスとブロックの読み書き](/ja/api/wasm#a1) を参照）、書くには `ws.setValues(a1, values)` を使います。

`ws.getUsedRange()` / `get_used_range()` は値を持つセルを囲む `CellRect` を返し、空のシートでは `null`（`None`）です。

`ws.iterRows(range?)` / `iter_rows(range=None)` は使用範囲または 1 つの範囲を 1 行ずつ、ネイティブ値の配列として返します。格子全体を作らずに処理できます（`for (const row of ws.iterRows('A1:C100'))`）。

ブロックの読み取り `getValues`、`getTypedValues`、`getCellsInRange`、`iterRows`、`listCells` は既定値が共通で、範囲を省略するか `null` にすると使用範囲を指します。使用範囲のないシートでは、行もセルもなく、ページは空です（`getValues` は `[]` を返します）。

読み取りの使い分けは次のとおりです。

| 読み取り | 用途 |
| --- | --- |
| `getValues` | 空白も含めてすべての位置に値の入った密な格子が欲しいとき |
| `getTypedValues(range?)` / `get_typed_values(range=None)` | `getValues` の要素を型付きの `Value` にしたものが欲しいとき |
| `listCells` | 中身のあるセルだけを列挙したいとき |
| `iterRows` | 行を保持せずに順に流したいとき |
| `getCellsInRange` | 大きな範囲をカーソルと上限でページングしたいとき |

## 構造編集 {#structure}

行・列の挿入 / 削除は影響を受ける数式を自動で書き換えます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1], [2], [3]])
ws.setFormula('D1', '=SUM(A1:A3)')
ws.insertRows(1, 2) // first row, last row: two rows
console.log(ws.getFormula('D1'), ws.getValue('D1')) // =SUM(A1:A5) 6
ws.deleteColumns(0, 0) // first column, last column: one column
console.log(ws.getFormula('C1')) // =SUM(#REF!)
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[1], [2], [3]]
    ws["D1"] = "=SUM(A1:A3)"
    ws.insert_rows(1, 2)  # first row, last row: two rows
    print(ws.get_formula("D1"), ws["D1"])  # =SUM(A1:A5) 6.0
    ws.delete_columns(0, 0)  # first column, last column: one column
    print(ws.get_formula("C1"))  # =SUM(#REF!)
```

:::

挿入 / 削除範囲とともに移動する参照は、`$` で固定した参照を含めてシフトされます。これは数式をコピーするときの相対参照の動きとは異なる、構造編集による書き換えです。残る範囲は必要に応じて縮小・拡張されます。

削除された領域に入ってしまった参照はシフト先がないため、繰り上がってきた別のセルを指すのではなく `#REF!` になります。挿入した行や列がセル単位の書式を引き継ぐと、書式だけを持つセルが作られることがあります。

データテーブル、レガシー配列ブロック、ピボットテーブルを分断する行・列の挿入 / 削除、またはそれらやテーブルをグリッドの端より先へ押し出す挿入 / 削除は、Excel と同じく `StatusCode.PreconditionFailed` で拒否され、ワークブックは変更されません。ブロック全体を削除する場合は、ブロックごと削除されます。

下のパネルでは、これらの呼び出しを実際のシートに対して実行できます。セルを選ぶと対象の行 / 列がそれに追随し、数式の一覧は操作の前後にワークブックから読み直しています。書き換えられた数式も、壊れた数式も、エンジンが保持しているテキストそのものです。

<StructureDemo />

### 継承と移動するレコード

挿入した行は直上の行から行スタイル、ユーザー設定の高さ、セル単位の書式、スパークラインを引き継ぎます。挿入した列は左隣の列から幅、列スタイル、セル単位の書式、スパークラインを引き継ぎます。非表示状態とアウトラインレベルは引き継ぎません。先頭の行または列への挿入には隣接する行・列がないため、引き継ぎはありません。

構造編集では、可逆保存のために保持している範囲も移動します。

- `x14` の条件付き書式と入力規則
- スパークライングループ
- 保護範囲
- シナリオ
- 並べ替えの状態
- ウォッチ式
- エラー無視の範囲
- Web 公開範囲

行や列の挿入、削除では、フォームコントロールと埋め込み OLE オブジェクトも Excel と同じく `.xlsx` と `.xlsb` の両方で移動します。ワークシート上のコントロールとオブジェクトのアンカー、描画パーツのアンカー、従来の VML 図形が一緒に動きます。

セルに合わせて移動とサイズ変更をするオブジェクトは四隅をそれぞれ移動し、移動だけをするオブジェクトは前にあるセルとともにずれ、行と列の数で見た大きさは変わりません。セルに合わせて移動とサイズ変更をするオブジェクトは、削除がそのすべての行、またはすべての列にかかると、VML の図形と、そのオブジェクトだけが使っていたパーツとともに削除されます。

### セルの挿入と削除 {#cells-shift}

`ws.insertCells(range, shift)` と `ws.deleteCells(range, shift)`（Python は `insert_cells`、`delete_cells`）は、行や列の全体ではなく、シートの一部をずらします。`range` は `CellRect` か A1 形式の範囲、`shift` は `CellShift` です。挿入は `Down` か `Right`、削除は `Up` か `Left` を指定します（`ws.insertCells('B2:C3', CellShift.Down)`、Python は `CellShift.DOWN`）。

挿入は `range` の位置に空のセルを作り、帯のうち `range` の端からグリッドの終端までのセルを、`range` の高さまたは幅だけ動かします。帯は、`Down` では `range` の列、`Right` では `range` の行です。削除はセルを取り除き、帯の残りを詰めます。

すべての列を含む範囲は `insertRows` / `deleteRows`、すべての行を含む範囲は `insertColumns` / `deleteColumns` と同じ動作です。

#### 参照

参照が移動するのは、帯をまたぐ方向の範囲が帯の内側に収まっているときだけです。

- 端より先にある参照は移動します。
- 端をまたぐ参照は広がり（挿入）または縮み（削除）ます。
- 帯をまたぐ参照、列全体の参照、行全体の参照はアドレスが変わりません。
- 削除されるセルの内側に収まる参照は `#REF!` になります。

#### 条件付き書式と入力規則の範囲

移動する領域をまたぐ条件付き書式と入力規則の範囲は、移動する部分の周りで分割され、移動した部分は 1 つの長方形になる片と結合します。Excel が保存する範囲と同じです。`B2:D4` の規則に対して `C3` を挿入すると、次の範囲になります（ここでは位置の順に並べています）。

| シフト | 結果の範囲 |
| --- | --- |
| `Right` | `B2:D2 B3:E3 B4:D4` |
| `Down` | `B2:D2 B3:B4 C3:C5 D3:D4` |

<DiagramGrid :regions="[
  { range: 'B2:D2', label: 'B2:D2', tone: 'card' },
  { range: 'B3:E3', label: 'B3:E3', tone: 'alt' },
  { range: 'B4:D4', label: 'B4:D4', tone: 'card' }
]" label="B2:D4 の規則に対して C3 を Right で挿入した後の、B2:D2、B3:E3、B4:D4 への分割。" caption="Right: B2:D4 の規則に対して C3 を挿入した後に残る範囲。" />

<DiagramGrid :regions="[
  { range: 'B2:D2', label: 'B2:D2', tone: 'card' },
  { range: 'B3:B4', label: 'B3:B4', tone: 'alt' },
  { range: 'C3:C5', label: 'C3:C5', tone: 'card' },
  { range: 'D3:D4', label: 'D3:D4', tone: 'alt' }
]" label="B2:D4 の規則に対して C3 を Down で挿入した後の、B2:D2、B3:B4、C3:C5、D3:D4 への分割。" caption="Down: B2:D4 の規則に対して C3 を挿入した後に残る範囲。" />

範囲が保存される順序は Excel に合わせてあり、規則の種類によって異なります。移動しただけの範囲も同じように結合します。

範囲の端での挿入では、挿入したセルに隣接する手前のセル（`Down` なら真上のセル、`Right` なら左隣のセル）をすべて規則の範囲が覆っていれば、挿入したセルも範囲に含めます。そのため、複数の範囲で 1 つの長方形を敷き詰めている場合、その内側への挿入は 1 つの範囲への挿入と同じ結果になります。

#### そのほかの内容

ノートとスレッドコメントはセルと一緒に移動します。領域の内側にある結合セルは移動し、領域をまたぐ結合セルは解除されます。挿入したセルは、上のセル（`Down`）または左のセル（`Right`）の書式を引き継ぎます。行や列のレイアウト、改ページ、描画のアンカー、シートビューは動きません。

#### 失敗

| 条件 | 結果 |
| --- | --- |
| 挿入に `Up` / `Left`、削除に `Down` / `Right` を指定した | `StatusCode.InvalidArgument` |
| enum にない値を指定した | `StatusCode.InvalidArgument` |
| 列全体の範囲に `Down`（行全体の範囲に `Right`）を指定した | `StatusCode.InvalidArgument` |
| 領域が帯の外へ延びるテーブル、複数セルの配列数式、データテーブルに触れる | `StatusCode.PreconditionFailed`、ワークブックは変更されない |
| 領域がピボットテーブルをまたぐ | `StatusCode.PreconditionFailed`、ワークブックは変更されない |
| 挿入によって値や数式を持つセルがグリッドの外へ押し出される | `StatusCode.PreconditionFailed`、ワークブックは変更されない |

## テーブルと AutoFilter {#tables-and-autofilter}

テーブルは専用のページで説明しています。[テーブルと AutoFilter](/ja/workbook/tables-autofilter) を参照してください。

## アドホック数式評価 {#ad-hoc-formula-evaluation}

アドホック評価は、数式をどこにも書き込まずに「このセルでこの数式は何を返すか」を求めます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1, 2]])
console.log(ws.evaluateFormula('C1', '=A1+B1')) // 3
console.log(ws.evaluateFormula('C1', '=SEQUENCE(2)')) // [ [ 1 ], [ 2 ] ]
console.log(ws.evaluateFormulaArray('C1', '=A1+B1')) // [ [ 3 ] ]
console.log(ws.evaluateTypedFormula('C1', '=A1+B1')) // { kind: 1, number: 3 }
console.log(formulon.evaluateFormula('=SEQUENCE(1,2)')) // [ [ 1, 2 ] ]
```

```python run [Python]
import formulon
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B1"] = [[1, 2]]
    print(ws.evaluate_formula("C1", "=A1+B1"))  # 3.0
    print(ws.evaluate_formula("C1", "=SEQUENCE(2)"))  # [[1.0], [2.0]]
    print(ws.evaluate_formula_array("C1", "=A1+B1"))  # [[3.0]]
    print(ws.evaluate_typed_formula("C1", "=A1+B1"))  # Value(NUMBER, 3.0)
    print(formulon.evaluate_formula("=SEQUENCE(1,2)"))  # [[1.0, 2.0]]
```

:::

この呼び出しはワークブックを変更せず、依存関係グラフにも登録されません。そのため、評価した数式が後の編集で再計算待ちになることもありません。

### 戻り値の形

`ws.evaluateFormula(cell, formula)` はネイティブ値を返します。結果が 1 つの値（1x1 の配列を含む）ならスカラー、それ以外はネイティブ値の 2 次元配列なので、`=SEQUENCE(3)` は 3 行を返します。`ws.evaluateFormulaArray()` / `evaluate_formula_array()` は常に 2 次元配列を返し、`evaluateTypedFormula` / `evaluateTypedFormulaArray` は型付きの `Value` を返します。

アンカーのセル自身を読む数式は、Excel の Evaluate と同じく、どの計算モードでもそのセルの現在の値を読みます。循環参照にはなりません。数式が依存関係グラフに入らないためです。解析できない数式は、`setFormula` と同じく `parseError` を持つ `FormulonError` を投げます。同じ数式を実際のセルに書き込めば通常どおりスピルします。詳しくは [動的配列](/ja/workbook/dynamic-arrays) を参照してください。

新しい 1 シートのワークブックに対して評価するのは、モジュール関数の `formulon.evaluateFormula(formula)`（Python は `formulon.evaluate_formula(formula)`）です。自分のシートに対しては評価しません。

### 条件付き書式の判定式

`ws.evaluateCfFormula(row, col, anchorRow, anchorCol, formula)`（Python は `evaluate_cf_formula()`）は、条件付き書式の判定式を同じく読み取り専用で評価します。さらにルールの起点から相対参照をずらし、Excel の判定規則を適用するので、そのセルで実際のルールを評価した結果と一致します。どちらも `boolean` を返します。

| 判定式の結果 | 変換後 |
| --- | --- |
| エラー、空白、文字列、数値ゼロ | `false` |
| それ以外の数値 | `true` |

下のパネルで試せます。数式を入力すると値と値の種類を確認でき、ワークブックのタブでは小さなサンプルシートに対して評価できます。`=1/0` のような数式は、例外ではなくエラー値として返ります。

<FormulaEvalDemo />

通常の編集経路とアドホック経路は異なる問いに答えます。前者はあとで読み返せる値を確定させ、後者は使い捨ての「もし」問い合わせです。

<DiagramFlow :steps="[
  { label: 'setFormula()', note: '数式をセルに書き込む' },
  { label: 'getValue()', note: '再計算待ちのセルを計算してから値を読む' }
]" label="通常の編集経路: setFormula、getValue" caption="通常の経路はあとで読み直せる値を確定させますが、アドホックな経路は確定させません。" />

<DiagramFlow :steps="[
  { label: 'ws.evaluateFormula()', note: '変更なし・依存関係グラフへの登録なし' },
  { label: 'ネイティブ値の結果', note: 'スカラー、または 2 次元配列' }
]" label="アドホック経路: evaluateFormula、読み取り専用、ネイティブ値" caption="アドホックな経路は使い捨ての仮計算で、評価した内容が後の編集で再計算待ちになることはありません。" />

::: tip 実装済み関数を実行時に確認する
WASM / Native Node の `formulon.listFunctionNames()`、Python の `formulon.list_function_names()`、MCP の `formulon_function_lookup` は、実行時に登録されている関数を列挙できます。静的なドキュメントを読むより、対象 Excel バージョンに合わせて毎回確認するほうが確実です。

関数選択 UI を作る場合は、`formulon.mergeFunctionMetadata()`（両方の npm パッケージの `Formulon` オブジェクトが公開）/ `formulon.merge_function_metadata()`（Python）で、ホストが用意したローカライズ済みの説明をエンジンのメタデータに重ねられます。優先順位は、ロケール別の上書き、エントリの既定値、エンジンの値の順です。
:::

## 次に読むもの

- [名前・結合・ハイパーリンク・アウトライン](/ja/workbook/names-links) ─ 定義名、結合、ハイパーリンク、アウトラインのレベル、シート保護
- [書式とワークブック設定](/ja/workbook/styles) ─ セルの書式、名前付きセルスタイル、ワークブックの設定と保護
- [再計算](/ja/workbook/recalculation) ─ 編集がいつ値に反映されるか
- [コメントと画像](/ja/workbook/comments-images) ─ スレッドコメント、ユーザー、描画オブジェクト、画像のアンカー
- [図形・スライサー・スパークライン](/ja/workbook/shapes-sparklines) ─ 図形、テキストボックス、コネクタ、テーブルスライサー、スパークライングループ
- [API 一覧](/ja/api/surfaces) ─ 各バインディングが公開する範囲の比較
- [`Table` ハンドル](/ja/api/wasm#table-handle)（[Python](/ja/api/python#table-handle)） ─ `insertRows`、`insertColumns` などテーブルのメンバー
- [互換性 / エラー](/ja/compatibility/errors) ─ 不正入力時の挙動
