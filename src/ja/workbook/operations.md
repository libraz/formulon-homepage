---
description: WASM、Native Node、Python の API で行うワークブックの構造編集です。シート、セル、行と列、名前、結合、テーブル、スタイル、印刷設定を扱います。
---

# ワークブック操作

`Workbook` と `Sheet` のハンドルは、セルの変更と再計算に加えて、構造編集も扱います。WASM、Native Node、Python は同じ C ABI に沿って広い API を公開し、CLI は再計算と調査に絞っています。シート、名前、テーブル、スタイル、設定などワークブック全体に関わる操作は `wb` で呼び、1 枚のシートを対象にする操作は `ws = wb.sheet(key)` で得た `Sheet` ハンドルで呼びます。呼び出しが失敗すると、以下に示す `StatusCode` を `code` に持つ `FormulonError` が投げられます。Python では `StatusCode.INVALID_SHEET_NAME` のように大文字のスネークケースで表します。

::: info 用語: 0 始まりの座標
バインディングは `Sheet` ハンドル上の `(row, col)` をすべて 0 から始まる整数で扱います。`Sheet1!A1` は `wb.sheet(0)` 上の `(0, 0)` です。ロケール依存のアドレス解析を避け、C ABI と一致させるためです。セルを引数に取るメソッドは、座標の組の代わりにそのシートの A1 文字列 1 つも受け取ります（`ws.setValue('A1', 42)`）。矩形を取るメソッドは `'A1:B2'` も受け取ります。シート名付きの文字列や、1 セルを期待する位置の複数セルの文字列は `StatusCode.InvalidArgument` を投げます。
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

名前なしの `addSheet()`（Python は `add_sheet()`）は、プロファイルの最初のシート名に、2 から始まる未使用の最小の番号を付けた名前（`Sheet2`、`Tabelle2`）を大文字小文字を区別せずに付けます。`addSheet` と `sheet.rename` は、空の名前、31 UTF-16 単位を超える名前、`: \ / ? * [ ]` のいずれかを含む名前、先頭または末尾がアポストロフィの名前を `StatusCode.InvalidSheetName` で拒否します。大文字小文字を区別せずに他のシートと重複する名前は `StatusCode.AlreadyExists`（Python は `AlreadyExistsError`）で拒否します。既定を含む `win-*` の Excel プロファイルでは、大文字小文字を問わず `History` も拒否します。Mac プロファイルは Mac 版 Excel と同じく受け付けます。先頭または末尾にアポストロフィがある名前を持つ `.xlsx` / `.xlsb` ファイルは、Excel が開けないため `StatusCode.IoSheetCorrupt` で読み込みに失敗します。

`wb.activeSheet()` はワークブックが開くシートの `Sheet` ハンドルを返し、`wb.setActiveSheet(sheet)` で変更します。Python では `active_sheet()` と `set_active_sheet(sheet)` です。アクティブなシートはシートの挿入、削除、移動に追随し、設定すると `tabSelected` もそのシートへ移ります。`<bookViews>` のないワークブックは、Excel と同じく最初のシートをアクティブとして返します。読み込みでは Excel の開くときの規則も適用します。非表示のアクティブシートは、そのシートだけ表示に戻します。完全に非表示のシートがアクティブなら、最初の表示中のシートをアクティブにします。選択されていないアクティブシートは、ただ 1 つの選択タブになります。非表示または完全非表示のシートは `StatusCode.PreconditionFailed` で拒否されます。アクティブなシートを非表示にするか削除すると、右隣の表示中のシートが、なければ左側で最も近い表示中のシートがアクティブになります。表示中の唯一のシートを非表示にするか削除する操作は `StatusCode.PreconditionFailed` で失敗し、ワークブックは変更されません。唯一のシートの削除も同じです。

Excel プロファイルから作成したワークブックに追加したシートは、最初のシートの行メトリクス、ページ余白、`phoneticPr` を引き継ぎます。これらは作成時点で固定されるため、後からプロファイルを変更（`wb.setProfileId()` / `wb.set_profile_id()`）しても、追加するシートが受け取る内容は変わりません。プレーンなワークブックと読み込んだワークブックは、何も引き継がないシートを追加します。

`wb.copySheet(source, { insertBefore, newName })` はシートを複製し、新しい `Sheet` を返します。`insertBefore` はシート、名前、位置（`SheetRef`）のいずれかで、コピーはその前に入ります。省略、`null`、シート数のいずれかなら最後のシートの後ろに追加されます。Python は `copy_sheet('Data', insert_before=None, new_name='Data copy')` です。`addSheet(name?, { insertBefore? })` も同じ方法で新しいシートを置き、`Sheet.move(insertBefore)` はシートを移動します。`insertBefore` は移動前の並びでの位置で、`null` なら末尾に移し、自分自身の前や次のシートの前への移動は何も変えません。`ws.getTabColor()` はタブの色を `Color` で返し、色がなければ `null` です。`ws.setTabColor(color)` は `'#RRGGBB'` 文字列か `Color` を受け取り、`null` で色を外します。Python では `get_tab_color()` と `set_tab_color()` です。`wb` はシートを順に返すイテラブルで、`for (const ws of wb)`、`for ws in wb` と書けます。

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

読み出し値はネイティブ値です。空白セルは `null`（Python は `None`）、数値は数値（Python は `float`）、ほかに真偽値、文字列、`ExcelError`、2 次元配列が返ります。種類が重要な場合は、`kind` を持つ型付きの `Value` を返す `getTypedValue` / `get_typed_value` を使います。たとえば空白セルと空文字列の区別です。Auto 計算モードでは、読み出しの前に再計算待ちのセルを計算するので、編集と読み出しの間に `recalc()` は要りません。詳しくは [再計算](/ja/workbook/recalculation) を参照してください。

`ws.setValue(cell, value)`（Python は `ws["A1"] = value`）は、数値、文字列、真偽値、`null`、`Date`（Python は `date`、`datetime`、`time`）を、対応する型付きの設定メソッドで保存します。`=` で始まる文字列は数式で、`setFormula` と同じ経路で入力され、同じ失敗の仕方をします。`'='` だけの文字列は構文エラーです。`+`、`-`、`@`、全角の `＝` で始まる文字列は文字列として保存されます。信頼できないテキストは、必ず文字列として保存する `ws.setText(cell, text)` / `set_text` に渡してください。

`Date` や Python の日付は、ワークブックの日付システム（`getDate1904()`）に従ったシリアル値で保存されます。セルの書式が標準のときは日付の書式も付き、0 時ちょうどの日付は組み込みの ID 14、日時は ID 22、Python の `time` は `h:mm:ss`（ID 21）になります。ID 14 と 22 の中身はプロファイルによって変わり、en-US では `m/d/yy` と `m/d/yy h:mm`、ja-JP では `yyyy/m/d` と `yyyy/m/d h:mm` です。数値書式がすでにあるセルはそれを保ちます。JavaScript は `Date` をローカルのゲッター（`getFullYear()` から `getSeconds()`。ミリ秒は切り捨て）で読みます。Python が naive な `datetime` を読むのと同じです。`ws.getDate(cell)` / `get_date` は、ローカルの日時の成分がシリアル値の暦の成分と一致する `Date`（Python は `datetime`）を返すので、`ws.setValue(cell, ws.getDate(cell))` は同じ値を書き戻します。夏時間の切り替えで存在しないローカル時刻は `Date` コンストラクターと同じ規則で解決し、存在する時刻がずれることはありません。空のセルでは `null` を返し、数値でないセルでは `InvalidArgument` を投げます。

::: tip 数式を設定しても、その場では計算されない
`setFormula()` はモデルを書き換えるだけで、次に値を読むまでそのセルは再計算待ちです。再計算待ちのセルがあるかどうかは `wb.hasDirtyCells()`（Python は `has_dirty_cells()`）で分かります。Manual 計算モードでは、`recalc()` を呼ぶまでセルは `null` と読まれます。
:::

`ws.setError(cell, errorCode)`（Python は `set_error`）は、`#N/A` のような Excel のエラーリテラルをセルの値として保存します。`ErrorCode` は必須で、省略したコードは `#NULL!` として書かれず、拒否されます。読み取ると `ExcelError` が返ります。

## 範囲を調べる {#inspect-a-range}

`ws.getFormula(row, col)`（または `ws.getFormula('B3')`）は入力時の文字列ではなく、Excel が保存する表記へ正規化した A1 形式の数式を返します。たとえば、`1.50` は `1.5`、数値リテラルに接する単項の `+5` は `5` になり、Excel が削除する空白も取り除かれます。動的配列以前の数式には Excel の暗黙の交差 `@` が含まれます。`@` の位置は Excel が保存する位置と同じです。`LOOKUP` や `INDEX` の配列の引数の中には付かず、演算式に対する `INDEX` の前には付きます（`=@INDEX(A1:A5*2,3)`）。この正規化は定義名、条件付き書式、入力規則の数式にも適用されます。戻り値には常に先頭の `=` が付きます。`ws.getFormulaR1C1(row, col)` は保存された数式を解析して、セルを基準にした R1C1 形式で返します。こちらも先頭に `=` が付きます。どちらも文字列を返し、数式がない場合は `null` です。Python は `get_formula()` / `get_formula_r1c1()` を使い、文字列か `None` を返します。

公開されている数式設定メソッドは、空でない不正な数式をワークブックへ変更を加える前に拒否します。セル数式、定義名、条件付き書式の数式、入力規則の数式では、パーサーのステータス（1000〜1014。多くは `StatusCode.ParserUnexpectedToken`）の `FormulonError` を投げ、`parseError`（`{ code, start, end, line, column }`）を伴います。`code` は `ParseErrorCode`、`start` と `end` は渡したテキストへの UTF-16 オフセットです。Python は `FormulaSyntaxError`（`FormulonError` かつ `ValueError` で、`InvalidArgumentError` ではありません）を送出し、`parse_error`（`code`、`start`、`end`、`line`、`column` を持つ `ParseError`）を持ちます。入力時にはタブ、復帰文字、組み込み関数名と `(` の間の空白も拒否します。Excel の数値範囲外にあるゼロ以外の数値リテラル（`1E308`、`1E-310` など）は、計算時に `#NUM!` や `0` になる代わりに `StatusCode.ParserInvalidNumber` になります。`wb.parseReference(text)`（Python は `parse_reference`）は、参照ではないテキストに `null` を返さず `StatusCode.ParserInvalidReference` を投げます。入力ファイルにすでに保存されていた不正な数式はラウンドトリップのため文字列を保持し、評価すると `#NAME?` になり、`getFormulaR1C1()` は `StatusCode.ParserUnexpectedToken` を投げます。数式設定メソッドがこの状態を作ることはありません。それ以外で `#NAME?` になるのは、構文は正しく未知の名前を参照している数式です。

`ws.getCellsInRange(range?, cursor, limit)`（range は `CellRect` か `'A1:B2'` で、省略すると使用範囲）は `{ cells, nextCursor }` を行順で返します。各セルには `row`、`col`、`formula`、現在の値 `value`（ネイティブ値）があります。範囲は `firstRow`、`firstCol`、`lastRow`、`lastCol` で指定し、両端を含みます。最初はカーソルを省略し、以後は `nextCursor` を渡して、`null` になったら終了します。`limit` を省略するか `0` にすると、最大 65,536 件を取得します。数式、空白以外の値、スピル先のセルが対象で、書式だけの空白セルは含みません。Auto 計算モードでは、列挙の前に再計算待ちのセルを計算します。

Python の `ws.get_cells_in_range(range, cursor=None, limit=None)` は `CellRect` または A1 形式の文字列を受け取り、`cells` と `next_cursor` を持つ `CellsInRange` を返します。終了時のカーソルは `None` です。カーソルはページ番号ではなく、続きから読み出すための値として扱ってください。JavaScript のカーソルは非負の安全な整数である必要があります。`ws.getMergesInRange(range)` / `get_merges_in_range()` は指定矩形と交差する結合範囲を列挙します。

`wb.listExternalLinks()` / `wb.list_external_links()` は外部リンクレコードをファイル内の順序で列挙し、各レコードは数式テキストの `[n]` の `n`（1 始まり）を `bookNumber`（Python は `book_number`）として持ちます。C 層では `fm_workbook_get_external_link_count` と `fm_workbook_get_external_link_at` を使います。セル、定義名、条件付き書式、入力規則の数式に未登録のブックを角括弧形式またはパス形式で書くと、既存リンクの番号を変えずにレコードを追加します。大文字・小文字だけが異なる既存ブックは同じレコードを再利用します。

`ws.listCells(range?)` は、値または数式を持つセルを、使用範囲か 1 つの範囲（`CellRect` または `'A1:B2'`）について行優先の順に `RangeCell[]` で返します。各 `RangeCell` は `row`、`col`、`formula`、`value`（ネイティブ値）、`kind`（値の `ValueKind`）を持ちます。対象は数式セル、空でない値、スピル先のセルです。`setBlank` で書き込んだセルや書式だけのセルなど、空白のセルは含みません。Python の `list_cells()` は `RangeCell` レコードを返します。`getCellsInRange` と違ってカーソルも上限もなく、シートのセルを列挙する方法はこれだけで、件数とインデックスの組はありません。ブロックを密な配列で読むには `ws.getValues(range?)` / `get_values(range=None)`（[A1 アドレスとブロックの読み書き](/ja/api/wasm#a1) を参照）、書くには `ws.setValues(a1, values)` を使います。

`ws.getUsedRange()` / `get_used_range()` は値を持つセルを囲む `CellRect` を返し、空のシートでは `null`（`None`）です。`ws.iterRows(range?)` / `iter_rows(range=None)` は使用範囲または 1 つの範囲を 1 行ずつ、ネイティブ値の配列として返します。格子全体を作らずに処理できます（`for (const row of ws.iterRows('A1:C100'))`）。

ブロックの読み取り `getValues`、`getTypedValues`、`getCellsInRange`、`iterRows`、`listCells` は既定値が共通で、範囲を省略するか `null` にすると使用範囲を指します。使用範囲のないシートでは、行もセルもなく、ページは空です（`getValues` は `[]` を返します）。

読み取りの使い分けは次のとおりです。空白も含めてすべての位置に値の入った密な格子が欲しいときは `getValues`、中身のあるセルだけを列挙したいときは `listCells`、行を保持せずに順に流したいときは `iterRows`、大きな範囲をカーソルと上限でページングしたいときは `getCellsInRange` を使います。`getTypedValues(range?)` / `get_typed_values(range=None)` は `getValues` の要素を型付きの `Value` にしたものです。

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

挿入 / 削除範囲とともに移動する参照は、`$` で固定した参照を含めてシフトされます。これは数式をコピーするときの相対参照の動きとは異なる、構造編集による書き換えです。残る範囲は必要に応じて縮小・拡張されます。削除された領域に入ってしまった参照はシフト先がないため、繰り上がってきた別のセルを指すのではなく `#REF!` になります。挿入した行や列がセル単位の書式を引き継ぐと、書式だけを持つセルが作られることがあります。

データテーブル、レガシー配列ブロック、ピボットテーブルを分断する行・列の挿入 / 削除、またはそれらやテーブルをグリッドの端より先へ押し出す挿入 / 削除は、Excel と同じく `StatusCode.PreconditionFailed` で拒否され、ワークブックは変更されません。ブロック全体を削除する場合は、ブロックごと削除されます。

下のパネルでは、これらの呼び出しを実際のシートに対して実行できます。セルを選ぶと対象の行 / 列がそれに追随し、数式の一覧は操作の前後にワークブックから読み直しています。書き換えられた数式も、壊れた数式も、エンジンが保持しているテキストそのものです。

<StructureDemo />

挿入した行は直上の行から行スタイル、ユーザー設定の高さ、セル単位の書式、スパークラインを引き継ぎます。挿入した列は左隣の列から幅、列スタイル、セル単位の書式、スパークラインを引き継ぎます。非表示状態とアウトラインレベルは引き継ぎません。先頭の行または列への挿入には隣接する行・列がないため、引き継ぎはありません。構造編集では、可逆保存のために保持している範囲も移動します。対象は `x14` の条件付き書式と入力規則、スパークライングループ、保護範囲、シナリオ、並べ替えの状態、ウォッチ式、エラー無視の範囲、Web 公開範囲です。行や列の挿入、削除では、フォームコントロールと埋め込み OLE オブジェクトも Excel と同じく `.xlsx` と `.xlsb` の両方で移動します。ワークシート上のコントロールとオブジェクトのアンカー、描画パーツのアンカー、従来の VML 図形が一緒に動きます。セルに合わせて移動とサイズ変更をするオブジェクトは四隅をそれぞれ移動し、移動だけをするオブジェクトは前にあるセルとともにずれ、行と列の数で見た大きさは変わりません。セルに合わせて移動とサイズ変更をするオブジェクトは、削除がそのすべての行、またはすべての列にかかると、VML の図形と、そのオブジェクトだけが使っていたパーツとともに削除されます。

### セルの挿入と削除 {#cells-shift}

`ws.insertCells(range, shift)` と `ws.deleteCells(range, shift)`（Python は `insert_cells`、`delete_cells`）は、行や列の全体ではなく、シートの一部をずらします。`range` は `CellRect` か A1 形式の範囲、`shift` は `CellShift` です。挿入は `Down` か `Right`、削除は `Up` か `Left` を指定します（`ws.insertCells('B2:C3', CellShift.Down)`、Python は `CellShift.DOWN`）。挿入は `range` の位置に空のセルを作り、帯（`Down` では `range` の列、`Right` では `range` の行）のうち `range` の端からグリッドの終端までのセルを、`range` の高さまたは幅だけ動かします。削除はセルを取り除き、帯の残りを詰めます。すべての列を含む範囲は `insertRows` / `deleteRows`、すべての行を含む範囲は `insertColumns` / `deleteColumns` と同じ動作です。

参照が移動するのは、帯をまたぐ方向の範囲が帯の内側に収まっているときだけです。端より先にある参照は移動し、端をまたぐ参照は広がり（挿入）または縮み（削除）ます。帯をまたぐ参照、列全体の参照、行全体の参照はアドレスが変わりません。削除されるセルの内側に収まる参照は `#REF!` になります。移動する領域をまたぐ条件付き書式と入力規則の範囲は、部分ごとの範囲に分割されます。ノートとスレッドコメントはセルと一緒に移動します。領域の内側にある結合セルは移動し、領域をまたぐ結合セルは解除されます。挿入したセルは、上のセル（`Down`）または左のセル（`Right`）の書式を引き継ぎます。行や列のレイアウト、改ページ、描画のアンカー、シートビューは動きません。

挿入に `Up` / `Left`、削除に `Down` / `Right` を指定した場合、enum にない値を指定した場合、列全体の範囲に `Down`（行全体の範囲に `Right`）を指定した場合は、`StatusCode.InvalidArgument` を送出します。領域が帯の外へ延びるテーブル、複数セルの配列数式、データテーブルに触れる場合、ピボットテーブルをまたぐ場合、挿入によって値や数式を持つセルがグリッドの外へ押し出される場合は、`StatusCode.PreconditionFailed` を送出し、ワークブックは変更されません。

## 名前・結合・ハイパーリンク・アウトライン {#names-merges-hyperlinks-and-outlines}

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[10], [20], [30]])
wb.setDefinedName({ name: 'Sales', formula: 'Sheet1!$A$1:$A$3' }) // workbook scope
wb.setDefinedName({ name: 'Rate', formula: '0.1', scope: 0 }) // local to sheet 0
ws.setFormula('B1', '=SUM(Sales)*(1+Rate)')
ws.addMerge('A5:C5')
ws.setHyperlink({ target: 'https://formulon.libraz.net', display: 'Docs', range: 'A6' })
ws.setHyperlink({ target: null, display: 'Back to top', location: 'Sheet1!A1', range: 'A7' })
ws.setRowHidden(2, 2, true) // first row, last row
ws.setColumnOutline(3, 5, 1) // first column, last column, level
console.log(ws.getValue('B1')) // 66
```

```python run [Python]
from formulon import DefinedNameInput, HyperlinkInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[10], [20], [30]]
    wb.set_defined_name(DefinedNameInput("Sales", "Sheet1!$A$1:$A$3"))  # workbook scope
    wb.set_defined_name(DefinedNameInput("Rate", "0.1", scope=0))  # local to sheet 0
    ws["B1"] = "=SUM(Sales)*(1+Rate)"
    ws.add_merge("A5:C5")
    ws.set_hyperlink(HyperlinkInput(range="A6", target="https://formulon.libraz.net", display="Docs"))
    ws.set_hyperlink(HyperlinkInput(range="A7", target=None, display="Back to top", location="Sheet1!A1"))
    ws.set_row_hidden(2, 2, True)
    ws.set_column_outline(3, 5, 1)
    print(ws["B1"])  # 66.0
```

:::

- `wb.setDefinedName({ name, formula, scope, comment, hidden })` は名前を 1 つ書き込みます。`scope` にシート（`SheetRef`: 番号、名前、`Sheet`）を渡すとそのシートに限定した名前になり、省略するか `null` にするとワークブックスコープです。名前の数式は先頭の `=` の有無を問わず受け付け、読み戻しでは `=` が付きます。`==` で始まる数式は `StatusCode.ParserUnexpectedToken` で、空の数式は `StatusCode.InvalidArgument` で拒否されます（名前の削除は `wb.removeDefinedName(name, scope?)` を使います）。`wb.listDefinedNames()` は名前を `scope`（ワークブックスコープなら `null`、それ以外は名前を限定したシートの番号）付きで列挙し、`wb.getDefinedName(name, scope?)` は 1 件を返します（なければ `null`）。`scope` は `setDefinedName` と同じ値を受け取ります。Python では `set_defined_name(DefinedNameInput(...))`、`list_defined_names()`、`get_defined_name(name, scope=None)` を使います。
- 名前は Unicode の単純なケースフォールディングで比較されるため、`Budget` と `BUDGET` は同じ名前で、数式の `=ä` は名前 `Ä` に解決されます。テーブル、テーブルスタイルとセルスタイル、保護範囲、ピボット、スライサー、ユーザーを含め、名前を持つすべてのコレクションが同じ規則に従います。
- `comment` と `hidden` は同じレコードの一部です。同じスコープに既にある名前を書き込むと名前全体が置き換えられるため、省略した `comment` や `hidden` は既定値（コメントなし・表示）に戻ります。数式だけを変える場合も属性を渡し直してください。
- `ws.listMerges()` はシート上の結合をすべて返します。`ws.removeMerge(range)`（`'A1:B2'` も可）は範囲と重なる結合をすべて削除し、重なるものがなければ `StatusCode.NotFound` を投げます。`ws.clearMerges()` はすべてを削除します。
- `ws.setHyperlink(link)`（Python は `set_hyperlink`）は、`link.range` とまったく同じ範囲を対象とするハイパーリンクを設定します。`range` は必須です。同じ範囲のリンクがあればその位置で置き換え、なければ末尾に追加するので、Excel と同じく範囲の重なるリンクが共存します。ハイパーリンクは、外部リンクなら `target` に URL を渡し、ブック内のリンクなら `target` を `null` にして `location` に A1 形式の移動先を渡します。`ws.listHyperlinks()` は追加した順（読み込み直後はファイルの順）にリンクを返し、各リンクに `range` があり、ブック内のリンクの `target` は `null` です。`ws.getHyperlink(cell)` はそのセルを含むリンクのうち最も早く追加されたものを返します。`ws.removeHyperlink(range)` は範囲と交わるリンクをすべて、それぞれ丸ごと削除し、交わるリンクがなければ `StatusCode.NotFound` を投げます。`ws.clearHyperlinks()` はすべてを削除します（`clear*` は消すものがなければ何もしません）。`ws.removeHyperlinkAt(index)` はリンクを 1 つ削除し、`ws.insertHyperlinkAt(index, link)` は指定した位置にリンクを 1 つ挿入します（Python は `remove_hyperlink`、`remove_hyperlink_at`、`insert_hyperlink_at`）。`index` は `listHyperlinks()` が返す順序での位置です。セルのスタイルと保存されるリンク先は [ハイパーリンクの範囲](#hyperlink-ranges) で説明します。
- `ws.setRowHidden()` / `setColumnHidden()` と `setRowOutline()` / `setColumnOutline()` は両端を含む範囲 `(first, last, ...)` を受け取り、変えるのはレイアウトだけです。アウトラインレベルは Excel が保存できる最大の 7 までの 0〜7 で、それより大きい値は `StatusCode.InvalidArgument` で失敗します。通常の数式は上の `SUM` のように非表示行も読みます。非表示行を除くのは `SUBTOTAL` の 101〜111 です。
- `ws.setRowCollapsed()` / `setColumnCollapsed()`（Python は `set_row_collapsed()` / `set_column_collapsed()`）は、アウトライングループを要約する行または列に `collapsed` フラグを設定し、`ws.listRowOverrides()` / `ws.listColumnOverrides()` もこの値を報告します。`<sheetFormatPr outlineLevelRow outlineLevelCol>` は保存のたびに（XLSX も XLSB も）最も深い行・列のレベルから導出されるため、Excel ではアウトラインの記号が表示されます。
- `ws.getSheetProtection()` は `<sheetProtection>` のレコードを返し、シートが保護されていなければ `null` を返します。`ws.setSheetProtection(input)` はレコード全体を置き換え、`ws.setSheetProtection(null)` は保護を外します。`ws.updateSheetProtection(patch)` は書いたキーだけを変更します。`allow*` フラグの初期値は Excel の既定値で、ロックされたセルとロックされていないセルの選択は許可、それ以外は不許可です。そのため `ws.setSheetProtection({ allowFormatCells: true })` はシートを保護したうえで、書式設定も許可します。エンジンはフラグを保持するだけで、ロックは強制しません。

Python では各メソッドの snake_case 名を使います。

## レイアウト・書式・メタデータ {#layout-styles-and-metadata}

`Workbook.createDefault()`（および `fm_workbook_create_default`）は、Excel の最小スタイル表から始まります。フォント、罫線、セルスタイルのインデックス `0` と、塗りつぶしのインデックス `0`（`none`）、`1`（`gray125`）が最初から存在します。そのため、重複しない最初の `wb.ooxml.addFont()` / `wb.ooxml.addBorder()` は `1`、新しい最初の `wb.ooxml.addFill()` は `2` を返します。CJK ロケールの `createForProfile()` ではインデックス `1` にふりがなフォントがすでに存在する場合があるため、スタイル表が空だと仮定せず、返り値のインデックスを使ってください。

パーツ単位のメンバー（フォント、塗り、罫線、数値書式、XF の各テーブル、差分書式、パススルーパーツ）は `wb.ooxml` に、セル・行・列の XF インデックスやワークシート要素の XML 断片は `ws.ooxml` にあります（Python は `wb.ooxml.get_font(...)`、`ws.ooxml.get_auto_filter_xml()`）。`wb.setDefaultFont()` はフォントスロット `0` を置き換えます。`wb.ooxml.setFont()` は既存の任意のフォントスロットをその場で置き換えます。`Font.scheme` は読み込み時にテーマフォントへのリンクを保ち、保存時にはテーマにリンクしたフォントを、プロファイルの文字体系に対するテーマのフォント名で書きます（[ファイル形式](/ja/workbook/file-formats#fonts-and-styles-in-a-saved-file)）。別のフォント名を指定し、`scheme` を指定しないフォントの部分更新（`updateCellFormat` の `font.name`）は、Excel がフォント名を変えたときと同じく `scheme` も `None` にします。テーマにリンクしたフォントは、保存している名前にかかわらずテーマのフォントで描かれるためです。サイズだけの更新や同じ名前の更新はリンクを保ち、`scheme` を指定すればそれが優先され、`charset` は指定しない限り保たれます。`setDefaultFont`、`wb.ooxml.setFont`、`addFont` は、渡したレコードをそのまま書きます。セルの実効書式には行や列の設定も使われますが、セルに明示したスタイル `0` はそれらに優先し、書式未設定とは区別されます。

`ws.updateCellFormat(range, patch)` は、セルの書式を設定する高レベルの方法です。1 回の呼び出しで、数値書式、フォント、塗り、罫線、配置、保護のパッチを範囲内のすべてのセルにマージし、`ws.getCellFormat(cell)` は結果の `CellFormat` を読み取ります。省略したキーは値を保ち、`null`（Python は `None`）は消去できるキーを消去します。列全体（`"D:D"`）、行全体（`"3:3"`）、シート全体の範囲は、その軸に書式を設定するので、あとからそこに入力したセルにも書式が付きます。同じ書式は 1 つのスタイルレコードを共有するため、`wb.ooxml` と `ws.ooxml` にある以下のインデックスを使う呼び出しは、`cellXfs` を自分で管理するコード向けです。列や行の書式は `ws.updateCellFormat('B:B', patch)`、`ws.updateCellFormat('3:3', patch)` で設定します。パッチ内の色は `'#RRGGBB'` 文字列か `Color` です。Python では `ws.update_cell_format(range, number_format=..., font={...})` と書きます。[値を読み書きする](/ja/tasks/cells#format-cells)も参照してください。

`ws.ooxml.setColumnXfIndex()` / `set_column_xf_index()` と `ws.ooxml.setRowXfIndex()` / `set_row_xf_index()` は、両端を含む列または行の範囲 `(first, last, xfIndex)`、または A1 形式の範囲（`'B:D'`、`'3:5'`）とインデックスでスタイル XF を設定します。`ws.ooxml.getColumnXfIndex(col)` と `getRowXfIndex(row)` はインデックスを読み戻し、なければ `null` です。`resetColumnXfIndex()` / `resetRowXfIndex()` はそのスタイル設定だけを削除し、範囲の幅または高さ、非表示、アウトラインの属性を保持します。後から書き込む未設定セルは列または行のスタイルを受け取り、両方が範囲を覆う場合は行のスタイルが優先されます。

`ws.ooxml.setCellXfIndex(row, col, 0)` は明示的な標準スタイルであり、行や列のスタイルに優先します。空白セルが存在するのは、そのセル自身の書式がある間だけです。自身の書式とは、既定以外の書式か、行または列の書式を上書きする明示的な既定の書式を指します。そのため、行や列の書式がない空白セルに `0` を設定しても何も保存されず、自身の書式を持たない空白セルに `setBlank` を使うとセルは削除されます。`ws.ooxml.resetCellXfIndex()` / `reset_cell_xf_index()` はセルの直接指定を削除し、空白セルが再び行または列のスタイルを継承できるようにします。その書式しか持たない空白セルは削除されます。行または列の書式が後で取り除かれた明示的な既定の書式は、メモリには残りますが保存されず、その削除の後に `restoreRangeXfs` を実行しても元には戻りません。値、数式、コメントは保持され、存在しないセルは作成されません。空白でないセルは既定 XF の所有を維持します。`ws.ooxml.getCellXfIndex(cell)`（Python は `get_cell_xf_index`）は、セル自身の XF インデックスを返します。内容があって自身の書式を持たないセルは `0` で、内容も自身の書式もない位置は `null`（`None`）です。行や列の書式を継承しているだけの空白セルも `null` になります。`ws.ooxml.listCellXfIndices(range?)`（Python は `list_cell_xf_indices`）は、自身の書式が `0` 以外のセルを書式付きの空白セルも含めて列挙します。`listCells` はこれらの空白セルを含みません。`ws.ooxml.getEffectiveStyle(row, col).source` / `get_effective_style(row, col).source` で、継承したスタイルとセルの直接指定を区別できます。

JavaScript の `wb.setCellStyle(record)` は `CellStyleInput` を受け取ります。必須は `name` だけで、`styleXfIndex`、`builtinId`、`outlineLevel`、`hidden`、`customBuiltin` は省略できます。`getCellStyle` が返す `CellStyle` はそのまま渡せます。Python は snake_case のフィールドを持つ `CellStyle` を `wb.set_cell_style()` に渡します。XF はセル XF ではなく、名前付きスタイルの基底を指定します。`wb.removeCellStyle(name)` / `remove_cell_style(name)` で名前付きスタイルを削除できます。この 3 つは組み込みスタイルを、保存されている名前でも、ワークブックのプロファイルの言語での名前でも見つけます。たとえば `getCellStyle('Comma')` と、`ja_JP` での `getCellStyle('桁区切り [0.00]')` は同じレコードを読みます。組み込みスタイルに対する `setCellStyle` は `builtinId` と `outlineLevel` を保ち、レコードの `builtinId` が異なる場合は `StatusCode.AlreadyExists` で失敗します。`wb.ooxml.setCellStyleXf()` は、変更したスロットを使う組み込みスタイルすべてに `customBuiltin` を付けます。Excel が組み込みスタイルの書式を編集したときと同じで、これにより保存時にもそのスタイルが残ります。保存時のスタイルの書き方は[ファイル形式](/ja/workbook/file-formats#fonts-and-styles-in-a-saved-file)を参照してください。テーマ、解決済みの色、実効書式、表示文字列は [表示とレイアウト](/ja/workbook/presentation) を参照してください。

ふりがなは `ws.getCellPhoneticRuns(row, col)` / `ws.setCellPhoneticRuns(row, col, runs)`（Python は `get_cell_phonetic_runs()` / `set_cell_phonetic_runs()`）で UTF-16 のテキスト範囲として順序付きで取得・設定できます。`ws.getCellPhoneticProperties()` / `ws.setCellPhoneticProperties()` は、ルビのフォント、かなの形式、配置を、読みとは別に制御します。セルの値を書き換えると、読みとプロパティの両方が消えます。

### 名前付きセルスタイル

名前付きセルスタイルは、Excel の「セルのスタイル」ギャラリーの項目です。書式を持つ `<cellStyleXfs>` 表のスタイル XF と、その XF に名前を付ける `CellStyle` レコードの 2 つで成り立ちます。スタイルを使うセルは、自分の XF の `styleXfIndex` でスタイルを指します。スタイル XF の表は `wb.ooxml` に、名前付きスタイルは `wb` にあります。

::: code-group

```js run [JavaScript]
import createFormulon, { HorizontalAlign, VerticalAlign } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)

const plain = {
  fillIndex: 0, borderIndex: 0, numFmtId: 0,
  horizontal: HorizontalAlign.General, vertical: VerticalAlign.Bottom, wrapText: false,
}
const fontIndex = wb.ooxml.addFont({ ...wb.ooxml.getFont(0), bold: true })
const styleXf = wb.ooxml.addCellStyleXf({ ...plain, fontIndex })
wb.setCellStyle({ name: 'Emphasis', styleXfIndex: styleXf })

// A cell XF that inherits from the style, applied to A1.
const cellXf = wb.ooxml.addCellXf({ ...plain, fontIndex, styleXfIndex: styleXf })
ws.setValue('A1', 'Total')
ws.ooxml.setCellXfIndex('A1', cellXf)
console.log(ws.getCellFormat('A1').font.bold) // true
```

```python run [Python]
import dataclasses

from formulon import CellStyle, CellXfInput, HorizontalAlign, VerticalAlign, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    plain = CellXfInput(
        font_index=0, fill_index=0, border_index=0, num_fmt_id=0,
        horizontal=HorizontalAlign.GENERAL, vertical=VerticalAlign.BOTTOM,
        wrap_text=False,
    )
    font_index = wb.ooxml.add_font(dataclasses.replace(wb.ooxml.get_font(0), bold=True))
    style_xf = wb.ooxml.add_cell_style_xf(dataclasses.replace(plain, font_index=font_index))
    wb.set_cell_style(CellStyle(name='Emphasis', style_xf_index=style_xf))

    # A cell XF that inherits from the style, applied to A1.
    cell_xf = wb.ooxml.add_cell_xf(dataclasses.replace(plain, font_index=font_index, style_xf_index=style_xf))
    ws['A1'] = 'Total'
    ws.ooxml.set_cell_xf_index('A1', cell_xf)
    print(ws.get_cell_format('A1').font.bold)  # True
```

:::

`wb.getCellStyle(name)` は名前に対応するレコードを返し、なければ `null`（Python は `None`）を返します。`listCellStyles()` は名前付きスタイルをファイルの順に列挙します。`wb.ooxml.listCellStyleXfs()` と `getCellStyleXf(index)` はスタイル XF の表を読み、既存の名前で `setCellStyle` を呼ぶとその項目を置き換えます。Python では `get_cell_style`、`list_cell_styles`、`list_cell_style_xfs`、`get_cell_style_xf` です。

`ws.setRowAutoHeight(first, last, heightPt)`（Python は `set_row_auto_height`）は、`first` 行から `last` 行までの自動高さのキャッシュとして、ポイント単位の `heightPt` を保存します。手動の高さを固定する `setRowHeight` と違い、行は内容とフォントに追従し続けます。2 つのインデックスの代わりに `'3:5'` のような範囲文字列も使えます。

### ワークブックの設定と保護

`<calcPr>` の設定には `wb` の型付きアクセサがあります。`getFullPrecision()` / `setFullPrecision()`（false は「表示桁数で計算」）、`getCalcOnSave()` / `setCalcOnSave()`、`getRefMode()` / `setRefMode()`（`RefMode.A1` または `RefMode.R1C1`）です。これらはワークブックの状態を記録するだけで、評価は変わりません。その他の `<calcPr>` 属性は再保存でも保持されます。`getLocation()` / `setLocation({ directory, fileName })`（Python は `get_location()` / `set_location(WorkbookLocationInput(file_name=..., directory=...))`）は、ワークブックの保存場所を `WorkbookLocation` として保持します。`fileName` は拡張子付きのファイル名、`directory` はフォルダーで、フォルダーのない名前だけなら `null` です。場所を設定するまで `getLocation()` は `null` で、バイト列から読み込んだ場合も未設定のままです。コマンドラインツールは入力パスを絶対パスにして設定し、`recalc -o` は保存の前に出力パスを設定します。場所はメタデータで、ファイルシステムには触れません。フォルダーは絶対パスで、POSIX（`/a/b`）、ドライブ（`C:\a\` は `C:/a` と読み戻されます）、UNC（`//server/share/a`）のいずれかの正規形で保存されます。相対フォルダーや、ブックの拡張子がないファイル名は `StatusCode.InvalidArgument` です。ファイル名を設定している間は、ワークブック自身の定義名への参照が `[0]!Name` ではなく `Book.xlsx!Name` と読まれ、数式に入力した `[Book.xlsx]Sheet1!A1` はこのワークブックを指し、外部リンクは作られません。フォルダーは `CELL("filename")`（フォルダーを設定するまでは `""`）、保存するファイルに書くフォルダーのパス、保存時のローカルのリンク先の相対形式に使われます。`wb.formatReference(range, { sheetName, absolute })`（Python は `format_reference(range, *, sheet_name=None, absolute=False)`）は、A1 文字列、`CellRect`、`ParsedReference` のいずれかの `range` を A1 形式のテキストにします。`sheetName` は修飾子を指定し（`ParsedReference` のシート名より優先されます）、`absolute` は `$` 付きで書きます。`getDate1904()` / `setDate1904()` は日付システムを読み取り、切り替えます。切り替えても保存済みのシリアル値は変換されないため、すべての日付が 1462 日ずれます。Python では `get_full_precision()`、`get_calc_on_save()`、`get_ref_mode()`、`get_date1904()` と、対応する `set_` メソッドを使います。

`getWorkbookProtection()` / `setWorkbookProtection(protection)` は `<workbookProtection>` を読み取り、置き換えます。引数は `WorkbookProtectionInput` で、どのキーも省略できます（省略したフラグは `false`、スピン回数は `0`、文字列は省略か `null` で未設定）。読み取りが返す `WorkbookProtection` はそのまま渡せます。キーは `lockStructure`、`lockWindows`、`lockRevision`、従来形式のパスワードハッシュ、`workbook*` と `revisions*` のアルゴリズム・ハッシュ・ソルト・スピン回数です。ハッシュはホストが計算した値のまま保存され、エンジンはロックを強制せず、レコードがモデル化していない属性は保持されます。すべて空のレコードを渡すと要素を削除します。Python では `get_workbook_protection()` / `set_workbook_protection()` で、`WorkbookProtectionInput` か `WorkbookProtection` を渡します。

シートの `<protectedRange>` は `ws.listProtectedRanges()` で列挙し、`ws.addProtectedRange(input)`、`ws.updateProtectedRange(protectedRange, patch)`、`ws.removeProtectedRange(protectedRange)` で管理します。`protectedRange` はエントリの番号か名前です。各エントリは `name`（空でなく、シート内で一意）、1 つ以上の `CellRect` か A1 形式の範囲（または A1 文字列 1 つ）を並べた `ranges`、パスワードハッシュ、アルゴリズム、ソルト、スピン回数、セキュリティ記述子のフィールドを持ちます。範囲は行・列の編集に追随して移動します。更新ではパッチに書いたキーだけが変わります。`ranges` を省略すると、エンジンが解析できなかった範囲も含めて保存済みの範囲が残り、空の `ranges` は `StatusCode.InvalidArgument` で失敗します。追加では `name` と `ranges` が必須で、ほかのキーは省略すると未設定です（`ProtectedRangeInput`）。1 から 255 の UTF-16 単位に収まらない `name` や 8,191 を超える矩形は、Excel と同じ上限で `StatusCode.InvalidArgument` になります。この上限を超える範囲をファイルから読み込んだ場合は、保存されているとおりに読み戻します。`.xlsx` の保護範囲にある `<securityDescriptor>` 子要素はセキュリティ記述子として読み込み、Excel と同じく属性として書き戻します。`listProtectedRanges()` で読んだ `ProtectedRange` はそのまま入力にもパッチにも渡せ、`null` で 5 つのパスワードフィールドのどれでも（`legacyPasswordHash` を含めて）消去できます。Python では `list_protected_ranges()`、`add_protected_range()`、`update_protected_range()`（キーワード専用で既定値は `UNCHANGED`）、`remove_protected_range()` です。

### テーブルと AutoFilter {#tables-and-autofilter}

WASM、Native Node、Python はシートでワークシートテーブルを作成できます。`ws.addTable(input)`（Python は `add_table()`）は `Table` ハンドルを返し、`ws.table(ref)` は既存のテーブルを取得し、`ws.listTables()` は一覧を返し、`ws.removeTable(ref)` は削除します。`ref` は、そのシート上のインデックス（`ws.listTables()` が返す位置）、`name`（`ws.removeTable('Sales')`）、または `Table` です。存在しない名前は `StatusCode.NotFound` を投げます。テーブル名はワークブック内で一意なので、`wb.table(name)` はどのシートのテーブルも名前で取得します。新しいテーブルは、`styleName` を省略するとワークブックの `tableStyleName` の既定値（`wb.updateTableStyleDefaults({ tableStyleName: 'TableStyleLight9' })`）を使い、未設定なら行の縞模様つきの `TableStyleMedium2` です。新しいピボットも同じ既定値から `pivotStyleName` を取ります。ハンドルは、テーブルの追加・削除、行や列の編集、テーブルの名前変更があっても対象のテーブルに追随します。テーブルを削除すると、`workbook` 以外のメンバーはすべて `StatusCode.NotFound` を投げます。テーブルの `columns` を指定する場合は `range` の列幅と一致させます。見出し行がある場合、文字が入っている見出しセルはその名前と一致している必要があり、空の見出しセルには名前が書き込まれます。`columns` を省略すると、列名は見出しセルから読み取られます。見出し行だけの `range` には下に空のデータ行が 1 行加わり、テーブルの列にある埋まったセルは下へ移動します。グリッドの最終行では `StatusCode.PreconditionFailed` を送出します。部分更新では省略したメタデータが保持され、既存テーブルの AutoFilter はテーブルの `range` だけを書き換えて追従します。

テーブルの作成と名前変更では、Excel が受け付けない `displayName` に `StatusCode.InvalidArgument` を投げます。対象は `T1` のようなセル番地、`R2D2`（ドイツ語のプロファイルでは `Z1S1x`）のように、プロファイルの R1C1 表記の参照で始まる名前、`TRUE` と `FALSE`、数字で始まる名前、空白を含む名前、ほかのテーブルや定義名がすでに使っている名前です。名前は Unicode の単純なケースフォールディングで比較するため、`Sales` と `SALES` は衝突します。作成時は、ほかのテーブル、ピボットテーブル、データテーブル、複数セルの配列数式に重なる範囲と、結合セルの途中で切れる範囲も拒否します。範囲内に収まる結合セルは、Excel と同じく結合を解除します。`table.update` でテーブルの `range` を変更する場合も同じ重なりを拒否し、新しい範囲に結合セルがあれば拒否します。先頭行は動かせず、見出し行のあるテーブルにはデータ行が 1 行以上必要です。

`table.name` は数式と `wb.table()` が使う名前で、`table.rename('Rev')` で変更します。`table.getProperties()` は `TableProperties` レコードを返し、真偽値の `headerRow` と `totalsRow`、各列の `totalsRowFunction`・`totalsRowLabel`・`totalsRowFormula`・`calculatedFormula` を含みます。Python の `table.get_properties()` も同じフィールドを返します。`table.getStyleOptions()` はテーブルの `<tableStyleInfo>`（`styleName`、`showFirstColumn`、`showLastColumn`、`showRowStripes`、`showColumnStripes`）を返し、`table.updateStyleOptions(patch)` は書いたキーだけを変更します。`styleName: null` でスタイルを外します。`table.renameColumn(column, name)`（Python は `rename_column`）は、0 始まりの位置で 1 列の名前を変更します。ヘッダーセルに上書き入力した場合と同じ動作で、最終的な名前を返します。空の名前にはプロファイルの `Column<N>` が付き、重複する名前には 2 以降で未使用の最小の番号が付き、その列への構造化参照は追従します。`table.update(patch)` はパッチに書いたキーだけを変更します。対象は `headerRow` / `totalsRow` フラグ、`columns`、そしてテーブルの大きさを変える `range`（A1 文字列か、テーブル自身のシートの `SheetRect`）です。Python では既定値が `UNCHANGED` のキーワード引数です。`table.update({ headerRow: false })` は、見出しのセルを書式ごと削除して範囲から先頭の行を外し、テーブルの AutoFilter を取り除きます。列名は残ります。オフの間、`[#Headers]` を指す参照は `#REF!` になり、データ行のないテーブルでは `StatusCode.PreconditionFailed` で拒否されます。`update({ headerRow: true })` は、1 行上がテーブルの列の範囲で空いていればそこに列名を書き込んでテーブルを上へ広げ、空いていなければテーブルの列を先頭のデータ行から 1 行下へ移動して、空いた行に列名を書き込みます。`table.update({ totalsRow: true })`（Python は `update(totals_row=True)`）は、テーブルの下に集計行を追加します。範囲は 1 行広がり、データ行はそのままで、新しい行に各列の集計セルが書き込まれます。一度も集計行を表示していないテーブルと、行の削除で集計行を失ったテーブルには、Excel と同じ既定値が入ります。先頭の列にはプロファイルの言語のラベル、最後の列には、データセルがすべて日付でない数値なら `Sum`、そうでなければ `Count` です（1 列だけのテーブルには関数だけが入ります）。それ以外のテーブルでは、各列に保存された設定が戻ります。テーブルの列の下にあるセルは、`CellShift.Down` を指定した `insertCells` と同じく 1 行下へ移動します。テーブルの列の下に、列をまたぐ結合、別のテーブル、ピボット、複数セルの配列数式、データテーブルがある場合は何も移動せず、すぐ下の行が空いていればその行を使います。空いていない場合と、テーブルがグリッドの最終行で終わっている場合は `StatusCode.PreconditionFailed` を送出し、何も変更しません。`update({ totalsRow: false })` は集計行を取り除き、範囲を 1 行縮めます。結果が変わらない切り替えは何もしません。パッチは先にトグルを見出し行、集計行の順に適用し、そのあとで `range` と `columns` を切り替え後の形に照らして検証します。`range` の先頭行が切り替え後の先頭行と異なると `StatusCode.InvalidArgument` になり、どこかで拒否されるとパッチは一切適用されません。`table.update({ columns })`（Python は `update(columns=[TableColumnPatch(...)])`）は、i 番目の要素で i 番目の列を変更します。キーは `totalsRowFunction`、`totalsRowLabel`、`totalsRowFormula`、`calculatedFormula` です。省略したキーは設定のまま変わらず、`null` は設定を消し、`{}` の列は変わりません。テーブルの列数より長い配列は `StatusCode.IndexOutOfRange` を送出します。`TableTotalsRowFunction.Custom` には空でない `totalsRowFormula` が必要で、空文字列は `StatusCode.InvalidArgument` です。読み取りが返す `TableColumn` も要素として渡せます（`name` は無視されます）。`totalsRowFunction` は `TableTotalsRowFunction`（`None`（0）、`Sum`、`Min`、`Max`、`Average`、`Count`、`CountNumbers`、`StdDev`、`Var`、`Custom`（9））です。集計行が表示されている間は、その列の集計セルが設定に追随します。組み込み関数なら `SUBTOTAL(109,Table[Column])` などの 1xx コード、カスタムなら指定した数式、それ以外ならラベルのテキストです。逆に集計セルへ書き込むと列の設定が変わります。文字列や数値はラベルに、エンジン自身が書く 1xx 番台の `SUBTOTAL` の数式はその関数に、それ以外の数式は `Custom` になり、セルを空にすると `None` になります。計算列は[テーブルに行と列を挿入する](/ja/tasks/tables#insert-rows-and-columns)で説明しています。`addTable({ totalsRow: true })` の `range` は、集計行をすでに含む範囲です。`ws.deleteRows` と `ws.deleteCells` は Excel のテーブルの規則に従います。見出し行を含み、テーブル全体は含まない範囲は `StatusCode.PreconditionFailed` を送出し、すべてのデータ行を含む範囲では先頭のデータ行が空の状態で残り、集計行を含む範囲は集計行をオフにして各列の集計の設定を消します（[テーブルから行を削除する](/ja/tasks/tables#delete-rows-from-a-table)）。

`table.update()` に `name` を渡すと（Python は `table.update(name=...)`、C は `fm_sheet_rename_table`）、テーブルの名前を変更し、旧名を使う構造化参照を、セルの数式、定義名、条件付き書式、入力規則、計算列と集計行の数式、グラフ系列の中で書き換えます。そのテーブルを元にしたピボットキャッシュも追随します。参照としてテーブル名だけを書いた式は書き換えず、更新は全か無かで適用されます。

`table.insertRows(first?, last?)` と `table.insertColumns(first?, last?)`（Python は `insert_rows`、`insert_columns`）は、Excel のテーブル行・テーブル列の挿入と同じように、テーブルの内側に行や列を挿入します。位置はシートの行・列ではなく、データ行とテーブル列の中で数えます。引数を省くと、集計行の上に 1 行、または最後の列の後ろに 1 列を追加します。動くのはテーブル自身の列（または行）にあるセルだけなので、テーブルの横にあるデータは動かず、数式と構造化参照は追従します。新しい行には計算列の数式が入り、新しい列の名前は左隣の列名かプロファイルの `Column<N>` から決まります。`first` が負か件数を超えると `StatusCode.IndexOutOfRange`、`last` が `first` より前かグリッドの外なら `StatusCode.InvalidArgument`、`first` を指定せずに `last` を渡すと `TypeError` です。集計行との関係と失敗する場合は [テーブルに行と列を挿入する](/ja/tasks/tables#insert-rows-and-columns) を参照してください。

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

ユーザー定義のテーブルスタイルとピボットテーブルスタイルは、`wb.listTableStyles()` で列挙し、`getTableStyle(name)` で名前を指定して読み、`setTableStyle(style)` で名前を指定して追加または置換し、`removeTableStyle(name)` で削除します。Python は `list_table_styles()`、`get_table_style()`、`set_table_style()`、`remove_table_style()` です。スタイルは、名前、使用できる対象を示す `table` / `pivot` フラグ（省略するとどちらも `true`）、書式を付けた領域ごとの `elements` の要素 `{ type, size?, dxfIndex? }` で構成されます。`type` は `TableStyleElementType`（`WholeTable`、`HeaderRow`、`FirstRowStripe` など）、`size` は縞の幅（省略すると 1）、`dxfIndex` は差分書式の指定です（`null` か省略は書式なしで領域だけを列挙します）。`setTableStyle` は `TableStyleInput` を受け取り、`getTableStyle` が返す `TableStyle` はそのまま渡せます。名前は組み込みのテーブル、ピボットテーブル、スライサーのスタイル名にできず、同じ種類の要素は 1 つまでです。要素の `dxfIndex` がワークブックの差分書式の数以上だと `StatusCode.IndexOutOfRange` で失敗します。読み込んだファイルのユーザー定義スタイルのうち、名前が組み込みスタイルと同じものは、デスクトップ版と同じく破棄し、その名前を指すテーブルとピボットテーブルは名前を保ちます。スタイルを削除すると、スタイルのフラグにかかわらず、そのスタイルを使っていたテーブルはすべて既定のテーブルスタイルに、ピボットテーブルはすべて既定のピボットテーブルスタイルに切り替わります。そのスタイルを指していた既定の指定は `TableStyleMedium2` / `PivotStyleLight16` に戻ります。`getTableStyleDefaults()` / `updateTableStyleDefaults({ tableStyleName, pivotStyleName })` はワークブックの既定のテーブルスタイル名とピボットテーブルスタイル名を読み書きします。`null` を渡すとその指定を削除し、空文字列は `StatusCode.InvalidArgument` で失敗します。

テーブルやピボットテーブルがスタイル名を受け取るところで、名前を検査します。`addTable`、`table.updateStyleOptions`、`pivot.updateStyleOptions`、`updateTableStyleDefaults` は、`table` / `pivot` フラグがその種類を除いているユーザー定義スタイルと、組み込みのスライサースタイルを `StatusCode.InvalidArgument` で拒否します。スタイル名を指定しない `addTable` と `addPivot` は、ワークブックの既定のスタイルがその種類を除いている場合に `StatusCode.PreconditionFailed` で失敗します。`setTableStyle` でスタイルを置き換えた結果、そのスタイルを使っているものの種類がフラグで除かれる場合は、`StatusCode.PreconditionFailed` で失敗し、何も変わりません。

ワークシート単位の AutoFilter XML は、完全な `<autoFilter>` 要素を不透明な値として扱えます。`ws.ooxml.getAutoFilterXml()` / `ws.ooxml.setAutoFilterXml()`（Python は `ws.ooxml.get_auto_filter_xml()` / `set_auto_filter_xml()`）で読み書きします。フィルター条件、並べ替え状態、拡張ペイロードはそのまま保持されます。空の値を渡すと AutoFilter を削除し、空でない値は完全な `<autoFilter>` 要素である必要があります。

WASM・Native Node・Python は、シートとテーブルの型付き AutoFilter も公開します。条件を設定するだけでは行の表示状態は変わりません。評価して結果を確認するか、適用して行を表示・非表示にします。設定・適用・条件の解除・フィルターの削除の違いは [フィルターと入力規則](/ja/workbook/filters-validation) を参照してください。

行・列の挿入 / 削除では、シートとテーブルの AutoFilter 範囲も対象データと一緒に移動します。編集で範囲全体がなくなった場合はフィルターを削除します。範囲内で列を挿入・削除すると、フィルター条件の列位置も移動します。

シートの表示状態は 3 状態です。JavaScript は `SheetVisibility.Visible`、`Hidden`、`VeryHidden` と `ws.setVisibility(visibility)`、Python は `ws.set_visibility(visibility)` を使います。`ws.getVisibility()` / `get_visibility()` が報告し、ビューのレコードに `visibility` キーはありません。列挙にない値は `StatusCode.InvalidArgument` を、表示中の唯一のシートを非表示にする操作は `StatusCode.PreconditionFailed` を投げます。

### ワークシートの印刷設定を作成する {#author-worksheet-print-settings}

`Sheet` ハンドルは、ページ設定、余白、印刷オプション、ヘッダー / フッター、印刷範囲、印刷タイトル、手動の行 / 列改ページを型付きの設定メソッド（`updatePageSetup()`、`updatePageMargins()`、`updatePrintOptions()`、`updateHeaderFooter()`、`setPrintArea()`、`setPrintTitles()`、`setRowBreak()`、`setColumnBreak()`）で設定できます。`setRowBreak(row, { first?, last?, manual? })` は行の前の改ページを設定し、`setRowBreak(row, null)` は削除します。`setColumnBreak` は列について同じように動きます。`update*` メソッドはパッチを受け取ります。省略したキーは値を保ち、ヘッダーとフッターの文字列は `null` か `''` で消去します。ほかのキーには消去の形がなく、`differentOddEven` や `leftIn` のようなフラグや数値に `null` を渡すと `TypeError` です。余白の単位はインチ（`leftIn`、`rightIn`、`topIn`、`bottomIn`、`headerIn`、`footerIn`）、印刷倍率は百分率（`scalePct`）です。`getPrintArea()` は、印刷範囲が未設定のとき `null` を返します。Python は対応する `update_page_setup()`、`update_page_margins()`、`update_print_options()`、`update_header_footer()`、`set_print_area()`、`set_print_titles()`、`set_row_break()`、`set_column_break()` を公開します。モデル化していない項目には `ws.ooxml.setPageSetupXml()` などの生の XML を設定するメソッドも使えますが、不正な断片は拒否します。ヘッダー / フッターのセクション文字列は Excel のデコード済み構文を受け取り、文字どおりのアンパサンドは `&&` と書きます。

各セッターには設定を読み戻すゲッターがあります。`getPageSetup()`、`getPageMargins()`、`getPrintOptions()`、`getHeaderFooter()`、`getPrintTitles()`（未設定なら `null`）で、Python では `get_page_setup()`、`get_page_margins()`、`get_print_options()`、`get_header_footer()`、`get_print_titles()` です。`ws.listRowBreaks()` と `ws.listColumnBreaks()` は改ページを `{ row, first, last, manual }` と `{ col, first, last, manual }` として列挙します（`first` と `last` は改ページが及ぶ範囲です）。`clearBreaks()` はすべてを削除します（Python は `list_row_breaks()`、`list_column_breaks()`、`clear_breaks()`）。型付きセッターが扱うワークシート要素の生の XML には、`ws.ooxml` に対応する読み取りメソッド `getPageMarginsXml()`、`getPrintOptionsXml()`、`getHeaderFooterXml()`、`getSheetPrXml()` があり、要素がなければ `null` を返します。書き込みは `set…Xml()` です（Python は `get_page_margins_xml()` など）。

`ws.ooxml.setRangeXfIndex(range, xfIndex)`（Python は `ws.ooxml.set_range_xf_index(range, xf_index)`）は、セルスタイルの XF インデックスを両端を含む矩形へ 1 回で適用します。空白セルはそれを自身の書式として持つため、空の帳票領域にも罫線を設定できます。書式付きの空白セルは行ごとに列の連続区間として保持するので、矩形が使うメモリは行数に比例します。行全体または列全体は行や列の書式として書き込み、セルは増えません。そのため、そこでの `getCellXfIndex` は `null` を返し、有効なスタイルにはその書式が出ます。`0` を設定すると、空白セルが残るのは行または列の書式を上書きする位置だけです。セル XF 表の範囲を超えるインデックスは `StatusCode.IndexOutOfRange` で、これが最初に検査されます。134,217,728 セルまでの矩形はどれも受け付け、それを超える矩形は、行全体または列全体の選択でなければ `StatusCode.SecurityResourceLimit`（Python は `SecurityError`）で失敗し、何も変更しません。

### 属性だけを変更する範囲スタイル

`ws.ooxml.getRangeXfBases(range)` / `get_range_xf_bases(range)` は、選択範囲のいずれかのセルが実際に解決するセル XF を昇順で返します。独自の XF を持つセルはその XF、それ以外のセルは行・列のスタイルまたは既定（`0`）のスタイルに解決します。選択範囲がすべて書式付きセルで覆われていれば `0` は含まれず、全域で行スタイルに隠れる列スタイルも含まれません。属性だけを変更する場合は、まずこの一覧を読み、`wb.ooxml.addFont()` / `wb.ooxml.addCellXf()`（Python は `add_font()` / `add_cell_xf()`）で変更後の XF を作り、変更前の XF から変更後の XF への `Map` を `ws.ooxml.remapRangeXfs(range, mapping)` に渡します（プレーンなオブジェクトは `TypeError` です）。Python の `remap_range_xfs(range, mapping)` は `{変更前の xf: 変更後の xf}` の辞書を受け取ります。取り消しが必要な操作では先に `snapshotRangeXfs()` / `snapshot_range_xfs()` を取得し、そのバイト列を `restoreRangeXfs()` / `restore_range_xfs()` に渡して書式状態を戻します。`ws.ooxml.getRangeXfBasesExcluding(range, excluded)`（Python は `get_range_xf_bases_excluding()`）は、`excluded` のセル（`CellAddress` か A1 形式のセル）を除いた基底の一覧を返します。そのセルをホスト側で解決する場合に使います。

再マッピングは対象となる行・列のスタイルと既存セルの XF を書き換えますが、値と数式は変更しません。通常の有限範囲では空白セルもすべて自身の書式を持ちます。行・列またはワークシート全体の選択は行や列の書式として書き込み、空白セルが自身の書式を持つのは、行が列より優先される関係で解決結果が変わる位置だけです。`0` に変換された空白セルは、行または列の書式を上書きする位置にだけ残ります。変換先がセル XF 表の範囲外なら `StatusCode.IndexOutOfRange`（最初に検査します）、範囲が 134,217,728 セルを超え、行全体または列全体の選択でもなければ `StatusCode.SecurityResourceLimit` で、どちらも状態を変更せずに失敗します。`snapshotRangeXfs`、`restoreRangeXfs`、`listCellXfIndices` にはセル数の上限がありません。大きな矩形の面積に比例する結果は、範囲を分けて読みます。`snapshotRangeXfs` が書くのはバージョン 2 の取得データで、書式付き空白セルの連続区間を記録します。`restoreRangeXfs` はバージョン 1 も受け付け、取得データとして正しくないバイト列は `StatusCode.InvalidArgument` です。

### 入力規則の既定値

`ws.addValidation()` / `add_validation()` で `allowBlank` を省略すると、Excel のダイアログと同じく JavaScript も Python も `true` を使います。空セルを拒否する場合は `allowBlank: false`（Python は `allow_blank=False`）を指定してください。`showInputMessage` と `showErrorMessage` の既定値も `true` です。`showInCellDropdown`（Python は `show_in_cell_dropdown`）は、セル内のリスト矢印を表示するとき `true` で、ファイルの `showDropDown` 属性とは逆の向きです。

入力候補は `ws.validateValue(row, col, value)` / `validate_value()` で保存せずに検証し、既存セルの違反は `ws.getInvalidCells(cursor, limit)` / `get_invalid_cells()` で調べられます（`getCellsInRange` と同じくページ単位で取得します）。編集を受け入れるかはホストが判断します。値を設定するメソッドは入力規則を強制しません。詳しくは [フィルターと入力規則](/ja/workbook/filters-validation) を参照してください。

### 条件付き書式

`ws.addCfRule()` / `add_cf_rule()` でルールを追加し、`ws.evaluateCfRange()` / `evaluate_cf_range()` で一致するセルを調べます。ルールの種類、差分書式、データバー、カラースケール、アイコンセット、`today` オプションについては [条件付き書式](/ja/workbook/conditional-formats) を参照してください。

### ハイパーリンクの範囲 {#hyperlink-ranges}

ハイパーリンクは `link.range` に指定した両端を含む矩形を対象とします。`range` は `CellRect` か A1 形式の範囲（1 セルなら `'B2'`）で、省略すると `TypeError` です。`ws.setHyperlink({ target, range: 'A1:C1' })`（Python は `ws.set_hyperlink(HyperlinkInput(range='A1:C1', target=...))`）は、まったく同じ範囲のリンクを置き換え、それ以外は末尾に追加するので、範囲が違っていて重なるリンクは共存します。読み出した `Hyperlink` は `range` を持ち、そのまま setter に渡せます。OOXML と XLSB のどちらでも範囲全体を保持します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const links = () => ws.listHyperlinks().map((link) => `${link.target} ${wb.formatReference(link.range)}`)

ws.setHyperlink({ target: 'https://example.com/a', range: 'A1' })
ws.setHyperlink({ target: 'https://example.com/b', range: 'A1' }) // same range: replaced
ws.setHyperlink({ target: 'https://example.com/c', range: 'A1:C1' }) // another range: appended
console.log(links()) // [ 'https://example.com/b A1', 'https://example.com/c A1:C1' ]
console.log(ws.getHyperlink('A1').target) // https://example.com/b
ws.removeHyperlink('A1') // removes both
console.log(ws.listHyperlinks().length) // 0
```

```python run [Python]
from formulon import HyperlinkInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]

    def links():
        return [f"{link.target} {wb.format_reference(link.range)}" for link in ws.list_hyperlinks()]

    ws.set_hyperlink(HyperlinkInput(range="A1", target="https://example.com/a"))
    ws.set_hyperlink(HyperlinkInput(range="A1", target="https://example.com/b"))  # same range: replaced
    ws.set_hyperlink(HyperlinkInput(range="A1:C1", target="https://example.com/c"))  # another range: appended
    print(links())  # ['https://example.com/b A1', 'https://example.com/c A1:C1']
    print(ws.get_hyperlink("A1").target)  # https://example.com/b
    ws.remove_hyperlink("A1")  # removes both
    print(len(ws.list_hyperlinks()))  # 0
```

:::

`setHyperlink` は範囲内のすべてのセルに Excel のハイパーリンクのセルスタイルを適用します。フォントは標準のフォントに下線とテーマの色 10 を付けたものに置き換わり、塗りつぶし、表示形式、罫線、配置、保護は保たれます。空白セルと結合で隠れたセルにも書式が付き、列全体の範囲なら列に書式が付きます。左上のセルが空なら、`display`、なければ保存したリンク先、それもなければ `location` がテキストとして入ります。値のあるセルはその値を保ちます。`display` を指定せず、左上のセルに別のテキストがある場合は、保存したリンク先がリンクの `display` になり、`location` だけのリンクではその `location` が `display` になります。`removeHyperlink` と `clearHyperlinks` は、削除したリンクの範囲のすべてのセルを既定の書式（セル書式 0）に戻します。残っている別のリンクが覆うセルも戻り、値はそのままです。134,217,728 セルを超え、列全体でも行全体でもない範囲では、この 3 つは `StatusCode.SecurityResourceLimit`（Python は `SecurityError`）で失敗し、何も変更しません。2,600,000 セルの `A1:Z100000` には書式が付きます。

`setHyperlink` はリンク先を Excel と同じ形で保存します。

- ユーザー情報を含まない http、https、ftp の URL は、スキームとホストを小文字にし、空のパスを `/` にし、予約されていない文字のパーセントエスケープを戻し、`#fragment` を `location` に移します（`HTTPS://Example.COM#Top` は `https://example.com/` と、`location` の `Top` として保存されます）。
- `mailto:` のリンク先は、スキームだけを小文字にします。
- POSIX のパスは `file:///...`、ドライブのパスは `file:///C:/...`、UNC のパスは `file:////server/...` になり、どれも `#fragment` を `location` に分けます。`%` を含む POSIX のパスは通常のパスのまま残し、`%20` だけを空白に戻します。
- 相対パスは、`wb.getLocation()` のフォルダーが設定されていればそれを基準に解決します。フォルダーを初めて設定したときは、保存済みの相対パスのリンク先もその時点で解決します。
- それ以外のリンク先は書いたとおりに保存し、ファイルを読み込んでもリンク先は変わりません。

保存時には、場所のフォルダーとフォルダーを共有するローカルのリンク先を相対形式で書きます。[保存したファイルのハイパーリンク](/ja/workbook/file-formats#hyperlinks-in-a-saved-file) を参照してください。

重なる複数のリンクから 1 つだけを削除するには、`listHyperlinks()` でその位置を調べて `removeHyperlinkAt` に渡します。`insertHyperlinkAt(index, link)` は何も置き換えず、`link.range` を必須とし、件数と同じ `index` を渡すと末尾に追加するので、削除したリンクを元の位置にそのまま戻せます。元に戻す操作に使えます。どちらもリストを編集するだけです。`insertHyperlinkAt` はリンク先を書いたとおりに保存してセルのテキストも書式も書かず、`removeHyperlinkAt` は書式を戻しません。そのため、`removeHyperlink` を元に戻す側でセルの書式を復元します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setHyperlink({ target: 'https://example.com/b', range: 'A1' })
ws.setHyperlink({ target: 'https://example.com/c', range: 'A1:C1' })

const index = ws.listHyperlinks().findIndex((link) => link.target === 'https://example.com/c')
const removed = ws.listHyperlinks()[index]
ws.removeHyperlinkAt(index)
console.log(ws.listHyperlinks().map((link) => link.target)) // [ 'https://example.com/b' ]
ws.insertHyperlinkAt(index, removed)
console.log(ws.listHyperlinks().map((link) => link.target)) // [ 'https://example.com/b', 'https://example.com/c' ]
```

```python run [Python]
from formulon import HyperlinkInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_hyperlink(HyperlinkInput(range="A1", target="https://example.com/b"))
    ws.set_hyperlink(HyperlinkInput(range="A1:C1", target="https://example.com/c"))

    index = [link.target for link in ws.list_hyperlinks()].index("https://example.com/c")
    removed = ws.list_hyperlinks()[index]
    ws.remove_hyperlink_at(index)
    print([link.target for link in ws.list_hyperlinks()])  # ['https://example.com/b']
    ws.insert_hyperlink_at(index, removed)
    print([link.target for link in ws.list_hyperlinks()])  # ['https://example.com/b', 'https://example.com/c']
```

:::

### ピボットキャッシュのワークシート参照

API で新しく作成したピボットテーブルは、保存前にキャッシュのワークシートソースを設定する必要があります。JavaScript では `PivotCache` ハンドルの `cache.setWorksheetSource({ range: 'A1:C10', sheet: 'Data' })`、Python では `cache.set_worksheet_source(PivotWorksheetSourceInput(range='A1:C10', sheet='Data'))` を使います（`sheet` はシート名のない `range` を修飾し、修飾済みの範囲のシートと食い違うと `StatusCode.InvalidArgument` で失敗します）。`setWorksheetSource(null)`（Python は `set_worksheet_source(None)`）でソースを消去します。`getWorksheetSource()` はキャッシュにソースがなければ `null` を返し、あれば `range`（`SheetRect`。参照がない、または存在しないシートを指す場合は `null`）と `name` を持つソースを返します。シートが空でも宣言した範囲があれば十分です。ワークシートソースのない新規キャッシュをピボットが使っていると、保存は失敗します。どのピボットも使っていないキャッシュは、保存したファイルに含まれません。ファイルから読み込んだキャッシュには対応するソース情報が残りますが、元がワークシート以外や外部ソースの場合もあります。

### ページ分割

`ws.getPagination()` は、印刷範囲、自動改ページと手動改ページ、物理ページ数を求めます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Region', 'Sales'], ['East', 10]])
ws.setPrintArea('A1:B2')
const result = ws.getPagination()
console.log(result.pageCount, result.printArea.length, result.rowBreaks, result.columnBreaks) // 1 1 [] []
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B2"] = [["Region", "Sales"], ["East", 10]]
    ws.set_print_area("A1:B2")
    result = ws.get_pagination()
    print(result.page_count, len(result.print_area), result.row_breaks, result.column_breaks)  # 1 1 [] []
```

```sh [CLI]
formulon paginate --sheet 0 input.xlsx
```

:::

結果の座標は 0 始まりで、印刷範囲は両端を含みます。結果には用紙、余白、印刷可能領域、倍率、ページ順、印刷タイトル、ページごとのレイアウト、手動改ページのフラグも含まれます。単位と配置の挙動は [表示とレイアウト](/ja/workbook/presentation) を参照してください。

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

この呼び出しはワークブックを変更せず、依存関係グラフにも登録されません。そのため、評価した数式が後の編集で再計算待ちになることもありません。`ws.evaluateFormula(cell, formula)` はネイティブ値を返します。結果が 1 つの値（1x1 の配列を含む）ならスカラー、それ以外はネイティブ値の 2 次元配列なので、`=SEQUENCE(3)` は 3 行を返します。`ws.evaluateFormulaArray()` / `evaluate_formula_array()` は常に 2 次元配列を返し、`evaluateTypedFormula` / `evaluateTypedFormulaArray` は型付きの `Value` を返します。アンカーのセル自身を読む数式は、自動計算では循環参照になり、そのセルに同じ数式を置いた場合と同じく 0 を返します。手動計算のとき、反復計算が有効なとき、`evaluateCfFormula` では、そのセルのキャッシュ値を読みます。数式が依存関係グラフに入らないためです。解析できない数式は、`setFormula` と同じく `parseError` を持つ `FormulonError` を投げます。同じ数式を実際のセルに書き込めば通常どおりスピルします。詳しくは [動的配列](/ja/workbook/dynamic-arrays) を参照してください。

新しい 1 シートのワークブックに対して評価するのは、モジュール関数の `formulon.evaluateFormula(formula)`（Python は `formulon.evaluate_formula(formula)`）です。自分のシートに対しては評価しません。

`ws.evaluateCfFormula(row, col, anchorRow, anchorCol, formula)`（Python は `evaluate_cf_formula()`）は、条件付き書式の判定式を同じく読み取り専用で評価します。さらにルールの起点から相対参照をずらし、Excel の判定規則（エラー、空白、文字列、数値ゼロは `false`、それ以外の数値は `true`）を適用するので、そのセルで実際のルールを評価した結果と一致します。どちらも `boolean` を返します。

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
WASM / Native Node の `formulon.listFunctionNames()`、Python の `formulon.list_function_names()`、MCP の `formulon_function_lookup` は、実行時に登録されている関数を列挙できます。静的なドキュメントを読むより、対象 Excel バージョンに合わせて毎回確認するほうが確実です。関数選択 UI を作る場合は、`formulon.mergeFunctionMetadata()`（両方の npm パッケージの `Formulon` オブジェクトが公開）/ `formulon.merge_function_metadata()`（Python）で、ホストが用意したローカライズ済みの説明をエンジンのメタデータに重ねられます。優先順位は、ロケール別の上書き、エントリの既定値、エンジンの値の順です。
:::

## 次に読むもの

- [再計算](/ja/workbook/recalculation) ─ 編集がいつ値に反映されるか
- [コメントと画像](/ja/workbook/comments-images) ─ スレッドコメント、ユーザー、描画オブジェクト、画像のアンカー
- [図形・スライサー・スパークライン](/ja/workbook/shapes-sparklines) ─ 図形、テキストボックス、コネクタ、テーブルスライサー、スパークライングループ
- [API 一覧](/ja/api/surfaces) ─ 各バインディングが公開する範囲の比較
- [`Table` ハンドル](/ja/api/wasm#table-handle)（[Python](/ja/api/python#table-handle)） ─ `insertRows`、`insertColumns` などテーブルのメンバー
- [互換性 / エラー](/ja/compatibility/errors) ─ 不正入力時の挙動
