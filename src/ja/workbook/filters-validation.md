---
description: UI を使わずにメモリ上のワークブックでオートフィルターの適用とデータ入力規則の検証を行い、フィルター状態と行の表示状態の違いを確認できます。
---

# フィルターと入力規則

型付き AutoFilter と入力規則の検証は、UI を使わずに表計算の判定を扱う API です。対象はメモリ上のワークブックで、行と列のインデックスは 0 始まりです。

<CellFeatureDemo feature="validation" />

## できること

- 行の表示状態を変えずに、型付き AutoFilter の条件を設定する: [設定、評価、適用、解除](#設定、評価、適用、解除)
- フィルターを評価して一致する行を確認するか、適用して残りを隠す: [設定、評価、適用、解除](#設定、評価、適用、解除)
- 値、ユーザー設定の条件、色、アイコン、並べ替えの状態で絞り込む: [AutoFilter のフィールド](#autofilter-のフィールド)
- 提案された値を、保存済みの規則に照らして検証する: [値の検証](#値の検証)
- 数式の規則とリストの規則を使う: [数式の規則](#数式の規則)、[リストの照合](#リストの照合)
- 規則を更新し、削除する: [規則の更新と削除](#規則の更新と削除)

## 型付き AutoFilter

シートのフィルターと入力規則は `Sheet` ハンドル（`ws = wb.sheet(key)`）のメソッドで、テーブルのフィルターは `Table` ハンドル（`table = ws.table(key)`）のメソッドです。

`ws.getAutoFilter()` と `table.getAutoFilter()` は `AutoFilter` を返し、フィルターがない場合は `null` です。

### AutoFilter のフィールド

`AutoFilter` は次のフィールドを持ちます。

| フィールド | 内容 |
| --- | --- |
| `range` | ヘッダー行を含む包含範囲（`CellRect`）です。`setAutoFilter` は JavaScript でも Python でも、`range` に `'A1:A3'` のような A1 形式の文字列を受け付けます。 |
| `columns` | 順序付きの `AutoFilterColumn` です。各 `columnOffset` は範囲の先頭列からのオフセットです。 |
| `sort` | 任意の並べ替え状態です。 |

`FilterKind` は `Values`、`Custom`、`Top10`、`Dynamic`、`Color`、`Icon` のいずれかを選び、対応するフィールドに値、日付グループ、演算子、しきい値、色、アイコンを指定します。`SortBy`、`SortMethod`、`DateTimeGrouping` は並べ替えと日付グループの状態を表します。

### ユーザー設定の条件

ユーザー設定の列は 1 つまたは 2 つの `conditions` を持ち、各条件は `ComparisonOperator` の `operator` と `<customFilter val>` のテキスト `value` からなります。ほかの種類では空で、これ以外の個数は `StatusCode.InvalidArgument` です。

演算子に使えるのは `Equal`、`NotEqual`、`LessThan`、`LessThanOrEqual`、`GreaterThan`、`GreaterThanOrEqual` です。`Between` と `NotBetween` は `StatusCode.InvalidArgument` で拒否されます。

### アイコン、色、並べ替えの条件

アイコンを指定しないアイコンフィルター（`iconIndex` を省略するか `null`）は、作成時のアイコンセットにかかわらず既定の `3Arrows` のセットとして読み込み、Excel と同じ形で保存します。`.xlsx` では `iconId` のない `iconSet="3Arrows"`、`.xlsb` ではセットもアイコンも持たない形です。

並べ替え条件の `descending` は真偽値です。

色フィルターや並べ替え条件の `dxfIndex` は、ワークブックの差分書式の数より小さくなければなりません。超えると、条件付き書式のルールと同じく `setAutoFilter` は `StatusCode.IndexOutOfRange` で失敗します。ファイルに保存された、数を超えるインデックスは未設定として読み戻されるため、読み込んだファイルでも `setAutoFilter(getAutoFilter())` は成功します。

### 設定、評価、適用、解除

AutoFilter の定義、条件に合う行の判定、行の表示状態は別々に管理されます。

| 操作 | フィルター定義の変更 | 行の表示状態の変更 | 計算状態 |
| --- | --- | --- | --- |
| `setAutoFilter` | 条件を置き換える | 変更しない | 行の表示状態に依存する数式が再計算待ちになる |
| `evaluateAutoFilter` | 変更しない | 変更せず、データ行ごとの一致結果を返す | 変更しない |
| `applyAutoFilter` | 変更しない | 不一致の行を隠し、一致する行を表示する | `SUBTOTAL` などの数式セルを再計算待ちにする。次の読み出しで再計算される |
| `clearAutoFilterCriteria` | 条件を消す | すべてのデータ行を表示する | 行の表示状態に依存する数式が再計算待ちになる |
| `setAutoFilter(null)` | 定義を削除する | 現在の表示状態を保持する | 行の表示状態に依存する数式が再計算待ちになる |

これらの操作自体は再計算を行いません。状態を変更した後は、Auto 計算モードなら次の読み出しで、フィルターや行の表示状態に依存する数式が再計算されます。Manual モードでは先に `recalc()` を呼んでください。

| 呼び出し | 動作 |
| --- | --- |
| `setAutoFilter` | シートのフィルターを置き換えますが、行の表示状態は変更しません。 |
| `evaluateAutoFilter` | 読み取り専用です。データ行の先頭行 `firstRow` と各行の条件一致を示す `match` 配列を持つ `AutoFilterEval` を返します。 |
| `applyAutoFilter` | 条件に合わない行を非表示にし、一致する行を表示して、`SUBTOTAL` や `AGGREGATE` などの依存式を再計算待ちにします。次の読み出しで値が再計算されます。シートにフィルターがなければ `StatusCode.NotFound` を投げます。 |
| `clearAutoFilterCriteria` | 条件を削除して全データ行を表示します。 |
| `setAutoFilter(null)` | 定義を削除しますが、表示状態は変更しません。定義がなければ何もしません。 |

`Table` にも同じ名前の 5 つのメンバーがあります（`getAutoFilter`、`setAutoFilter`、`evaluateAutoFilter`、`applyAutoFilter`、`clearAutoFilterCriteria`）。Python は snake_case です。

型付きの書き込みでは、モデルが解釈しない `xr:uid`、`calendarType`、`extLst`、その他の AutoFilter 属性も保持します。通常の形式で読み込んだ日付グループの条件は、Excel と同じく、その形式のまま `.xlsx` と `.xlsb` に書き戻します。

### バインディングの名前

| 呼び出し | C | Python |
| --- | --- | --- |
| `getAutoFilter` | `fm_sheet_get_auto_filter` | `get_auto_filter` |
| `setAutoFilter` | `fm_sheet_set_auto_filter` | `set_auto_filter` |
| `evaluateAutoFilter` | `fm_sheet_evaluate_auto_filter` | `evaluate_auto_filter` |
| `applyAutoFilter` | `fm_sheet_apply_auto_filter` | `apply_auto_filter` |
| `clearAutoFilterCriteria` | `fm_sheet_clear_auto_filter_criteria` | `clear_auto_filter_criteria` |

`fm_sheet_set_auto_filter(wb, sheet, NULL)` はフィルターを削除し、Python では `set_auto_filter(None)` が削除します。テーブル用には `fm_sheet_*_table_auto_filter` を使います。WASM と Native Node のメソッド名は camelCase です。

### 文字列の照合と順序

文字列の一致、カスタム条件、AutoFilter の並べ替えは、ワークブックで選択した Excel プロファイルを使います。

- すべての `mac-*` プロファイルは、比較、並べ替え、検索、グループ化、AutoFilter で各ロケールの Mac Excel 実測照合順序に従います。
- `win-*` プロファイルは Windows Excel 365 ja-JP で実測した Windows の単語順に従います。

プロファイルは実行時のワークブック状態であり、ファイルには保存されません。読み込み後に対象プロファイルを再適用してください。比較の種類と例は [テキスト照合](/ja/compatibility/text-collation) を参照してください。

値リストの一致では、フィルターの項目とセルの表示文字列の先頭・末尾から U+0020 の ASCII 空白だけを削除します。タブ、ノーブレークスペース（U+00A0）、全角スペース（U+3000）は意味のある文字として残ります。

`LessThan`、`LessThanOrEqual`、`GreaterThan`、`GreaterThanOrEqual` の条件値に `*` や `?` を含むカスタムのテキスト条件は、Excel と同じくパターンの一致で判定します。

| 演算子 | 残す値 |
| --- | --- |
| `LessThanOrEqual` | パターンに一致するテキスト値 |
| `GreaterThan` | 一致しないテキスト値 |
| `GreaterThanOrEqual` | すべてのテキスト値 |
| `LessThan` | 何も残しません |

数値は常に残りません。

`*` や `?` を含まないテキストに `NotEqual` で入力した条件には Excel のリテラル比較フラグが付き、条件のテキストを `~` も含めて書かれたとおりに比較します。そのため `<>~B` は `~B` を持つ行を隠し、`B` を持つ行を残します。このフラグは `.xlsb` に保存され、`.xlsb` から読み戻されます。

## 入力規則の検証

0〜100 を許可する規則に対して、候補の数値を試せます。検証だけでは A1 の値は変わりません。「直接書き込む」では、規則外の値もエンジンに保存できることを確認できます。規則違反の入力を拒否するアプリケーションでは、書き込み前に検証結果を確認してください。

<ValidationDemo />

### 保存済みの規則

`ws.listValidations()` は保存済みの規則を読み取り、`ws.addValidation(rule)` は規則を追加してその ID を返します。

ID は不透明な `ValidationId` で、各レコードの `id` に入ります。ワークブックを開いている間は行や列の編集をまたいで有効で、読み込みのたびに振り直されます。

| 規則のフィールド | 内容 |
| --- | --- |
| `ranges` | A1 形式の文字列、`CellRect`、またはそれらの配列です。 |
| `type` | `ValidationType`（`Whole`、`Decimal`、`List`、`Date`、`Time`、`TextLength`、`Custom`）です。 |
| `operator` | `ComparisonOperator`（`Between`（0）、`NotBetween`、`Equal`、`NotEqual`、`LessThan`、`LessThanOrEqual`、`GreaterThan`、`GreaterThanOrEqual`（7））です。条件付き書式の `cellIs` ルールとオートフィルターの条件も同じ表を使います。 |
| エラースタイル | `ValidationErrorStyle`（`Stop`、`Warning`、`Information`）です。 |

読み戻した規則の `type` には `enumName(ValidationType, 3)` で `'List'` を得られます（Python は `enum_name`）。

規則の数式は先頭の `=` の有無を問わず受け付け、読み戻しでは `=` が付きます。`==` で始まる数式は `StatusCode.ParserUnexpectedToken` で拒否され、解析できない数式はパーサーのステータスと `parseError` を伴って失敗します。

### 値の検証

`ws.validateValue(cell, value)` は、`setValue` と同じ形（数値、文字列、真偽値、`null`、`Date`、`Value`）で渡した値を保存せずに指定セルへ適用される規則を検証します。

結果には `valid`、`ruleId`、`errorStyle` が含まれ、セルを覆う規則がなければ `ruleId` と `errorStyle` は `null`、`valid` は `true` です。規則が重なる場合は、保存順で最初の規則が適用されます。

`ws.getInvalidCells(cursor, limit)` は、現在の値が規則に違反する入力済みセルを行優先順で返し、続きの取得に使う `nextCursor` を返します（`getCellsInRange` と同じページ送りです）。既存のワークブックを検査する場合は `getInvalidCells()` を使います。

値の設定は入力規則を自動で強制しません。ホスト側で `validateValue()` を呼び、その結果を見て、受け付ける値だけ別の操作で書き込む必要があります。

### 数式の規則

カスタム式、リストの参照元、規則の境界値などの数式は、検証対象セルを読む箇所で入力候補の値に置き換えて評価します。範囲参照や間接参照から対象セルを読む場合も同じです。それ以外のセル値は保存済みのままで、検証によってワークブックが変更されることはありません。たとえば、A 列のセルに `5` を入力する検証では、`COUNTIF($A:$A,5)>0` は候補値の `5` を参照します。

範囲を受け取る関数に渡さずに計算の中で使った範囲は、Excel が入力規則の数式を読むのと同じく、どのセルを検証する場合も左上のセルとして読みます。`A1:A3` が 1、2、3 のとき、`SUM($A$1:$A$3*2)>5` はすべての値を拒否します。`SUM($A$1:$A$3)` や `COUNTIF` のように範囲を受け取る関数に渡した範囲は、範囲全体を読みます。

### リストの照合

`"Open,Closed"` のようなインラインリストでは、Excel が表示する文字列の先頭・末尾から U+0020 の空白を削除して比較します。リストの解析時には各コンマの直後にある U+0020 も削除します。

文字列の一致は大文字・小文字と幅を含めて完全一致です。数値として読める表示文字列とリスト項目は実行中のプロファイルで数値としても比較するため、`01`、全角の `１`、`1e0` は `1` に一致し、パーセント表示は `50%` に一致します。

範囲を参照するリストの挙動（`MATCH(..., 0)`）は変わりません。

組み込みの数値書式 ID `5`～`8` と `41`～`44` は、検証時に実行中のプロファイルのロケールに対応する書式コードへ解決されます。

### 規則の更新と削除

`ws.updateValidation(validation, patch)` は規則の一部を変更します。`ws.removeValidation(validation)` と `ws.clearValidations()` は保存済み規則を編集します。

| ケース | 結果 |
| --- | --- |
| パッチで省略したキー | 保たれます。 |
| `formula1`、`formula2`、入力・エラーメッセージの 4 つのテキストのいずれかに `null` | 消去します。 |
| ほかのキーに `null` | `TypeError` です。 |
| `listValidations()` が返したレコード | そのまま渡せます。 |
| `type` を変える | `StatusCode.InvalidArgument` を投げます。 |
| `validation` に未知の ID | `StatusCode.NotFound` を投げます。 |
| `validation` に末尾を超える位置 | `StatusCode.IndexOutOfRange` を投げます。 |

`validation` は ID か位置です。

C の呼び出しは `fm_sheet_validate_value`、`fm_sheet_get_invalid_cells`、`fm_sheet_get_validation`（ID で取得）、`fm_sheet_add_validation`、`fm_sheet_update_validation`、`fm_sheet_remove_validation`、`fm_sheet_clear_validations` です。Python は snake_case の名前（`list_validations`、`validate_value`、`get_invalid_cells`）を使い、ホスト側の失敗で `FormulonError` を送出します。

::: code-group

```js run [JavaScript]
import createFormulon, { FilterKind, ValidationType } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['Name'], ['Ada'], ['Bob']])
// Fields a criterion does not use may be left out; they read as zero, false or empty.
ws.setAutoFilter({
  range: 'A1:A3',
  columns: [{ columnOffset: 0, kind: FilterKind.Values, values: ['Ada'] }],
})
console.log(ws.evaluateAutoFilter().match) // [ true, false ]
ws.addValidation({
  ranges: 'B1',
  type: ValidationType.List,
  formula1: '"Open,Closed"',
})
console.log(ws.validateValue('B1', 'Open').valid) // true
console.log(ws.validateValue('B1', 'Done').valid) // false
```

```python run [Python]
from formulon import AutoFilterColumn, AutoFilterInput, DataValidationInput, FilterKind, ValidationType, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [["Name"], ["Ada"], ["Bob"]]
    ws.set_auto_filter(AutoFilterInput("A1:A3", [AutoFilterColumn(0, kind=FilterKind.VALUES, values=["Ada"])]))
    print(ws.evaluate_auto_filter().match)  # [True, False]
    ws.add_validation(DataValidationInput(type=ValidationType.LIST, ranges="B1", formula1='"Open,Closed"'))
    print(ws.validate_value("B1", "Open").valid)  # True
    print(ws.validate_value("B1", "Done").valid)  # False
```

:::

XLSB から読み込んだシートの AutoFilter も、XLSX と同じく型付き API で扱えます。XLSB 保存ではシートのフィルターと並べ替えの状態を書き出します。リッチデータ形式の日付グループ条件と、Excel が最後にフィルターを適用したときに計算した境界を持たないトップテンまたは動的な条件は、XLSB 保存で省略して報告します（[XLSB](/ja/workbook/xlsb)）。上位 N 件や平均の条件は全データ行を使います。入力規則は保持されますが、どのバインディングも変更時に規則を強制しません。

### 入力規則の既定値 {#data-validation-defaults}

| オプション | 既定値 |
| --- | --- |
| `allowBlank` | Excel のダイアログと同じく、JavaScript も Python も `true` です。空セルを拒否する場合は `allowBlank: false`（Python は `allow_blank=False`）を指定してください。 |
| `showInputMessage`、`showErrorMessage` | `true` です。 |
| `showInCellDropdown`（Python は `show_in_cell_dropdown`） | セル内のリスト矢印を表示するとき `true` で、ファイルの `showDropDown` 属性とは逆の向きです。 |

`ws.addValidation()` / `add_validation()` でオプションを省略したときに適用されます。

入力候補は `ws.validateValue(row, col, value)` / `validate_value()` で保存せずに検証し、既存セルの違反は `ws.getInvalidCells(cursor, limit)` / `get_invalid_cells()` で調べられます（`getCellsInRange` と同じくページ単位で取得します）。編集を受け入れるかはホストが判断します。値を設定するメソッドは入力規則を強制しません。詳しくは [フィルターと入力規則](/ja/workbook/filters-validation) を参照してください。
