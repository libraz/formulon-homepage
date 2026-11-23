---
description: formulon-mcp でブックに条件付き書式と入力規則を追加し、どのセルが一致するかを確かめて XLSX に保存します。
---

# 条件付き書式と入力規則

ルールは普段の言葉で頼めます。「1,000 を超える金額を赤くして」「ステータスが Draft の行全体に色を付けて」「C 列に Draft / Approved / Paid のドロップダウンを付けて」「金額の列には 0 から 2,000 だけ入力できるようにして」。エージェントは `formulon_conditional_format_operation` と `formulon_validation_operation` でルールを書き、セッション内で結果を確かめ、Excel で開いたときにルールが効いている `.xlsx` を保存します。

入力元のファイルか新規作成かの指示、範囲、条件、見た目、出力ファイルを伝えれば足ります。

> 新規ワークブックを作成して。`Sheet1!B2:B5` で 1000 を超える金額を薄い赤の塗りつぶしと濃い赤の文字にして。`C2:C21` に Draft、Approved、Paid のドロップダウンを付けて。一致するセルを確認してから `out/sales-rules.xlsx` に保存して。

## 作業例

この例では `Sheet1` を含む新しいワークブックを作り、`B2:B5` に金額、`C2:C5` にステータスを入れます。`win-365-en_US` を指定すると最初のシート名が決まります。2 つのオブジェクト操作ツールは、範囲を `B2:B5` のような A1 形式の文字列で受け取ります。0 始まりの矩形 `{ "firstRow": 1, "firstCol": 1, "lastRow": 4, "lastCol": 1 }` も指定できます。

<SheetFigure figure="mcp-cf-validation" />

`formulon_open_workbook` でセッションを作り、`formulon_set_range` で見出しと 4 件のデータを書き込みます。

```json
{
  "sessionId": "sales",
  "profile": "win-365-en_US"
}
```

```json
{
  "sessionId": "sales",
  "start": "Sheet1!B1",
  "values": [
    ["Amount", "Status"],
    [1200, "Draft"],
    [850, "Approved"],
    [2050, "Paid"],
    [500, "Draft"]
  ]
}
```

最初の呼び出しは `path` を省略しているため、新しいワークブックを作ります。`formulon_set_range` は矩形を書き込み、既定では再計算します。

### 1. ルールを追加する

「1000 より大きい」のようなルールは、差分書式を適用します。差分書式とは、塗りつぶしやフォント色など、ルールが変えるプロパティだけを持つ書式です。ルールは `format` として書式を持ち、エンジンがそれを *dxf* としてワークブックに登録します。`formulon_conditional_format_operation` を `operation: "add"` で呼びます。

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "B2:B5",
    "type": "CellIs",
    "operator": "GreaterThan",
    "formula1": "1000",
    "format": {
      "font": { "color": "#9C0006" },
      "fill": { "pattern": 1, "foreground": "#FFC7CE", "background": "#FFC7CE" }
    }
  }
}
```

`type: "CellIs"` はセル値ルール、`operator: "GreaterThan"` は `formula1` との比較で「より大きい」です。色は `"#RRGGBB"` 形式の文字列です（`#FFC7CE` は薄い赤、`#9C0006` は濃い赤）。`pattern: 1` はべた塗りです。応答の `result` はルールの id で、`{00000000-000E-0000-0000-000001000000}` のように波括弧で囲んだ GUID です。`format` も `dxfIndex` もないルールは受け付けられ、一致もしますが、画面上は何も変わりません。

### 2. ドロップダウンを付ける

`formulon_validation_operation` を `operation: "add"` で呼びます。

```json
{
  "sessionId": "sales",
  "operation": "add",
  "validation": {
    "ranges": "C2:C21",
    "type": "List",
    "formula1": "\"Draft,Approved,Paid\"",
    "errorTitle": "Unknown status",
    "errorMessage": "Pick Draft, Approved, or Paid."
  }
}
```

リストをリテラルで書くときは、Excel と同じように文字列の中に二重引用符を残します。`allowBlank`、`showInputMessage`、`showErrorMessage`、`showInCellDropdown` の既定値は `true` です。そのためこのルールは空のセルを許可し、矢印とエラーボックスを表示します。応答の `result` は新しいルールの id です。

### 3. 確かめて保存する

範囲を評価してルールに一致するセルを確認し、`formulon_save_session` で `outputPath` に `.xlsx` を明示して保存します。どちらの手順も以下で説明します。

## 条件付き書式 {#conditional-formats}

### ルールの種類

`rule.type` は `CfRuleType` のメンバー名で、種類ごとに読むフィールドが決まっています。

| `type` | ルール | 読むフィールド |
| --- | --- | --- |
| `Expression` | 数式が真 | `formula1` |
| `CellIs` | セルの値を比較 | `operator`、`formula1`、`Between` / `NotBetween` では `formula2` も |
| `ColorScale` | カラースケール | `colorScale` |
| `DataBar` | データバー | `dataBar` |
| `IconSet` | アイコンセット | `iconSet` |
| `Top10` | 上位 / 下位 N | `rank`、`percent`、`bottom` |
| `AboveAverage` | 平均より上 / 下 | `aboveAverage`、`equalAverage`、`stdDev` |
| `ContainsText`、`NotContainsText` | 文字列を含む / 含まない | `text` |
| `BeginsWith`、`EndsWith` | 先頭一致 / 末尾一致 | `text` |
| `ContainsBlanks`、`NotContainsBlanks` | 空白 / 空白でない | なし |
| `ContainsErrors`、`NotContainsErrors` | エラー / エラーでない | なし |
| `TimePeriod` | 日付の期間 | `timePeriod` |
| `DuplicateValues`、`UniqueValues` | 重複 / 一意の値 | なし |

`CellIs` の `operator` は `LessThan`、`LessThanOrEqual`、`Equal`、`NotEqual`、`GreaterThanOrEqual`、`GreaterThan`、`Between`、`NotBetween` のいずれかです。後述する入力規則の `operator` も同じメンバーを受け取ります。`timePeriod` は `Today`、`Yesterday`、`Tomorrow`、`Last7Days`、`ThisWeek`、`LastWeek`、`NextWeek`、`ThisMonth`、`LastMonth`、`NextMonth` のいずれかです。一覧にない名前は `InvalidArgument: rule.type must be one of Expression, CellIs, ...` のように拒否されます。`operator` や `timePeriod` が `null` なら、省略したものとして扱います。

どのルールにも `ranges` が必要です。A1 形式の文字列（`"A2:D5"`）、A1 形式の範囲と `{firstRow, firstCol, lastRow, lastCol}` 形式の矩形のリスト、またはその混在を指定できます。複数の領域はリストで渡し、`["A1:A2", "C1:C2"]` のように書きます。スペースで区切った 1 つの文字列は拒否されます。

数式の先頭の `=` は付けても省いても構いません。数式内の相対参照は、Excel と同じく、すべての `ranges` を囲む境界ボックスの左上のセルを基準に読みます。そのため `A2:D5` に対して、ステータスが Draft の行全体に色を付けるルールは `$C2` を使います。

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "A2:D5",
    "type": "Expression",
    "formula1": "$C2=\"Draft\"",
    "format": { "fill": { "foreground": "#FFEB9C" } }
  }
}
```

構文として解釈できない数式や、`==` で始まる数式は拒否され、何も追加されません。`==` の場合、サーバーは `ParserUnexpectedToken: Sheet.addCfRule formula cannot start with '==' (field=formula1) [parse 34 at 1-2, line 1 column 2]` を返し、続けて JSON 項目 `{"code":"ParserUnexpectedToken","message":"Sheet.addCfRule formula cannot start with '=='","context":"field=formula1","parseError":{...}}` を返します。

数式は、保存して読み込み直す前後のどちらでも、先頭に `=` が付いた形で読み戻されます。`formula1` なしで追加した文字列、空白、エラー、期間のルールには Excel が導出した数式が入るため、`formula1` は値の入った状態で読み戻されます。

### 数式ルールと比較ルールのスタイル

`Expression`、`CellIs`、`Top10`、`AboveAverage`、文字列・空白・エラーの各種類、`TimePeriod`、`DuplicateValues`、`UniqueValues` のルールは、差分書式で結果を表します。書式は次のどちらか一方で指定します（両方は指定できません）。

- `format`: ルールの中に書くセル書式パッチです。新しい dxf として登録されます。グループは `numberFormat`、`font`（`color`、`bold`、`italic`、`strike`、`underline`、`sizePt`、`name`）、`fill`（`pattern`、`foreground`、`background`）、`border`（`left`、`right`、`top`、`bottom`。それぞれ `{style, color}`）、`alignment`、`protection` です。
- `dxfIndex`: ワークブックにすでにある dxf の位置です。`addDxf` メソッドを `WorkbookOoxml` ハンドルに対して呼ぶと登録でき、インデックスが `result` に返るので、複数のルールで 1 つのスタイルを共有できます。

```json
{
  "sessionId": "sales",
  "target": { "kind": "WorkbookOoxml" },
  "method": "addDxf",
  "args": [
    {
      "font": { "color": "#9C0006" },
      "fill": { "pattern": 1, "foreground": "#FFC7CE", "background": "#FFC7CE" }
    }
  ]
}
```

- 同じ内容のレコードをもう一度追加すると、既存のインデックスが返ります。すでに差分書式があるワークブックでは、`0` と決めつけず、返されたインデックスを使います。
- 一覧の末尾を超える `dxfIndex` は `IndexOutOfRange: Sheet.addCfRule rule.dxfIndex 0 is out of range (0 items) (dxf_index=0 count=0)` で失敗します。
- `format` と `dxfIndex` を同時に指定すると拒否されます。
- インデックスを指定した `getDxf` と `listDxfs` で登録済みのスタイルを読み戻せ、`setDxf` は 1 つを上書きします。`formulon_workbook_api` に `operation: "describe"` と `method: "addDxf"` を渡すと、レコードの完全な宣言を取得できます。
- どのルールからも参照されない dxf は保存されません。

### カラースケール、データバー、アイコンセット

`ColorScale`、`DataBar`、`IconSet` は自前の色またはアイコンを持つため、`format` は取りません。種類に対応するペイロードオブジェクトが必須です。最小値の白から最大値の緑へ変わる 2 色のカラースケールは次のとおりです。

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "B2:B5",
    "type": "ColorScale",
    "colorScale": {
      "thresholds": [{ "type": "Min" }, { "type": "Max" }],
      "colors": ["#FFFFFF", "#63BE7B"]
    }
  }
}
```

しきい値の `type` は `Number`、`Percent`、`Percentile`、`Min`、`Max`、`Formula`、`AutoMin`、`AutoMax` のいずれかです。数値、パーセント、パーセンタイル、数式のしきい値は、値を文字列として `value` に入れます。カラースケールのしきい値は 2 つまたは 3 つで、色も同じ数だけ必要です。色は `"#RRGGBB"` または `"#AARRGGBB"` の文字列、もしくは一覧が返す `{kind, argb, theme, tint, indexed}` のレコードです。

データバーは `min`、`max`、`fill` を取り、任意で `showValue`、`minLengthPct`、`maxLengthPct`、`gradient`、`negativeFill`、`border`、`negativeBorder`、`axisColor`、`axisPosition`（`Automatic`、`Middle`、`None`）、`direction`（`Context`、`LeftToRight`、`RightToLeft`）を取ります。

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "B2:B5",
    "type": "DataBar",
    "dataBar": {
      "min": { "type": "Min" },
      "max": { "type": "Max" },
      "fill": "#638EC6",
      "axisPosition": "Middle",
      "direction": "LeftToRight"
    }
  }
}
```

アイコンセットは `name` と、アイコン数より 1 つ少ないしきい値を取ります。アイコンが 3 つのセットは 2 つ、4 つなら 3 つ、5 つなら 4 つです。個数が違うと `InvalidArgument: Sheet.addCfRule rule icon set fields are invalid` で失敗します。任意のフィールドは `reverse`、`showValue`、`percent`、`floor`、`icons` です。

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "B2:B5",
    "type": "IconSet",
    "iconSet": {
      "name": "ThreeTrafficLights1",
      "thresholds": [
        { "type": "Percent", "value": "33" },
        { "type": "Percent", "value": "67" }
      ]
    }
  }
}
```

`name` は `ThreeArrows`、`ThreeArrowsGray`、`ThreeFlags`、`ThreeTrafficLights1`、`ThreeTrafficLights2`、`ThreeSigns`、`ThreeSymbols`、`ThreeSymbols2`、`FourArrows`、`FourArrowsGray`、`FourRedToBlack`、`FourRating`、`FourTrafficLights`、`FiveArrows`、`FiveArrowsGray`、`FiveRating`、`FiveQuarters`、`ThreeStars`、`ThreeTriangles`、`FiveBoxes`、`NoIcons` のいずれかです。`min` または `max` が `Formula` しきい値のデータバーを持つワークブックは、`.xlsb` として保存できません。その保存は `IoFeatureNotWritable` で失敗します。

### 順序、一覧、削除

ルールは `priority` の小さいものから順に実行されます。`priority` を省略すると、新しいルールは既存のルールの後ろに置かれます。`stopIfTrue: true` を指定すると、一致したセルには優先度の低いルールが適用されません。

`operation: "list"` は、シート上のすべてのルールをその順序で、`result` の配列として返します。

各レコードには `id`、`type`、`priority`、`stopIfTrue`、`ranges`（矩形）、`dxfIndex`（書式のないルールでは `null`）、`formula1` と `formula2`（先頭に `=` が付きます）、および種類ごとのフィールドが入り、そのルールの種類が使わないフィールドは `null` です。

列挙型のフィールドはメンバー名で返ります（`"type": "CellIs"`、`"operator": "GreaterThan"`、しきい値の `"type": "Percent"`、アイコンセットの `"name"`、データバーの `"axisPosition"` と `"direction"`）。`add` が受け取る名前と同じなので、一覧で得たレコードをそのまま `add` の `rule` に渡せます。

このページで扱う種類のすべてで再投入を確認しています。数式、セル値、カラースケール、データバー、アイコンセット、期間のルールを一覧してそのまま追加し直したところ、新しい一覧は `id` を除いて元の一覧とフィールドごとに一致しました。再投入した `id` がすでに使われている場合は、生成された `id` に置き換わります。`priority` は一覧のとおりに保たれ、`dxfIndex` は同じワークブックの dxf を指します。ルールを置き換えるときは、先に削除します。

1 つのルールを削除するには、その一覧での位置を渡します。

```json
{
  "sessionId": "sales",
  "operation": "removeAt",
  "index": 1
}
```

追加や削除のたびに位置はずれるため、続けて `removeAt` を呼ぶ前に一覧を取り直します。`operation: "clear"` は、そのシートのすべてのルールを削除します。

### 一致するセルを確かめる {#evaluate}

`operation: "evaluate"` は、矩形範囲に対してシート上のすべてのルールを実行し、ワークブックを変更せずに一致したセルを返します。

```json
{
  "sessionId": "sales",
  "operation": "evaluate",
  "firstRow": 1,
  "firstCol": 0,
  "lastRow": 4,
  "lastCol": 3
}
```

`result` は、少なくとも 1 つのルールに一致したセルごとに `{row, col, matches}` を持つ配列です。矩形は 0 始まりで指定します。各一致には `kind`（0 は dxf スタイル、1 はカラースケール、2 はデータバー、3 はアイコンセット）と `priority` が入ります。残りのフィールドは `kind` によって変わります。

- dxf の一致には `dxfIndex` が入り、ルールに書式がないときは `null` です。
- カラースケールの一致には解決後の `color` が入ります。
- データバーの一致には `lengthPct`、`axisPositionPct`、`isNegative`、`fill`、`border`、`gradient`、`direction` を持つ `bar` が入ります。
- アイコンセットの一致には `iconSet` と `iconIndex` を持つ `icon` が入ります。

期間ルールは今日の日付に依存します。評価には `todaySerial` に渡した日付を使います。`todaySerial` はワークブックの日付システムでの Excel 日付シリアル値です。`todaySerial` を省略すると、ワークブックに固定された時計があればそれを使い、なければ現在の日付を使います。

`0` は有効なシリアル値であり、期間ルールを無効にする方法ではありません。その暦日は、ワークブックが 1900 年と 1904 年のどちらの日付システムを使うかで変わります。

次のルールは当月の日付に色を付けます。1900 年システムのワークブックでは、2026-10-13 はシリアル値 `46308` です。

```json
{
  "sessionId": "sales",
  "operation": "add",
  "rule": {
    "ranges": "D2:D5",
    "type": "TimePeriod",
    "timePeriod": "ThisMonth",
    "format": { "fill": { "foreground": "#FFEB9C" } }
  }
}
```

```json
{
  "sessionId": "sales",
  "operation": "evaluate",
  "firstRow": 1,
  "firstCol": 3,
  "lastRow": 4,
  "lastCol": 3,
  "todaySerial": 46308
}
```

`formulon_preview_range` は条件付き書式を描画しないため、Excel でファイルを開く前にルールを確かめるには `evaluate` を使います。

## 入力規則 {#data-validation}

`validation.type` は `ValidationType` のメンバー名で、セルに入力できる内容を決めます。`operator` と `formula1`、`formula2` が上下限を決めます。

| `type` | 許可する内容 | 上下限 |
| --- | --- | --- |
| `None` | 何でも | なし |
| `Whole` | 整数 | `operator`、`formula1`、`formula2` |
| `Decimal` | 小数 | `operator`、`formula1`、`formula2` |
| `List` | リストの値 | `formula1` |
| `Date` | 日付 | `operator`、`formula1`、`formula2` |
| `Time` | 時刻 | `operator`、`formula1`、`formula2` |
| `TextLength` | 指定した長さの文字列 | `operator`、`formula1`、`formula2` |
| `Custom` | 数式が真になる値 | `formula1` |

`operator` は `Between`、`NotBetween`、`Equal`、`NotEqual`、`LessThan`、`LessThanOrEqual`、`GreaterThan`、`GreaterThanOrEqual` のいずれかです。`formula2` は `Between` と `NotBetween` の上限です。`operator` を省略すると `Between` になります。

一覧にない `type` や `operator` は、たとえば `InvalidArgument: validation.type must be one of None, Whole, Decimal, List, Date, Time, TextLength, Custom` のように拒否されます。

`ranges` の書き方は条件付き書式と同じですが、シート名は付けられません。`Sheet1!I9` は `InvalidArgument: Sheet.addValidation validation.ranges[0] must not name a sheet (address=Sheet1!I9)` で失敗します。シートは `sheet` 引数で選びます。

### ドロップダウンリスト

`formula1` には、作業例のように引用符で囲んだリテラルのリストか、選択肢が入ったセルへの参照（`"$H$2:$H$5"` など）を指定します。リストのチェックは残したままセル内の矢印を隠すには、`showInCellDropdown: false` を指定します。

### 数値の範囲

金額を 0 から 2,000 に制限し、セルを選択したときに入力メッセージを表示する例です。

```json
{
  "sessionId": "sales",
  "operation": "add",
  "validation": {
    "ranges": "B2:B21",
    "type": "Decimal",
    "operator": "Between",
    "formula1": "0",
    "formula2": "2000",
    "promptTitle": "Amount",
    "promptMessage": "Enter 0 to 2000."
  }
}
```

### ユーザー設定の数式

`Custom` ルールは、数式が真のときに入力を受け付けます。相対参照はすべての範囲を囲む境界ボックスの左上のセルを基準にし、先頭の `=` は付けても省いても構いません。次の例は、`A2:A21` の地域名を一意に保ちます。

```json
{
  "sessionId": "sales",
  "operation": "add",
  "validation": {
    "ranges": "A2:A21",
    "type": "Custom",
    "formula1": "COUNTIF($A$2:$A$21,A2)=1",
    "errorMessage": "Each region appears once."
  }
}
```

### メッセージ

`errorStyle` は、拒否された入力に対して Excel がどう振る舞うかを決めます。`Stop`（既定値）、`Warning`、`Information` のいずれかです。`allowBlank`、`showInputMessage`、`showErrorMessage` の既定値は `true` で、オフにするには `false` を指定します。たとえば `allowBlank: false` は空の入力を拒否します。`errorTitle`、`errorMessage`、`promptTitle`、`promptMessage` は、エラーボックスと入力メッセージの内容になります。

### 一覧、削除、既存の値の確認

`operation: "list"` は、シートのルールを `result` の配列として返します。各レコードには、`id`、`ranges`（矩形）、`type`、`operator`、`errorStyle`、4 つの真偽値、`formula1` と `formula2`（先頭に `=` が付くか `null`）、4 つのメッセージ文字列（未設定なら `null`）がすべて入ります。

列挙型のフィールドはメンバー名で返るため、一覧で得たレコードをそのまま `add` の `validation` に渡せます。このページで扱う List、Decimal、Custom、`Warning` 付きの Whole の規則を一覧して追加し直したところ、`id` を除いて一覧は一致しました。追加するレコードの `id` は無視され、新しい `id` が割り当てられます。

`add` が成功すると、その `id` が `"1"` のような文字列として `result` に返ります。`removeAt` には一覧での位置を渡し、`clear` はすべてを削除します。

ルールを追加しても、すでに値の入っているセルは変わりません。規則に違反する値を探すには、`formulon_workbook_call` でシートの `getInvalidCells` を呼びます。

```json
{
  "sessionId": "sales",
  "target": { "kind": "Sheet", "sheet": 0 },
  "method": "getInvalidCells",
  "args": []
}
```

`result` は `{cells, nextCursor}` です。各セルには `row`、`col`、`value`、`formula`、`kind` が入ります。`nextCursor` が `null` でない間は、`{ "limit": 100, "cursor": <nextCursor> }` を引数に渡して次のページを取得します。カーソルは前のページが返した不透明な数値です。この呼び出しは読み取り専用で、セッションの状態を変えません。

入力規則はワークブックのメタデータです。ユーザーがファイルを編集するときは Excel が規則を適用しますが、`formulon_set_cells` と `formulon_set_range` は規則に違反する値を拒否しません。たとえば C 列にリスト規則を追加した後でも、`Archived` はその選択肢にないにもかかわらず、次の書き込みは成功します。

```json
{
  "sessionId": "sales",
  "mutations": [{ "type": "text", "a1": "Sheet1!C3", "value": "Archived" }]
}
```

書き込みの後に `getInvalidCells` を実行すると、違反を見つけられます。書き込む前に提案した値を確かめるには、`formulon_workbook_call` でシートの `validateValue` を呼び、行、列、値を渡します。ここでは `C3`（行 2、列 2）に `Archived` を入れる場合です。

```json
{
  "sessionId": "sales",
  "target": { "kind": "Sheet", "sheet": 0 },
  "method": "validateValue",
  "args": [2, 2, "Archived"]
}
```

`result` は `{valid, ruleId, errorStyle}` で、この例では `{"valid":false,"ruleId":"1","errorStyle":0}` です。`errorStyle` はエンジンの序数で、0 は `Stop` を表します。この確認は値を書き込みません。規則が重なるセルでは、そのセルを含む最初の規則が判定します。

## 保存 {#saving}

ルールとスタイルは、`formulon_save_session` が書き出すまでセッション内にあります。`.xlsx` に保存します。

```json
{
  "sessionId": "sales",
  "outputPath": "out/sales-rules.xlsx"
}
```

`.xlsx` ファイルには、ルール、その dxf スタイル、入力規則が入ります。`.xlsb` への保存でも、ルール、その dxf スタイル、入力規則が書き出されます。`.xlsb` から読み込んだワークブックに対して `addDxf` を実行した場合も同じです。`.xlsb` を読み込むと差分書式がデコードされるため、`.xlsx` に変換しても条件付き書式のスタイルは保たれます。

開き直したファイルでは、dxf の番号が変わったり、Excel が開くときに統合するルールが減ったり、ルールの順序が変わったりすることがあります。解決後の結果は変わりません。何かが書き出されなかったときは、保存の応答に `losses` が入ります。いずれの場合も確認してください。

フィールドの完全な一覧は[ツールリファレンス](/ja/mcp/tools#rich-workbook-objects)にあります。探索と低レベル呼び出しの仕様は[高度な API](/ja/mcp/advanced)にあります。
