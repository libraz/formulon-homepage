---
description: formulon-mcp のセッションの流れ（開く、確認、編集、再計算、プレビュー、保存、閉じる）と、Excel プロファイル、dirty フラグ、エラーの扱いを説明します。
---

# MCP ワークフロー

`formulon-mcp` は、開いたワークブックを名前付きのインメモリセッションに保持します。通常は `formulon_open_workbook` で開き、構造と値を確認し、変更、再計算、プレビュー、保存、終了の順に進めます。

<DiagramFlow
  :steps="[
    { label: 'formulon_open_workbook', note: 'session.id を返し、キャッシュ済みの結果を保つ' },
    { label: '調べて読む', note: 'formulon_inspect_workbook、get_range' },
    { label: '変更する', note: '1 回の呼び出しで 1 回計算' },
    { label: 'formulon_recalc_session', note: '計算待ち、または full ですべてを計算' },
    { label: 'プレビュー', note: 'formulon_preview_range が画像を描画' },
    { label: 'formulon_save_session', note: '書き出す' },
    { label: 'formulon_close_workbook', note: 'セッションを終了' }
  ]"
  label="MCP セッションの典型的な流れ。ワークブックを開き、調べて読み、変更し、再計算し、プレビューし、保存してからセッションを閉じる"
  caption="自動計算では呼び出しのたびに数式の結果が最新になり、保存はそのまま書き出します。読み込んだファイルのキャッシュ済みの結果は、formulon_recalc_session に full を指定すると評価し直します。"
/>

最初に 1 度開き、返された `session.id` を後続の呼び出しで使います。保存先には `outputPath` を明示します。セッションは相互に分離され、ワークブック、数式キャッシュ、変更あり（dirty）の状態、依存関係グラフを共有しません。

## 開いて調べる

複数回操作する既存ワークブックは、固定した ID で開きます。

```json
{
  "path": "input.xlsx",
  "sessionId": "monthly-edit"
}
```

`formulon_open_workbook` は `{ "session": ... }` を返します。セッション情報のフィールドは次のとおりです。

| フィールド | 意味 |
| --- | --- |
| `id` | 以降の呼び出しで使う ID |
| `sourcePath` | ファイルを開いた場合の入力パス |
| `outputPath` | 保存した場合の直近の保存先 |
| `createdAt`、`updatedAt` | サーバーが管理する ISO 形式のタイムスタンプ |
| `dirty` | メモリ上のワークブックが、最後に損失なく保存できた状態と異なる可能性があること |
| `loadLosses` | 入力の一部をデコードできなかった場合の、0 でない読み込み診断 |

### ツールが再計算するタイミング

1 回のツール呼び出しは 1 回の計算で、反復する循環参照は呼び出しごとに 1 回進みます。自動計算ではワークブックは常に最新です。編集の後にも読み取りの前にも再計算するツールはなく、保存も再計算せずに書き出します。手動計算では `recalc` が計算待ちを計算します。

| ツール | `recalc` の既定値 | 動作 |
| --- | --- | --- |
| `formulon_set_cells`、`formulon_set_range`、`formulon_replace_cells` | `true` | 書き込みは 1 回の計算です。手動計算では `true` で書き込みが残した計算待ちを計算します。`false` なら計算を後回しにします。 |
| `formulon_get_cell` | `true` | 手動計算で残った計算待ちを計算してから 1 セルを読みます。`false` ならキャッシュされた値を読みます。 |
| `formulon_get_range` | `false` | キャッシュされた値を読みます。`true` なら手動計算で残った計算待ちを先に計算します。 |
| `formulon_preview_range` | `false` | キャッシュされた値を描画します。`true` なら手動計算で残った計算待ちを先に計算します。 |
| `formulon_audit_formulas` | `false` | 数式とキャッシュされた値を監査します。`true` なら手動計算で残った計算待ちを先に計算します。 |
| `formulon_recalc_session` | — | Excel の F9 と同じく計算待ちを計算します。`full: true` ではすべての数式を計算します。 |
| `formulon_save_session` | — | 再計算せずに現在の状態を保存します。手動計算では、保留中の数式を先に計算します（`calcOnSave` が無効な場合を除く）。 |

`dirty` は、メモリ上のワークブックが最後に損失なく保存できた状態と異なる可能性を示します。書き込みで `dirty` になり、計算でも `dirty` になります。`formulon_recalc_session` では常に、`recalc` を指定した読み取りでは手動計算で計算待ちが残っていた場合だけです。

このフラグだけでは、すべての数式をこのセッションで評価したかどうかは分かりません。読み込んだファイルはキャッシュ済みの結果を保ちます。すべての数式をセッションのプロファイルで評価し直してから保存するには、`formulon_recalc_session` に `full: true` を指定します。

### 開いたときと新規セッション

読み込んだファイルは、Excel で開いたときと同じくキャッシュ済みの数式結果を保ちます。計算するのは、ファイルが計算対象としている数式（揮発性の数式と常に計算する数式、または読み込み時の計算を指定したファイルのすべての数式）だけです。`formulon_recalc_session` に `full: true` を指定するとすべての数式を評価し直します。このときアドイン関数の呼び出しは `#NAME?` になり、反復する循環参照は 1 回進みます。

新規セッションの最初のシート名は Excel プロファイルで決まり、`sourcePath` はありません。`Sheet1` を使う手順では `profile: "win-365-en_US"` を明示してください。それ以外では、選んだプロファイルについて inspect が返すシート名を使います。

セルの位置を指定する前に構造を調べます。

```json
{
  "sessionId": "monthly-edit",
  "includeCells": false,
  "maxCellsPerSheet": 200
}
```

`formulon_inspect_session` は `session` と、`sheets`、`definedNames`、ネイティブ `tables` を含むワークブック概要を返します。

- `includeCells` を `true` にするとセルの疎な一覧を含めます。`maxCellsPerSheet` の既定値は 200、上限は 10,000 です。
- `cellCount` と `cells` は内容のあるセルだけ（明示した空白セルとスピル先を含む）を数え、書式だけのセルは含みません。
- `formulon_get_range` は値と数式を読むツールで、数式のない空白セルは書式付きのものも含めて省略します。

使用範囲、結合、寸法、表示、保護、数式、スタイルが必要な場合は `formulon_inspect_layout` を使います。

- 既定ではセルを含め、選択したシートごとに 10,000 セルまで返します。
- 各シートにはタブの表示状態 `visibility`（`visible`、`hidden`、`veryHidden`）が `view` と並んで入ります。
- `usedRange`、`cellCount`、`cells` は内容のあるセルだけを数えます。
- 解決済みのスタイル情報が必要なら `includeStyles: true` を指定します。このとき、書式だけで内容のないセルは `formattedCells` に列挙され、その数が `formattedCellCount` に入ります。

そのほかの確認用ツール:

| ツール | 返すもの |
| --- | --- |
| `formulon_detect_regions`、`formulon_analyze_workbook` | 構造が分からないシートに対する、同じ入力なら同じ結果になるヒント。元データを読む代わりにはなりません |
| `formulon_list_sessions` | 開いているセッションの一覧 |
| `formulon_session_metadata` | 登録済みの関数名またはワークブックの外部リンク |

## Excel プロファイル {#excel-profile}

プロファイルは、数値・日付・真偽値のテキスト、`TEXT` の書式コード、照合順序（比較、検索、並べ替え）、`CHAR` / `CODE` のコードページ、2 バイト系関数（`*B`、`ASC`、`DBCS`）を決めます。

プロファイル ID は `{mac|win}-365-<locale>` の形で、ロケールは `en_US`、`ja_JP`、`de_DE`、`fr_FR`、`es_ES`、`es_MX`、`pt_BR`、`it_IT`、`nl_NL`、`ru_RU`、`zh_CN`、`zh_TW`、`ko_KR`、`th_TH` です。既定は `win-365-en_US` です。

- `mac-*` は Mac 版 Excel から実測した値です。
- `win-*` はそれと Windows ホストの規則から推定した値です。ただしテキストの照合順序は、Windows 版 Excel 365 で実測したロケール対応の照合を使います（`ß` は `ss` と等しく扱われ、厳密な（strength 2）比較でのみ区別されます。Mac と同じ挙動です）。

`formulon_open_workbook`、`formulon_inspect_workbook`、`formulon_update_workbook` は任意の `profile` を受け取ります。

- 新規ワークブックでは、そのロケールで Excel が作るとおりに本文フォント、Normal スタイル、シート名、余白を設定します。
- 読み込んだファイルはキャッシュ済みの結果を保ちます。プロファイルが決めるのは、開いた後に計算される内容です。
- `profile` を省略すると、サーバーの環境変数 `FORMULON_MCP_PROFILE`、なければ `win-365-en_US` を使います。
- 未知の ID は、ファイルでも新規ワークブックでも `InvalidArgument: unknown excel profile: <id>` のエラーです。環境変数の値が原因のときは、メッセージにそのことが示されます。

```json
{
  "sessionId": "ja-book",
  "profile": "mac-365-ja_JP"
}
```

プロファイルは実行時の設定で、`.xlsx` には保存されません。`formulon_open_workbook`、`formulon_inspect_workbook`、`formulon_update_workbook` では、指定したプロファイル、`FORMULON_MCP_PROFILE`、`win-365-en_US` の順で決まります。

パス指定の `formulon_get_cell` は `loadWorkbook` を直接呼ぶため、`FORMULON_MCP_PROFILE` を適用しません。ロケールに依存する読み取りには、必要なプロファイルでセッションを開いてください。

セッションの途中で切り替えるには、`formulon_workbook_call` で `method` に `setProfileId`、`args` に `["mac-365-ja_JP"]` を渡して呼び（対象はワークブックなので `target` は省略できます）、続けて `formulon_recalc_session` を呼びます。変わるのは評価だけで、フォントやシート名は変わりません。現在の値は `getProfileId` で読めます。

## 値と数式を読む

表には範囲を限定した A1 範囲を、単一セルの確認には 1 セルの参照を使います。

```json
{
  "sessionId": "monthly-edit",
  "range": "Summary!A1:H24",
  "includeFormulas": true,
  "recalc": false
}
```

### 範囲

`formulon_get_range` は疎な一覧を返します。

- エンジンは指定範囲の値や数式があるセルとスピル先を列挙し、書式だけの空白セルは省略します。
- 返す件数は `maxCells`（既定 10,000、最大 50,000）で制限し、それを超えるセルがある場合だけ `truncated` が真になります。矩形の走査面積には上限がありません。
- 返されるセルには A1 参照、0 始まりの座標、`{kind, ...}` 形式の値が入ります。
- `includeFormulas` を指定すると `formula` が追加されます。
- 日付、通貨、パーセント書式の数値セルには `numberFormat`、`formatKind`、`formatted` が付く場合があります。
- General 以外の数値書式では、取得できればエンジンの表示用 `text` も付きます。`textStatus` は `overflow` または `invalidFormat` を表します。

### 単一のセル

`formulon_get_cell` は `sessionId` と `path` のどちらか一方だけを受け取ります。`a1`、または `row` と `col` を指定し、`sheet` の既定値は 0 です。

- 既定の `recalc: true` は、読む前に計算待ちを計算します。セッションで計算待ちが残るのは手動計算のときだけで、その計算でセッションは変更あり（dirty）になります。計算の状態を変えずに読む場合は `false` を指定します。
- `path` では、`recalc: true` はファイルが計算対象としている数式を計算し、`false` はファイルにキャッシュされた値を読みます。`full: true` はファイルのすべての数式を評価します。セッションは `formulon_recalc_session` で評価し直すため、セッションで `full` を指定すると `InvalidArgument` で失敗します。
- 手動計算では、入力の変更に値が追いついていない数式セルに `stale: true` が付きます（`formulon_get_range` も同じです）。セッションを保存するとそれらの数式が計算されて印が消えます（ワークブックの `calcOnSave` が無効な場合を除く）。
- パス読み込みは 1 回限りで、セッションを作らず、`FORMULON_MCP_PROFILE` も適用しません。ロケールに依存する読み取りには `sessionId` を使います。

### 数式の評価

`formulon_eval_formula` はセルを書き込まずに数式を 1 つ評価します。先頭の `=` は省略できます。

- セッション指定では、ワークブックの参照と定義名を解決し、`row` と `col`（どちらも既定値 0）を相対参照と `ROW()` / `COLUMN()` の基準にして、そのセッションのプロファイルを使います。
- グローバルモードではエンジンの既定プロファイルで評価し、`FORMULON_MCP_PROFILE` は使えません。ロケールに依存する数式にはプロファイル付きセッションを使ってください。

`LEN`、`MID`、`FIND`、`SEARCH`、`REPLACE` は、基本多言語面の外にある文字を、新規ワークブックと互換バージョン 2 の刻印があるファイルでは 1 文字分、刻印のないファイルと互換バージョン 1 のファイルでは 2 文字分として数えます。

### 参照のトレース

`formulon_trace` は 1 つのセルの参照関係をたどります。

- `precedents` はそのセルが参照するセル、`dependents` はそのセルを参照するセルです。
- `spillInfo` は、動的配列数式のスピル範囲を範囲内のどのセルでも返し、ピボットテーブルのレポートの範囲をその起点のセルで返します。拒否されたスピルやブロックされたレポートでは、必要な範囲と `cause` を返します。それ以外のセルでは `spill: null` です。
- 結果はシート名付きの A1 参照です。`depth`（既定 1、最大 32）を増やすと、さらに先までたどります。

## セルと構造を変更する

関連のない複数セルを変更するには `formulon_set_cells` を使います。

```json
{
  "sessionId": "monthly-edit",
  "mutations": [
    { "type": "text", "a1": "Summary!B2", "value": "2026-10" },
    { "type": "number", "a1": "Summary!B3", "value": 42 },
    { "type": "formula", "a1": "Summary!B4", "formula": "=B3*1.1" }
  ],
  "recalc": true
}
```

変更の型は `number`、`bool`、`text`、`blank`、`formula` です。`a1`、または `sheet` と 0 始まりの `row`、`col` でセルを指定します。1 回のバッチは 1 から 10,000 件で、`recalc` の既定値は `true` です。応答には、`session`、成功した書き込みごとの `applied`、結果が Excel エラーになった数式の `errorCells` が入ります。

矩形の表には `formulon_set_range` が適しています。

```json
{
  "sessionId": "monthly-edit",
  "start": "Summary!B8",
  "values": [
    ["Item", "Qty", "Amount"],
    ["Design", 2, { "f": "=C9*120000" }],
    ["Build", 1, { "f": "=C10*98000" }]
  ],
  "recalc": true
}
```

`values` は行優先の配列で、数値、真偽値、文字列、数式の `{"f":"=..."}`、消去する `{"blank":true}`、セルを飛ばす `null` を受け取ります。`start` は A1 の起点で、起点にシート名がないときは `sheet` が代わりになります。応答には開始と終了の参照、`cellsWritten`、`errorCells` が入ります。

セル変更は最初の書き込み前にアドレスを検証しますが、ネイティブエンジンが途中で失敗すると先に完了した書き込みが残り、セッションは変更あり（dirty）のままです。成功応答では `applied` と `errorCells` を確認し、MCP ツールエラーの後は再試行前に対象範囲を読み取ってください。

シートの順序、定義名、行、列、シートビューには構造ツールを使います。

`formulon_sheet_operation` は `add`、`remove`、`rename`、`move` を処理します。対応するフィールドは `name`、`index`、`newName`、`fromIndex`、`toIndex` です。

`formulon_set_defined_name` について:

- `sheet` を省略するとワークブックスコープ、指定するとシートローカルスコープになります。
- 空の `formula` で名前を削除します。
- 保存された名前の式は先頭の `=` なしで読み返されます。
- `comment` と `hidden` は名前のメモと名前の管理での表示を設定し、式を置換しても指定しない限り保持されます。
- `_xlnm.Print_Area` と `_xlnm.Print_Titles` は、Excel に適用させるにはシートローカルでなければなりません。

`formulon_edit_structure` は行や列を挿入・削除し、影響を受ける参照はエンジンが書き換えます。

`formulon_set_sheet_view` は 10 から 400 のズーム、固定行・列、分割位置、スクロールの起点、数式とアウトライン記号の表示、アクティブシート、2 状態の `hidden` または 3 状態の `visibility` を設定します。

- 固定行・列を変更するときは `freezeRows` と `freezeCols` の両方を指定してください。片方を省略すると、その固定数は以前の値ではなく `0` になります。
- エンジンは最後の表示シートを隠せません。
- 各フィールドは[レイアウトとプレビュー](/ja/mcp/layout-preview#sheet-view)を参照してください。

## コメント、リンク、入力規則、結合 {#sheet-objects}

シート単位のオブジェクトは 5 つのツールで編集します。どれも `sessionId`、任意の `sheet`（既定は最初のシート）、`operation` を受け取ります。セルツールと違い、コメント、リンク、結合ではセルを A1 参照ではなく 0 始まりの番号で指定します。入力規則と条件付き書式の `ranges` は A1 文字列を受け付けます。

| ツール | 操作 | 位置の指定 |
| --- | --- | --- |
| `formulon_comment_operation` | `list`、`get`、`set`、`remove`、`visibility` | `row`、`col`。`set` は `author` と `text`、`visibility` は `visible`（`true` でコメントをシート上に表示したままにする）を受け取ります |
| `formulon_hyperlink_operation` | `list`、`add`、`remove`、`removeAt`、`clear` | `row`、`col`、任意の `lastRow` / `lastCol`。`target` は URL です。ブック内リンクにするには `target` を空にして `location`（`Sheet2!A1` など）を指定します |
| `formulon_validation_operation` | `list`、`add`、`removeAt`、`clear` | `validation.ranges` に A1 文字列（`"C1:C10"`）または範囲の配列。`type` と `operator` はメンバー名（`"Whole"`、`"Between"`） |
| `formulon_conditional_format_operation` | `list`、`add`、`removeAt`、`clear`、`evaluate` | `rule.ranges` に A1 文字列。`rule.type` はメンバー名（`"Expression"`）。`evaluate` は `firstRow`、`firstCol`、`lastRow`、`lastCol` |
| `formulon_merge_operation` | `list`、`add`、`remove`、`removeAt`、`clear` | `range` に `{firstRow, firstCol, lastRow, lastCol}` |

`removeAt` には、対応する `list` の結果にある `index` を渡します。応答はいずれも `{session, method, result}` で、`method` は実行したエンジン呼び出し（`Sheet.listMerges`、`Sheet.addValidation` など）、`result` はその戻り値です。一覧では列挙値がメンバー名（`"Whole"`、`"Between"`、`"Stop"`）で返るため、一覧の入力規則やルールはそのまま `add` に渡せます。

```json
{
  "sessionId": "monthly-edit",
  "operation": "removeAt",
  "index": 9
}
```

結合が 1 つだけのシートで `formulon_merge_operation` にこれを渡すと、`IndexOutOfRange: merge index out of range (index=9 count=1)` で失敗します。[応答とエラー](#responses-and-errors)も参照してください。入力規則と条件付き書式のルールの種類、スタイル、評価、作業例は[条件付き書式と入力規則](/ja/mcp/conditional-formats-validation)にまとめています。フィールドの一覧は[ツールリファレンス](/ja/mcp/tools#rich-workbook-objects)を参照してください。

図形、スパークライン、What-If データテーブルには、さらに 3 つのツールがあります。これらは 0 始まりの番号ではなく、選択したシート上の A1 セル参照を使い、変更したオブジェクトを返します。図形は[画像・図形・テーマ](/ja/mcp/drawings#shapes)で扱います。スパークライングループは、スパークラインごとに 1 つのデータ範囲を 1 つのセルへ描画します。データテーブルは、入力セルへ値を代入して結果範囲を埋めます。

#### `formulon_sparkline_operation`

```json
{
  "sessionId": "review",
  "operation": "add",
  "sparklines": [
    { "data": "B2:M2", "location": "N2" },
    { "data": "B3:M3", "location": "N3" }
  ],
  "type": "line",
  "high": true,
  "low": true,
  "colors": { "series": "#336699", "high": "#CC3333" }
}
```

応答は `{session, sheet, group}` で、グループの `index` を含みます。この `index` を `update` や `remove` に渡します。グループを削除すると、後続の番号は前に詰まります。`rightToLeft: true` を指定すると、点を右から左へ描画します。

#### `formulon_data_table_operation`

```json
{ "sessionId": "review", "operation": "add", "range": "C3:E8", "rowInput": "H1", "colInput": "H2" }
```

これは `C3:E8` に対する 2 変数のテーブルです。数式は左上の角のセル `B2` に置き、`H1` に代入する値を `C2:E2`、`H2` に代入する値を `B3:B8` に置きます。

入力が片方だけのときは、数式を範囲の上の行（`colInput`）または左の列（`rowInput`）に置きます。

結果セルはテーブルを削除するまで書き込みを拒否します。`add` はワークブックを再計算せずにテーブルの結果を埋めるので、結果をすぐ読めます。`recalc` は、自動（テーブルを除く）の計算モードでも、すべてのデータテーブルを再計算します。

## 意図的に再計算する

自動計算では、呼び出しのたびに数式の結果が最新になります。明示的に再計算するのは、手動計算のときと、読み込んだファイルのキャッシュ済みの結果を評価し直すときです。

```json
{
  "sessionId": "monthly-edit"
}
```

これは `formulon_recalc_session` の呼び出しです。`full` なしでは Excel の F9 と同じく計算待ちを計算し、`"full": true` ではすべての数式をセッションのプロファイルで評価します。反復する循環参照は呼び出しごとに 1 回進みます。反復計算がない場合、循環参照のセルとそれを参照する数式は前の値（または 0）を保ちます。

`{ "session": ..., "status": ..., "circularReferences": [...] }` を返し、数式キャッシュはワークブックの状態なので、セッションを変更あり（dirty）にします。`circularReferences` は未解決の循環参照にあるセルすべて（`Sheet1!C1`）の一覧です。循環を参照するだけのセルは含まず、反復計算では空です。手動計算では、次の呼び出しも `recalc` が true のときに計算待ちを計算します。

- `formulon_set_cells` と `formulon_set_range`: `recalc` の既定値は `true` です。
- `formulon_replace_cells`: `recalc` の既定値は `true` です。
- `formulon_get_cell`: `recalc` の既定値は `true` です。
- `formulon_get_range`、`formulon_preview_range`、`formulon_audit_formulas`: `recalc` の既定値は `false` です。

手動計算では、`recalc: false` で計算を後回しにできます。複数の変更を適用し、`formulon_recalc_session` を 1 回呼んでから、依存する範囲を読みます。

## 検索と置換

セルの値、数式の文字列、または両方を検索します。

```json
{
  "sessionId": "monthly-edit",
  "query": "budget",
  "target": "both",
  "matchCase": false,
  "wholeCell": false,
  "regex": false,
  "maxResults": 1000
}
```

`formulon_find_cells` の応答には `results`、`count`、`truncated` が入り、各結果にはシート、A1 参照、対象種別（`text` または `formula`）、一致した文字列が入ります。`target` の既定値は `both` です。各セルは、そのセルが保持している内容で検索します。数式を保持するセル（通常の数式セル、動的配列の起点、従来の配列数式の左上のセル）は `formulas` または `both` で数式の文字列が 1 回だけ一致し、計算結果は検索しません。それ以外のセルは `texts` または `both` で、書式を適用しない文字列としての値が一致します。対象は定数（数値と真偽値は `42`、`TRUE`、`FALSE` のような文字列として扱います）、スピル先のセル、従来の配列数式の左上以外のセルです。`C1:C2` の `{=ROW(C1:C2)*10}` では、`texts` の `"20"` は `C2` に一致し、`formulas` の数式は `C1` に一致します。`maxResults` の既定値は 1,000、上限は 10,000 です。`sheet` を省略すると全シートを検索します。

`formulon_replace_cells` は `replacement` を追加し、同じ照合オプションを使います。

- 置換できるのは文字列セルと数式の文字列で、数値・真偽値の定数は置換しません。
- 置換の対象は保存されている内容です。スピル先のセルと、従来の配列数式の左上以外のセルは飛ばし、起点の数式を書き換えます。配列数式はブロックを保ちます。
- 一致はすべて書き込み前に見つけ、書き込みは 1 回の計算にまとめます。
- `maxReplacements` を省略すると `maxResults` の値を使います。両方省略した場合は 1,000 件です。`maxReplacements` を指定した場合、その値が置換件数の上限になり、`maxResults` が追加の上限を課すことはありません。
- 置換は元の文字列や数式をエンジン経由で書き戻し、置換ごとに `before`、`after`、ステータスを返します。手動計算では、既定の `recalc: true` で書き込みが残した計算待ちを計算します。
- 正規表現はグローバル指定でコンパイルされ、大文字と小文字の区別は `matchCase` で決まります。
- `wholeCell` は `regex: false` の場合だけ有効です。正規表現でセル全体に一致させるには、`^` と `$` を使います。

## プレビューと保存

レイアウト、スタイル、結合、印刷設定を変更したときは、保存前にプレビューします。

この例を実行する前に、サーバーの作業ディレクトリへ `review` と `out` を作成してください。保存ツールとプレビューツールは親ディレクトリを作成しません。

```json
{
  "sessionId": "monthly-edit",
  "range": "Summary!A1:H24",
  "scale": 1,
  "showGridLines": false,
  "showPageBreaks": true,
  "recalc": false,
  "outputPath": "review/summary.png"
}
```

`formulon_preview_range` は最初に画像コンテンツ、次に JSON メタデータを返します。メタデータには選択したシートと範囲、論理サイズと拡大後のサイズ、フォント、ページ数、改ページ、セル位置、警告が入ります。

| 制限 | 値 |
| --- | --- |
| `scale` | 既定値は `1`。`0.25` から `2` まで指定できます |
| プレビューのセル数 | 10,000 セルまで |
| 画像の各辺 | 4,096 ピクセルまで |
| 画像の総ピクセル数 | 8,000,000 まで |
| SVG | 4 MiB まで |

`outputPath` の拡張子は `.png` または `.svg` にできます。結合セルを途中で切る範囲は拒否されます。

新しい保存先を明示して保存します。

```json
{
  "sessionId": "monthly-edit",
  "outputPath": "out/next-month.xlsx"
}
```

`formulon_save_session` は `session`、`outputPath`、バイト数、`format`、任意の `losses` を返します。`.xlsx` と `.xlsb` は拡張子で選ばれます。

保存は自動再計算を行いません。ただし手動計算では、保留中の数式を先に計算します（`calcOnSave` が無効な場合を除く）。

`.xlsb` の保存について:

- セッションで作ったものを含めてピボットテーブルを書き出し、`.xlsx` から開いたワークブックのカスタムビューも書き出します。
- 代替テキストを持つピボットテーブルや、キャッシュをデータなしで保存するピボットテーブルなど、バイナリ形式が保持できない内容は省き、`losses.deferredFeatures` に数えます。
- バイナリ形式がまったく保存できない内容（セキュリティ記述子を保持できない保護範囲など）を含むワークブックの保存は `IoFeatureNotWritable` で失敗し、何も書き出しません。

書き出し側が内容を削除または格下げした場合、セッションは変更あり（dirty）のままです。出力を後続の処理へ渡す前に、必ず `losses` を確認してください。

`outputPath` を省略すると、サーバーは以前の出力先または元の入力パスへフォールバックできます。元ファイルを残す必要がある手順では、常に保存先を明示してください。新規セッションにはフォールバックがなく、パスを省略すると `outputPath is required for a new workbook session` で失敗します。

## 応答とエラー {#responses-and-errors}

高レベルツールの成功応答は MCP の `content` に JSON テキストとして入ります。共通の `session` オブジェクトには、次の呼び出しに必要な状態が入ります。セルの値は次の形式です。

```json
[
  { "kind": "number", "value": 1200 },
  { "kind": "text", "value": "Approved" },
  { "kind": "error", "errorCode": 1, "errorName": "#DIV/0!" }
]
```

空白、真偽値、配列、参照、ラムダ値も `kind` を保持します。`formulon_table_operation` や `formulon_recalc_session` のように、エンジン呼び出しの結果を報告するツールは、それぞれのフィールド（`table`、`circularReferences`）と並べて `"status": { "ok": true, "status": 0, "message": "", "context": "" }` を返します。

失敗時は MCP `isError: true` を返し、内容は 2 つの項目です。1 つ目は `<StatusName>: <message> (<context>)` のテキスト（context がなければ括弧なし）、2 つ目は JSON の `{code, message, context}` です。エンジンの失敗もサーバーが出すエラーも同じ形式で、数式の構文エラーでは JSON に位置を示す `parseError` が加わります。

```text
NotFound: session not found (session=nope)
{"code":"NotFound","message":"session not found","context":"session=nope"}
```

主な原因は、未知のセッション、必須の操作フィールドの欠落、シートと範囲の矛盾、未対応の拡張子、エンジンのステータス失敗、読み書きできないパスです。サーバーは可能な限り変更の前に検証しますが、ネイティブ処理の失敗では部分的な変更が残る場合があります。セッションの `dirty` フラグを確認し、次の範囲を読み取ってください。

## テンプレート編集の例

エージェントには、具体的なファイルと保存先を渡します。

> `input.xlsx` をセッション `monthly-edit` で編集します。`Summary!B2` を `2026-10` に変更し、元ファイルは残してください。`Summary!B4` を再計算し、`Summary!A1:H24` を `review/summary.png` に描画し、ワークブックを `out/next-month.xlsx` に保存して損失情報を確認し、セッションを閉じてください。

主な MCP 呼び出しは次のとおりです。

```json
{
  "name": "formulon_open_workbook",
  "arguments": { "path": "input.xlsx", "sessionId": "monthly-edit" }
}
```

```json
{
  "name": "formulon_set_cells",
  "arguments": {
    "sessionId": "monthly-edit",
    "mutations": [
      { "type": "text", "a1": "Summary!B2", "value": "2026-10" }
    ],
    "recalc": false
  }
}
```

```json
{
  "name": "formulon_recalc_session",
  "arguments": { "sessionId": "monthly-edit" }
}
```

```json
{
  "name": "formulon_get_range",
  "arguments": {
    "sessionId": "monthly-edit",
    "range": "Summary!B2:B4",
    "includeFormulas": true,
    "recalc": false
  }
}
```

```json
{
  "name": "formulon_preview_range",
  "arguments": {
    "sessionId": "monthly-edit",
    "range": "Summary!A1:H24",
    "outputPath": "review/summary.png"
  }
}
```

```json
{
  "name": "formulon_save_session",
  "arguments": {
    "sessionId": "monthly-edit",
    "outputPath": "out/next-month.xlsx"
  }
}
```

```json
{
  "name": "formulon_close_workbook",
  "arguments": { "sessionId": "monthly-edit" }
}
```

後続の読み取りが不要な単一の書き込みなら、`formulon_update_workbook` で読み込みまたは新規作成、1 回の計算にまとめた 0 始まりの変更、保存をまとめられます。`outputPath` は必須で、変更は 1 から 10,000 件を受け付け、概要と保存時の診断を返します。対応する単発の読み取りは `formulon_inspect_workbook` で、既定ではファイルにキャッシュされた値を読みます。
