---
description: formulon-mcp で Excel 関数名のロケール変換、インストール済みエンジンのメソッドの検索、セッションのワークブック・シート・その他のハンドルに対する呼び出しを行う方法と、注意点を説明します。
---

# 高度な Workbook API

専用の MCP ツールで一般的なワークブック操作を行えます。サーバーは `@libraz/formulon` への依存範囲を宣言しています。実際に読み込まれたエンジンのバージョンは、各カタログ応答で確認してください。

専用ツールがない機能は、`formulon_workbook_api` と `formulon_workbook_call` でインストール済みの Formulon エンジンから直接扱えます。対象は `Workbook`、そこからたどれるシート、テーブル、ピボットテーブル、グラフなどのハンドル、エンジンのモジュール関数です。API カタログはサーバーが実際に読み込んだパッケージから作られ、シグネチャ、ドキュメント、読み書き区分、参照する TypeScript 宣言を含みます。

先にメソッドを調べ、インストール済みのシグネチャに合わせて呼び出してください。

## 関数検索と Excel プロファイル

関数名、メタデータ、ロケール変換には `formulon_function_lookup` を使います。`operation` は `names`、`metadata`、`localize`、`canonicalize`、`localizeFormula`、`canonicalizeFormula`、`localeFacts` のいずれかです。`profile` は `win-365-de_DE` のような [Excel プロファイル](/ja/mcp/workflow#excel-profile)の ID で、変換先を決めます。省略するとセッションのプロファイルを使います。`metadata` はロケールに依存しません。`names` は保存用の関数名を列挙します。応答は `{session, method, result}` で、`method` は実行したエンジン関数の名前（`Formulon.localizeFormula`）、`result` はその戻り値です。

| 操作 | 入力 | 結果 |
| --- | --- | --- |
| `localize`、`canonicalize` | `name` | 関数名 1 件を、プロファイルの表記へ、またはプロファイルの表記から変換します。Excel が関数名をローカライズするのは de_DE、fr_FR、es_ES、es_MX、pt_BR、ru_RU、it_IT、nl_NL です。他のプロファイルでは英語名のままです。 |
| `localizeFormula`、`canonicalizeFormula` | `formula` | 数式全体を、保存用の英語形式とプロファイルの表記の間で書き換えます。区切り文字や小数点も含みます。省略可能な `r1c1`、`baseRow`、`baseCol` で、プロファイル側を R1C1 形式にします。 |
| `localeFacts` | なし | 区切り文字、真偽値の名前、日付の順序、通貨の配置、ローカライズされたエラー名、`measured`、`collationMeasured` を返します。 |

```json
{
  "name": "formulon_function_lookup",
  "arguments": {
    "sessionId": "work",
    "operation": "localizeFormula",
    "formula": "=SUM(A1,1.5)",
    "profile": "win-365-de_DE"
  }
}
```

`de_DE` では `=SUM(A1,1.5)` が `=SUMME(A1;1,5)` になり、`canonicalizeFormula` で元に戻ります。

`r1c1: true` を付けると、プロファイル側の参照はそのプロファイルの R1C1 形式の文字と括弧で書かれ、`canonicalizeFormula` はそれを A1 形式に戻します。相対参照は、0 始まりの `baseRow`、`baseCol` のセルからの差で表します。この 2 つは一緒に指定します。基準が 4, 4（セル E5）なら、`=SUM(C3,$B$2)` は `de_DE` で `=SUMME(Z(-2)S(-2);Z2S2)`、`en_US` で `=SUM(R[-2]C[-2],R2C2)` になります。絶対参照には基準は要らず（`=$C$3` は `=R3C3`）、基準のない相対参照は失敗します。`r1c1` を付けずに基準だけ渡すと A1 形式のままです。[R1C1 形式の参照](/ja/workbook/language#r1c1)も参照してください。

## 検索、説明、呼び出し

メソッド名、対象の種類、シグネチャ、ソースドキュメントからライブカタログを検索します。

```json
{
  "name": "formulon_workbook_api",
  "arguments": {
    "operation": "search",
    "query": "pivotLayout",
    "limit": 20,
    "offset": 0
  }
}
```

検索結果には読み込んだエンジンの `version`、操作名、前後の空白を除いた `query`、`total`、`count`、`truncated`、`methods` が入ります。`limit` の既定値は 20、上限は 100 です。`offset` は 0 始まりです。`query` はメソッド名、対象の種類、シグネチャ、ドキュメントへの大文字小文字を区別しない部分一致です。`query` を省略するか空にすると、カタログ全体を順にたどれます。各メソッドには、それが属するハンドルが入ります。

```json
{
  "name": "getLayout",
  "target": { "kind": "Pivot", "keys": ["sheet", "pivot"] },
  "signature": "getLayout(): PivotLayout",
  "description": "Returns the pivot's layout, computed from its cache records; ...",
  "access": "read"
}
```

位置引数を組み立てる前に、`describe` でメソッドの説明を取得します。`method` には `Kind.method` を渡します。その名前のメソッドを持つ種類が 1 つだけなら、メソッド名だけでも構いません。

```json
{
  "name": "formulon_workbook_api",
  "arguments": {
    "operation": "describe",
    "method": "Sheet.addTable"
  }
}
```

応答には 1 つのメソッドと `declarations` が入ります。宣言には参照レコードと列挙型のソース説明および TypeScript 宣言が含まれます。ハンドルの種類はそれぞれ自分のメソッドで説明される対象なので、宣言には展開しません。宣言数、参照深度、文字数に上限があり、結果が途中で切れた場合は `declarationsTruncated` と `truncation` で示します。複数の種類が持つ名前をメソッド名だけで渡すと失敗し、修飾した名前の候補が返ります。

```text
InvalidArgument: update exists on several targets; name one of Table.update, Drawing.update, Picture.update, Chart.update, Shape.update, Slicer.update
{"code":"InvalidArgument","message":"update exists on several targets; name one of Table.update, Drawing.update, Picture.update, Chart.update, Shape.update, Slicer.update","context":""}
```

先に `formulon_open_workbook` に `{ "sessionId": "work" }` を渡してセッションを開きます。そのセッション、カタログの項目から作った `target`（その `kind` と、`keys` の各キーの値）、位置引数の JSON 配列を渡して呼び出します。

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "target": { "kind": "Sheet", "sheet": 0 },
    "method": "addMerge",
    "args": ["A1:D1"]
  }
}
```

キーには、途中のアクセサーが受け取る値を渡します。`sheet` はシート番号かシート名、`pivot` はそのシート上のピボットテーブル名か番号、`pivotCache` はキャッシュ ID、`table` はテーブル名、描画系のキーは `objectId` です。

`target` を省略するとワークブックが対象になり、`{ "kind": "Formulon" }` はエンジンのモジュール関数を指します。`args` の既定値は空配列です。

MCP ツールは引数順を変換せず、既定値を補わず、列挙型のメンバー名を変換しません。対象の種類にないメソッドや、キーが欠けた `target` は、エンジンを呼ぶ前に失敗します。

```text
NotFound: Workbook.addMerge is not a callable method (see formulon_workbook_api)
{"code":"NotFound","message":"Workbook.addMerge is not a callable method (see formulon_workbook_api)","context":""}
```

```text
InvalidArgument: target Sheet needs the key sheet
{"code":"InvalidArgument","message":"target Sheet needs the key sheet","context":""}
```

実用的なプロンプトは次のようになります。

> インストール済みの Formulon から、現在のシート表示を読むメソッドを探してください。説明を取得し、シート番号 0 に対して呼び出し、ワークブックは変更しないで結果を返してください。

エージェントはシート表示を検索して `Sheet` 種類の `getView` を見つけ、`Sheet.getView` の説明を取得してから、`target: { "kind": "Sheet", "sheet": 0 }` と `args: []` で呼び出します。TypeScript のレコードや列挙値が変わっても、古い手書き引数を送らずに済みます。

## 呼び出せるメソッド {#what-is-allowlisted}

呼び出せるメソッドは手書きのリストではありません。サーバーはインストール済み `@libraz/formulon` パッケージの TypeScript 宣言を解析し、`Workbook` インターフェースから出発します。

到達できる種類が返すインターフェースは、すべてハンドルの種類になります。返し方は、インターフェース名に対応する引数 1 つのアクセサー（`sheet(key)` は `Sheet` を返します）か、その型のプロパティ（`ooxml`）です。途中のアクセサーが受け取るキーが、その対象のキーになります。

エンジンモジュール自体の関数は `Formulon` 種類にまとまります。メソッドは、次のどちらかに当てはまると除外され、それ以外はカタログに入ります。

- **他のツールが受け持つもの。** `dispose` と `save` で始まるメソッドは除外します。閉じる操作と保存はセッション管理を通すからです。`formulon_close_workbook` と、`outputPath` を明示した `formulon_save_session` を使ってください。
- **JSON で表せないもの。** 生のバイト列（`Uint8Array`、`BytesInput`）、コールバック、`Map`、イテレーターをシグネチャに含むメソッドは除外します。`applyTheme`、`saveTheme`、`setIterativeProgress`、`Sheet.addPicture`、`Sheet.restoreDrawing`、`Sheet.iterRows`、`Picture.snapshot`、`Chart.snapshot`、`SheetOoxml.snapshotRangeXfs`・`restoreRangeXfs`・`remapRangeXfs`、`Formulon.getImageInfo`・`setLogSink` が該当します。画像ファイルの挿入や画像バイトの取得には、[画像操作](/ja/mcp/drawings#images)の `formulon_image_operation` を使います。

カタログには次の種類があります。

| 種類 | 対象のキー | 到達経路 | 対象範囲 |
| --- | --- | --- | --- |
| `Workbook` | なし（`target` 省略可） | セッションのワークブック | シート、再計算と計算設定、時計の固定、プロファイル、定義名、人物、ピボットキャッシュ、セルスタイルとテーブルスタイル、テーマ、ブックの保護 |
| `Sheet` | `sheet` | `Workbook.sheet` | 値と数式、行列の構造、寸法、表示、選択範囲、保護、結合、コメント、ハイパーリンク、入力規則、条件付き書式、AutoFilter、ページ設定とページ分割、スパークライン、データテーブル、テーブル・ピボットテーブル・グラフ・図形・スライサーの一覧と作成 |
| `Table` | `table` | `Workbook.table` | テーブルのプロパティ、スタイルオプション、列、AutoFilter |
| `PivotCache` | `pivotCache` | `Workbook.pivotCache` | ワークシートのソース、更新、フィールド、集計フィールドと集計アイテム、共有アイテム、レコード |
| `Pivot` | `sheet`、`pivot` | `Sheet.pivot` | レイアウトとセルへの書き出し、フィールドと軸、フィールド順、データフィールド、フィルター、グループ化、総計、スタイルオプション |
| `Drawing` | `sheet`、`drawing` | `Sheet.drawing` | すべての描画に共通するアンカーとプロパティ |
| `Picture`、`Chart`、`Shape`、`Slicer` | `sheet` と、`picture`・`chart`・`shape`・`slicer` のいずれか | `Sheet.picture`、`Sheet.chart`、`Sheet.shape`、`Sheet.slicer` | 各描画固有のプロパティと重なり順。`Chart` は種類、タイトル、凡例、軸、系列、データ要素、プロット、フィルター、ソース、グラフのデータも扱います |
| `WorkbookOoxml` | なし | `Workbook.ooxml` | フォント、塗りつぶし、罫線、表示形式、セル XF、セルスタイル XF、差分書式のレコード |
| `SheetOoxml` | `sheet` | `Sheet.ooxml` | 生の `<pageSetup>`、余白、印刷オプション、ヘッダー・フッター、`<sheetPr>`、AutoFilter の XML と、行・列・セル・範囲の XF インデックス |
| `Formulon` | なし | エンジンモジュール | 数式の評価、日時とシリアル値の変換、関数名とメタデータ、関数名と数式のローカライズ、ロケール情報、文字列の照合、プロファイル ID |

正確なメンバーは `formulon_workbook_api` で確認してください。エンジンの新しいリリースで種類やメソッドが増えればサーバーを変えずにそこへ現れ、削除されれば消えます。

カタログの各項目には `access` が付きます。サーバーが持つエンジン操作の台帳にメソッドがあれば台帳で、なければ名前の接頭辞で決まります（`get`、`list`、`has`、`is`、`evaluate`、`format`、`parse`、`compare` などは読み取り、`set`、`add`、`remove`、`update`、`insert`、`clear`、`recalc`、`refresh`、`project` などは書き込み）。どちらかが書き込みと判断すれば書き込みです。別のハンドルを返すだけのアクセサー（`sheet`、`pivot`、`pivotCache`）と、`Formulon` の関数はすべて読み取りです。

読み取りはセッションの `dirty` を変えません。書き込みは、エラー報告前にネイティブ状態が変わる可能性があるため、呼び出し前にセッションを変更あり（dirty）にします。書き込みに失敗した場合はセッションを調べ、対象範囲を読み取ってください。

専用ツールがある操作はそちらを使ってください。`formulon_shape_operation`、`formulon_sparkline_operation`、`formulon_data_table_operation`、`formulon_validation_operation`、`formulon_conditional_format_operation` は入力を検証し、A1 アドレスを解決し、列挙型の項目をメンバー名で受け取ります。生のメソッドはどれも行いません。

## 応答エンベロープ

`formulon_workbook_call` は `{session, target, method, result}` を返します。`target` はリクエストの対象に `kind` を補ったもの、`result` はメソッドの戻り値を JSON に変換したもので、ステータスで包みません。

```json
{
  "session": { "id": "work", "createdAt": "...", "updatedAt": "...", "dirty": true },
  "target": { "kind": "Sheet", "sheet": 0 },
  "method": "addMerge",
  "result": { "firstRow": 0, "firstCol": 0, "lastRow": 0, "lastCol": 3 }
}
```

何も返さない（`void` の）メソッドの応答には `result` がありません。結果に含まれるエンジンのハンドルは、その種類と識別用のプロパティ、さらにプロパティのレコードを持つハンドルならそのレコードに置き換わります。`Workbook.listSheets` は `[{"handle":"Sheet","index":0,"name":"Sheet1"}]`、`Workbook.addPivotCache` は `{"handle":"PivotCache","cacheId":1}` を返します。ネイティブのセル値は `{kind, value}` のレコードに、その他の型付き配列（照合クラス ID）は単純な JSON 配列になります。

レコードはエンジンの形のまま返るため、列挙型の項目はメンバー名ではなく、宣言にある序数（`PivotAxis = 0 | 1 | 2 | 3`）です。一覧で得たレコードは、そのまま対応する追加・設定の呼び出しに渡せます。`Sheet.listValidations` の項目は `Sheet.addValidation` に、`Pivot.listDataFields` の項目は `Pivot.setDataField` に戻せます。入力規則と条件付き書式の専用ツールは、同じレコードをメンバー名で返します。

エンジンの失敗は `<StatusName>: <message> (<context>)` 形式の MCP エラーになり、続いて `code`、`message`、`context` を持つ JSON 項目が入ります。

```text
SheetIndexOutOfRange: Workbook.sheet key 5 is out of range (1 sheet) (sheet_index=5)
{"code":"SheetIndexOutOfRange","message":"Workbook.sheet key 5 is out of range (1 sheet)","context":"sheet_index=5"}
```

## ワークブック時計を固定する

時刻依存の数式と相対期間のピボットテーブルフィルターは、確認作業の間は同じ瞬間で評価するべきです。`Workbook.setPinnedNow` は `DateInput` を 1 つ受け取ります。これは日時のレコードで、`hour`、`minute`、`second` は省略すると 0 になります。

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "method": "setPinnedNow",
    "args": [{ "year": 2026, "month": 10, "day": 1, "hour": 9, "minute": 30 }]
  }
}
```

`NOW()`、`TODAY()`、ピボットテーブルの相対期間フィルターの評価は固定した瞬間を使います。自動計算では、依存するセルを次に読んだときに固定が反映されます。手動計算では、`recalc: false` で読むと `formulon_recalc_session` を実行するまで古い値と `stale: true` が返ります。`getPinnedNow` で固定値を読みます。時計がホストに従っているときは `null` です。

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "method": "getPinnedNow",
    "args": []
  }
}
```

```json
{
  "session": { "id": "work", "createdAt": "...", "updatedAt": "...", "dirty": true },
  "target": { "kind": "Workbook" },
  "method": "getPinnedNow",
  "result": { "year": 2026, "month": 10, "day": 1, "hour": 9, "minute": 30, "second": 0 }
}
```

`null` を渡すと固定を解除し、ホストの時計に戻ります。

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "method": "setPinnedNow",
    "args": [null]
  }
}
```

固定値はインメモリのモデルにだけ存在し、保存されません。別プロセスでも同じ瞬間を使う場合は、セッションを開いた後に再度設定してください。

## 再計算と WASM ランタイム

サーバーは Formulon の既定の単一スレッド WASM モジュールを読み込みます。`Workbook.recalcParallel` は API をそろえるために呼び出せますが、このランタイムでは直列に評価され、`workerThreadsStarted: 0` を返します。通常の再計算には専用の `formulon_recalc_session` を使い、統計値が必要な場合だけ `recalcParallel` を使います。

```json
{
  "name": "formulon_workbook_call",
  "arguments": {
    "sessionId": "work",
    "method": "recalcParallel",
    "args": [0]
  }
}
```

`result` は統計のレコードそのもので、`cellsEvaluated`、`sccsProcessed`、`parallelSteps`、`serialFallbackSteps`、`cycleRecoveries`、`workerThreadsStarted`、`workerThreadsUsed` を持ちます。この呼び出しは、他の再計算メソッドと同じくセッションを変更あり（dirty）にします。成功した結果はエンジン呼び出しが通ったことを示すだけで、業務ルールの正しさは示しません。

## 低レベル API の注意点

### PivotCache とワークシートのソース

`Workbook.addPivotCache` は空のキャッシュを作ります。`PivotCache.setWorksheetSource` はソース範囲を記録するだけで、範囲を読みません。キャッシュのフィールドとレコードを作るのは `PivotCache.refresh` です。一度も更新していないキャッシュには、配置できるフィールドがありません。`formulon_create_pivot` はこれらの手順とソース範囲の検証を行います。

### ピボットテーブルのフィールド順

`Pivot.setFieldAxis` でフィールドを行または列の軸へ移すと、その軸の順序の末尾に追加されます。軸から外すと順序からも除かれます。順序をまとめて決めるには `Pivot.setRowFieldOrder` と `Pivot.setColumnFieldOrder` を使います。これらは軸に属するフィールドを丸ごと置き換え、指定したフィールドは軸に入り、指定しなかったフィールドは軸から外れます。フィールドの引数には、フィールド番号かソース上のフィールド名を渡します。

### ピボットテーブルの表示形式

`Pivot.addDataField`、`Pivot.setDataField`、`Pivot.updateField` の `numberFormat` は表示形式の ID ではなく、書式コード（`"#,##0.00"`）です。`WorkbookOoxml.addNumberFormat` は書式コードを登録して `numFmtId` を返します。この ID を使うのはセル XF レコードで、ピボットテーブルのフィールドには不要です。

### 印刷と表示の生の XML を扱う API

`SheetOoxml` 種類は、往復用に生の `<pageSetup>`、`<pageMargins>`、`<printOptions>`、`<headerFooter>`、`<sheetPr>`、AutoFilter の XML 断片を扱います。`Sheet` 側の型付きの対応メソッド（`updatePageSetup`、`updatePageMargins`、`updatePrintOptions`、`updateHeaderFooter`、`updateView`）はレコードを受け取ります。XML 断片や列挙値の序数を渡す前に、正確な宣言を調べてください。一般的なレイアウトには `formulon_print_settings`、`formulon_apply_layout`、`formulon_preview_range` の型付き経路を使います。

### 高度な呼び出し後の保存

低レベル呼び出しはファイルを書き込みません。結果と変更対象を確認してから、セッション API で保存します。保存先の `out` ディレクトリは、先にサーバーの作業ディレクトリに作成してください。保存ツールとプレビューツールは親ディレクトリを作成しません。

```json
{
  "name": "formulon_save_session",
  "arguments": {
    "sessionId": "work",
    "outputPath": "out/advanced-result.xlsx"
  }
}
```

保存後は、応答に `losses` があればその内容と、セッションの `dirty` を確認してください。`.xlsb` の保存では、セッション内で作ったピボットテーブルも書き出します。バイナリ形式のライターが表せないものは省き、`losses.deferredFeatures` に数えます。

確認後はセッションを閉じます。

```json
{
  "name": "formulon_close_workbook",
  "arguments": { "sessionId": "work" }
}
```

高レベルの全ツールは [ツールリファレンス](/ja/mcp/tools)、セッションの流れとエラーは [ワークフロー](/ja/mcp/workflow) を参照してください。
