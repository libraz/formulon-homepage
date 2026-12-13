---
description: '#DIV/0! などのスプレッドシートのエラー値とホスト側の失敗を Formulon がどう分けて扱うか、各バインディングでの処理の仕方を説明します。'
---

# エラーモデル

スプレッドシートのエラーは **値** です。`#DIV/0!` を返した数式はクラッシュしておらず、エラー値を生成しただけです。それを取得したホスト API 呼び出しは成功しています。この区別はすべてのバインディングで保たれます。

<CellFeatureDemo feature="error-values" />

::: info 用語: セルエラーとホスト失敗
*セルエラー* は `ExcelError` の値（タグ付きの形式では `kind = Error` の値）であり、バインディングを通じてデータとして流れます。*ホスト失敗* はホスト操作自体の失敗（バイト列の不正・ハンドル失効・入出力エラー・エンジン内部失敗）であり、別の経路（送出された `FormulonError`、非ゼロの終了コード、非ゼロの `fm_status_t`）で報告されます。
:::

<DiagramLayers
  label="ホスト呼び出しはまず成功か失敗かに分かれます。失敗した呼び出しはホスト失敗の経路で扱い、成功した呼び出しは値を返します。値が ExcelError ならセルエラー値としてインラインに表示し、それ以外はそのまま使います。"
  caption="セルエラーは成功した呼び出しが返すデータであり、ホスト失敗になるのは呼び出し自体が失敗したときだけです。"
  :layers="[
  { title: 'ホスト API の呼び出し', nodes: [{ label: 'ws.getValue / wb.recalc / wb.save', note: '結果を返すか例外を送出する' }] },
  { title: '呼び出しは失敗したか', nodes: [
    { label: 'はい: ホスト失敗', note: 'FormulonError・終了コード・fm_status_t', tone: 'alt' },
    { label: 'いいえ: 値を確認', note: '呼び出し自体は成功' }
  ] },
  { title: '返された値', nodes: [
    { label: 'ExcelError', note: '#DIV/0! · #VALUE! · #REF! · … をそのまま表示' },
    { label: 'null / number / boolean / string / 配列', note: '値をそのまま使う' }
  ] }
]" />

ホスト失敗はその経路で受け取り、再試行するか統合コードを直します。セルエラーはデータなので、インラインに表示して処理を続けます。

| エラー | 意味 |
| --- | --- |
| `#DIV/0!` | 0 除算 |
| `#VALUE!` | 型または値の不一致 |
| `#REF!` | 無効な参照（削除されたシート、壊れた範囲） |
| `#NAME?` | 未知の名前または関数 |
| `#NUM!` | 数値オーバーフロー / 不正な数値範囲 |
| `#N/A` | 値が利用できない |
| `#NULL!` | 範囲交差が空 |
| `#SPILL!` | 動的配列のスピルの衝突 |
| `#CALC!` | エンジンが結果を返せない |
| `#GETTING_DATA` | 外部参照の取得中 |
| `#FIELD!` | リッチデータ型のフィールド参照が無効 |
| `#BLOCKED!` | ワークブックまたはデータ型ポリシーにより操作がブロックされた |
| `#CONNECT!` | 外部データ接続の失敗 |
| `#EXTERNAL!` | 外部関数または外部依存のエラー |
| `#BUSY!` | 操作が現在ビジー状態（Real-Time-Data プロバイダーなど）。非同期またはストリームの [ホスト関数](/ja/tasks/host-functions) を呼ぶセルは、再計算が結果を反映するまでこの値になる |
| `#PYTHON!` | `PY` セルの評価中に発生したエラー |
| `#UNKNOWN!` | 認識できない、または対応付けのないエラーコード |

これが `ErrorCode` の全 17 種です（`src/value.h` の `kErrorTable`）。表示名はこの表から生成され、入力ワークブックから引き継いだだけのものも含めて 17 種すべてを扱います。JavaScript は `ErrorDisplayName[code]`（`formulon` のメンバーでもあります）、Python は `ErrorCode.display_name` で、どちらもワークブックなしで使えます。表にないコードには名前がなく、`ErrorDisplayName[999]` は `undefined`、Python の `ErrorCode(999)` は `ValueError` を送出します。`#PYTHON!` が出ても Formulon が Python を実行するわけではなく、`#GETTING_DATA` が出てもネットワークに接続するわけではありません。

バインディングはこれらをホスト言語の例外に変換せず、値として保持してください（API 誤用・入出力失敗を報告する場合を除く）。

下のパネルは、この一覧を実行中のエンジンから読み出したうえで、2 つの経路を並べて実行します。片方は呼び出しが成功したまま値としてエラーが返る数式、もう片方は 16 バイトのノイズを渡した `Workbook.load()` で、こちらは値そのものが返りません。

<ErrorsDemo />

## ホスト側の失敗経路

| 実行入口 | ホスト側の失敗経路 |
| --- | --- |
| WASM、Native Node | 呼び出しが `FormulonError` を送出します。`code` は `StatusCode` で、`message` と `context` が内容を説明します |
| Python | 呼び出しが `FormulonError`（またはそのサブクラス）を送出します。`code` は `StatusCode` で、`message` と `context` が内容を説明します |
| CLI | 非ゼロ終了コード + stderr 診断 |
| C ABI | 非ゼロ `fm_status_t` + `fm_get_last_error_message()` / `fm_get_last_error_context()` |
| MCP | ツールのエラー。テキストは `<StatusName>: <message> (<context>)` で、続く JSON の項目に `code`、`message`、`context` が入る（[MCP のワークフロー](/ja/mcp/workflow)） |

### 見つからないオブジェクトと名前の衝突 {#missing-and-conflicting-objects}

- 自然キーの検索で何も見つからず、`null` を返すと文書化されているメソッド（`getDefinedName`、`getComment`、`parseReference`）は、例外を送出しません。
- 存在しないテーブル、ピボット、条件付き書式のルール、保護範囲、描画オブジェクトを指定した呼び出し（`removeTable('Missing')`、`removeDrawing(id)`、`ws.chart(id)`）は `StatusCode.NotFound` を投げ、一覧の末尾を超える番号は `IndexOutOfRange` を投げます。
- すでに使われている名前や id で作成すると `StatusCode.AlreadyExists`（Python では `AlreadyExistsError`）を投げます。
- ワークブックの状態が原因の拒否は `StatusCode.PreconditionFailed` を投げます。Python ではこれを `code == StatusCode.PRECONDITION_FAILED` の `FormulonError` として送出します。

### Python の例外 {#python-exceptions}

Python の例外はすべて `FormulonError` のサブクラスで、`code` によって選ばれます。各サブクラスは組み込み例外も継承するので、汎用の `except` 節でも対応する失敗を捕捉できます。

| 例外 | 送出される場合 | 継承する組み込み例外 |
| --- | --- | --- |
| `InvalidArgumentError` | `StatusCode.INVALID_ARGUMENT` | `ValueError` |
| `AlreadyExistsError` | `StatusCode.ALREADY_EXISTS` | `ValueError` |
| `NotFoundError` | `StatusCode.NOT_FOUND` | `KeyError` |
| `IndexOutOfRangeError` | `SHEET_INDEX_OUT_OF_RANGE`、`INDEX_OUT_OF_RANGE` | `IndexError` |
| `WorkbookClosedError` | `BINDING_INVALID_HANDLE`、`close()` 後の操作すべて | `ValueError` |
| `FormulaSyntaxError` | 1000 から 1014 のパーサーステータス（`PARSER_UNEXPECTED_TOKEN` など）。`InvalidArgumentError` ではない | `ValueError` |
| `InvalidFileError` | バイト列をワークブックのパッケージとして開けない場合。`IO_ZIP_CORRUPT`、`IO_ZIP_BOMB`、`IO_ZIP_SLIP`、`IO_XML_*`、`IO_RELATIONSHIP_BROKEN`、`IO_CONTENT_TYPE_INVALID`、`IO_SHEET_CORRUPT`、`IO_XLSB_*` のレコードやパートの破損。`IoError` の一種 | `ValueError` |
| `IoError` | それ以外の I/O ステータス（5000 から 5999）。`IO_IMAGE_UNSUPPORTED` などと、保存を拒否する `IO_WRITE_FAILED`、`IO_XLSB_RETAINED_PART_STALE`、`IO_FEATURE_NOT_WRITABLE` | なし |
| `EvaluationError`、`FunctionError`、`RecalcError`、`SecurityError`、`BindingError`、`PivotError`、`PrintError` | その名前の範囲のステータスのうち、より狭いクラスがないもの | なし |

- より狭いクラスがないステータスは、その範囲のクラスが送出されます。どの範囲にも属さないステータスは `FormulonError` 自体が送出されます。
- ホスト側のコードでは `FormulonError(code, message="", context="", parse_error=None)` で例外を作れます。返るのは、その `code` に対してエンジンが送出するのと同じサブクラスです。
- `ws["A1"] = "=SUM("` や `set_formula` が失敗すると `FormulaSyntaxError` が、壊れたアーカイブを `Workbook.load` に渡すと `InvalidFileError` が送出されます。
- `str(e)` は `[CODE_NAME] message` の形（例: `[INVALID_ARGUMENT] unknown function`）で、構造化された詳細は `e.context` にあります。
- JavaScript の `FormulonError` は単一のクラスです。`e.code` を `StatusCode.*` と比較し、名前は `formulon.enumName(formulon.StatusCode, code)` で取得します（`'InvalidArgument'` など）。

## バインディング引数の検証

WASM と Native Node の JavaScript バインディングは、どちらもエンジン呼び出しの前にすべての位置引数を同じ規則で検査します。

- 必須引数の欠落、型の誤り、オブジェクトが宣言された位置へのプリミティブ、配列、`null` は `TypeError` になります（ただしオプション引数の `null` はオプションなしとして扱います）。
- 有限でない値・小数・範囲外の整数は `RangeError` になります。
- 負の位置または末尾を超えた位置は `StatusCode.IndexOutOfRange`（シートのインデックスは `StatusCode.SheetIndexOutOfRange`）の `FormulonError`、負の座標や数量（行、列、個数、長さ）は `StatusCode.InvalidArgument` の `FormulonError` になります。
- どちらのパッケージも、欠落した引数を `0`、`""`、`false`、空オブジェクトで補いません。
- ネストしたレコードも検査し、ワークブックを変更する前に失敗します。
- 位置引数の 64 bit カーソルやオフセットは `Number.MAX_SAFE_INTEGER` 以下に制限され、省略または null のオプション項目は宣言された既定値を使います。
- 孤立した UTF-16 サロゲートを含む文字列は、引数でもフィールドでも `StatusCode.BindingUtf8EncodingError` で拒否され、何も変更しません。

### コールバックとエンジンによる拒否 {#callbacks-and-engine-rejections}

- `setIterativeProgress` に渡すような、関数でないコールバックは `TypeError` になります。
- 型は正しくてもエンジンが拒否する引数（たとえば 7 を超えるアウトラインレベル）は、どちらの JavaScript パッケージでも `StatusCode.InvalidArgument`（2）の `FormulonError` を送出します。
- Python も整数に同じ規則を適用します。整数が必要な所に `float` や `bool` を渡すと `TypeError`、負の位置は `IndexOutOfRangeError`、負の座標や数量は `InvalidArgumentError`、引数の幅を超える整数は `ValueError` です。
- `Value` はペイロードが種類に合わないとき `ValueError` または `TypeError` を送出します。

### バイト、文字列、範囲の入力 {#byte-string-range-inputs}

- `Workbook.load` や画像 API などのバイト入力は `ArrayBuffer` と任意の型付き配列を受け取ります（Node の `Buffer` は `Uint8Array` です）。これ以外は文字列も含めて、メソッド名・引数名・受け取った型を示す `TypeError` になります。`Blob` は先に `await blob.arrayBuffer()` で読みます。
- 文字列の引数と項目は、ネストしたものも含めて JavaScript の文字列だけを受け取ります。`ArrayBuffer` や型付き配列は `TypeError`（`Sheet.setText text must be a string`）です。
- A1 形式の文字列でも `CellRect` でもない範囲の引数は、どのバインディングでも `TypeError`（`Sheet.listShowPhoneticCells range must be a CellRect or an A1 string`）になります。
- バインディングが拒否した入力（`TypeError`、`RangeError`）は、`FormulonError` とも Excel のセルエラー値とも別のものです。

## 引数と構造の検査が返すステータス {#statuses-returned-by-argument-and-structure-checks}

以下は、送出される `FormulonError` の `code` を `StatusCode` のメンバー名で示したものです。Python では大文字のスネークケース（`StatusCode.INVALID_ARGUMENT`）で綴ります。

| ステータス | 返る場合 |
| --- | --- |
| `InvalidArgument`（2） | 個数やアウトラインレベル（7 超）が範囲外、行・列・個数・長さが負、シートハンドルに渡した A1 アドレスにシート名が付いている・複数セルにまたがっている・アドレスではない、条件付き書式のルールをシートがすでに使っている id で追加した、またはグラフの系列の点数が Excel の 1 列に入る数を超える。 |
| `IndexOutOfRange`（13） | コレクションのインデックスが末尾を超えている（たとえばセル XF テーブルの外の `xf_index` や `remapRangeXfs` の変換先）。 |
| `SheetIndexOutOfRange`（10） | シートのインデックスが最後のシートを超えている。 |
| `AlreadyExists`（7） | シート、定義名、テーブル、テーブルスタイル、セルスタイル、人物、スレッドコメント、スライサー、保護範囲、ピボットキャッシュ id、ピボットフィールド、ピボットアイテムに、すでに使われている名前または id を付けた。 |
| `PreconditionFailed`（9） | 最後のシートまたは表示中の唯一のシートを削除・非表示にしようとした、非表示のシートをアクティブにしようとした、テーブルの範囲や新しいピボットテーブルの範囲が別のオブジェクトと重なる、ピボットテーブルを別のピボットテーブルの上へ移動しようとした、ピボットテーブルが使っているピボットキャッシュを削除しようとした、行・列の挿入と削除がデータテーブル、旧来の配列ブロック、ピボットテーブルを横切る、またはそれらやテーブルをグリッドの端より先へ押し出す。データテーブルの結果範囲へセルを書き込む。 |
| `InvalidSheetName`（11） | シート名が空、長すぎる、使えない文字を含む、アポストロフィで始まるまたは終わる。`win-*` プロファイルでは、大文字小文字を問わず `History` も該当する。 |
| `IoSheetCorrupt`（5012） | 読み込んだ `.xlsx` または `.xlsb` に、アポストロフィで始まるまたは終わるシート名がある。 |
| `IoFeatureNotWritable`（5028） | `.xlsb` の保存で、XLSB ライターが書けない機能に当たった。もう一方の形式への保存で、保存されていたとおりに保ったリッチ値のメタデータのうち変換できないものを、まだセルが指している。またはリッチ値を保存されていたとおりに保つワークブックで `setCellPicture` を呼んだ。何も書き込まない。エラーの `context` の `kind=` が機能を、シート単位の機能では `sheet_index=` がシートを示す。 |
| `SecurityResourceLimit`（6005） | Excel の制限ではない、エンジン自身の上限を超えた。ファイルが [読み込みの上限](/ja/compatibility/file-format-support#load-limits) を超える場合（大きすぎるパーツ、多すぎるパーツ、2^25 レコードスロットを超えるピボットキャッシュなど）と、範囲に書式を付ける呼び出し（`setRangeXfIndex`、`remapRangeXfs`、`setHyperlink`、`removeHyperlink`、`clearHyperlinks`）が、行全体でも列全体でもない 134,217,728 セル超の範囲を受けた場合。コンテキストは `part=<name> requested=<n> limit=<n>` で始まり（書式を付ける範囲なら `part=styled_range_cells requested=135266175 limit=134217728`）、メッセージは文章。対象の一覧は [エンジンの上限](#engine-ceilings) にある。Python は `SecurityError` を送出する。ステータス 5002 は廃止済みで、番号は再利用しない。 |
| `GraphRecalcReentrant`（4005） | 計算中に実行されるコールバック、つまり反復計算の進捗コールバックや [ホスト関数](/ja/tasks/host-functions) のコールバックから、ワークブックのメソッドを呼んだ。呼べるのは `hasPendingHostCalls()` だけ。呼び出しは何も変更しない。JS パッケージでは `FormulonError` として送出し、Python は `RecalcError` を送出する。C では、こうしたコールバックからの編集を、計算モードにかかわらず何も適用せずに拒否する。 |
| `BindingUtf8EncodingError`（7002） | C ABI のテキスト引数が整形式の UTF-8 でない。 |

### エンジンの上限 {#engine-ceilings}

Excel の制限ではない、エンジン自身の上限を超えると、すべて `SecurityResourceLimit`（6005。Python は `SecurityError`）で失敗します。エラーのコンテキストは `part=<name> requested=<n> limit=<n>` で始まります。

| `part` | 上限 |
| --- | --- |
| `sheets` | 65,535 枚を超えるシートの追加またはコピー |
| `styled_range_cells` | 行全体でも列全体でもない、134,217,728 セルを超える範囲に書式を付ける呼び出し |
| `values_range` | 4,194,304 セルを超える `getValues` と `getTypedValues` |
| `ranges` | 1 回の呼び出しで 16,384 を超える範囲。範囲が 0 個なら `InvalidArgument` |
| `threads` | 8 を超えるスレッド数。負の数は `InvalidArgument` |
| `print_pages` | 2^24 ページを超えるページグリッド |
| `pivot_result_cells` | セル数の上限を超えるピボットテーブルの結果 |
| `image_bytes` | 32 MiB を超える画像 |
| `location_path` | 1,024 バイトを超えるワークブックの保存場所のパス |
| `sparkline_items` | 65,536 個を超えるスパークラインを持つグループ |
| `array_cells` | 10,000,000 セルを超える旧来の配列数式 |
| `array_elements` | 読み込み時の、65,536 要素を超える `.xlsb` の配列定数 |
| `gradient_stops` | 塗りつぶしにある 1,024 を超えるグラデーション分岐点（書き込みと読み込みの両方）。読み込みは分岐点を落とさずに失敗します |
| `page_setup_xml`、`page_margins_xml`、`print_options_xml`、`header_footer_xml`、`sheet_pr_xml` | サイズの上限を超える、印刷設定の生の XML 断片 |
| `zip_parts`、`zip_total_bytes` | パッケージがリーダーのパーツ数またはサイズの上限を超えるファイルや描画の編集 |

配列数式や動的配列がセル数の予算を超える場合も、ファイルの読み込み時に同じ形で失敗します。Excel 自身の上限は `InvalidArgument` のままで、コンテキストには同じ形のキーが付きます。`manual_breaks`（1 つの軸で 1,026 を超える手動の改ページ）、`chart_points`（Excel の 1 列の行数を超えるグラフ系列）、`pivot_field_items`（数値のピボットグループで 1,048,576 を超える項目。グループを作り直す更新は `PreconditionFailed` で失敗します）と、20,000 を超えるスライサーの列数です。圧縮率の検査は `IoZipBomb` のままで、キーは `zip_entry_ratio` です。

## 数式の構文エラー {#formula-syntax-errors}

解析できない数式は、セルの値ではなくホスト失敗です。呼び出しは例外を送出し、何も変更しません。数式がどこから入っても同じです。対象は `setFormula`、`=` で始まる文字列を渡した `setValue` / `setValues` / `ws[...] =`、`evaluateFormula`、定義名、条件付き書式や入力規則の数式、テーブル列の数式、ピボットの計算フィールドや計算アイテム、不正なテキストを渡した `parseReference` です。

| 実行入口 | 送出されるもの | 項目 |
| --- | --- | --- |
| JavaScript | `FormulonError` | `code` は 1000 から 1014 のパーサーステータス。`parseError` は `{ code, start, end, line, column }` |
| Python | `FormulaSyntaxError`（`FormulonError` かつ `ValueError`） | `code` と、`parse_error`（`code`、`start`、`end`、`line`、`column` を持つ `ParseError`） |
| CLI | 終了コード 65 | stderr に `formulon: eval: <message> at <line>:<column>` |
| C ABI | パーサーステータス | `fm_get_last_parse_error(int32_t* out_present, fm_parse_error_info_t*)` が位置を返します |

- `parseError.code` は `ParseErrorCode`（`UnexpectedEof`、`ExpectedCloseParen`、`NestedFormulaTooDeep` など）で、`enumName(ParseErrorCode, code)`（Python は `enum_name`）で名前を取得できます。
- `start` と `end` は渡したテキストに対する UTF-16 のオフセットで、`end` は含みません。`line` と `column` は 1 始まりです。
- 位置を特定できない失敗は、テキスト全体を指します。
- レコード引数では `context` が項目名を示します（`field=formula2`）。
- Python の `parse_error` は、エンジンが位置を記録しなかった場合 `None` です。

`#NAME?` になるのは、未知の名前を含む整形式の数式（`=NOSUCH(1)` など）だけです。`=` だけの文字列は構文エラーで、`+`、`-`、`@`、全角の `＝` で始まる文字列は数式になりません。信頼できないテキストは `ws.setText(cell, text)`（Python は `set_text`）で入力してください。常にテキストとして保存されます。

| 入力経路 | 結果 | ワークブックの変更 |
| --- | --- | --- |
| `ws.setFormula()` / `ws.set_formula()`、および値の setter に渡した `=` 文字列 | 構文エラーが送出されます | 既存セルの数式とキャッシュ値は変わりません。 |
| `formulon.evaluateFormula()` / `ws.evaluateFormula()` | 不正なテキストは構文エラーが送出されます。未知の関数を含む整形式の数式は、`ExcelError` の `#NAME?` を返します | 読み取り専用で、セルや依存グラフは変わりません。 |
| 不正な保存済み数式を含むインポート済みワークブック | 保存テキストは保持され、セルは `#NAME?` になります | ワークブック記録を保持するため、内容を確認して書き換えられます。 |

関数呼び出しが 65 段を超えてネストした数式は、Excel と同じく解析エラーコード `NestedFormulaTooDeep` で拒否され、セルは以前の数式を保ちます。丸括弧 256 段、単項符号 1024 個までは解析と評価ができます。

たとえば `=SUM(` は `parseError.code` が `UnexpectedEof`、オフセット 5 で送出されます。同じテキストがインポートファイルに含まれていれば保持され、`#NAME?` に評価されます。ファイル由来の構文エラーは読み込み時に例外になりません。送出されるのは、要求した変更が起きなかったホスト失敗です。

入力経路ごとのケースは、Formulon ソースツリーの `tests/c_api/formulon_c_formula_entry_test.cpp` と `src/eval/adhoc_eval.cpp` で検証しています。

## Excel エラーの読み取り

ネイティブな読み取りは、Excel エラーを `ExcelError` として返します（JavaScript は `formulon` オブジェクトのメンバー、Python は `from formulon import ExcelError`）。`code`（`ErrorCode`）と、`#DIV/0!` のような文字列表現（`toString()`、Python は `str()`）を持ちます。`ws.setValue` に `ExcelError` を渡すと、セルエラーとして保存されます。タグ付きの形式（`getTypedValue`、`evaluateTypedFormula`）では、同じエラーが `kind = Error` の `Value` になります。

## C ABI の値種別

| 種別 | 意味 |
| --- | --- |
| `FM_VALUE_KIND_BLANK` | 空セル |
| `FM_VALUE_KIND_NUMBER` | IEEE-754 double |
| `FM_VALUE_KIND_BOOL` | 真偽値 |
| `FM_VALUE_KIND_TEXT` | UTF-8 のワークブック所有テキストビュー |
| `FM_VALUE_KIND_ERROR` | Excel エラーコードの序数 |
| `FM_VALUE_KIND_ARRAY` | 予約済みペイロード |
| `FM_VALUE_KIND_REF` | 予約済みペイロード |
| `FM_VALUE_KIND_LAMBDA` | 予約済みペイロード |

## 処理パターン

ホスト失敗は例外として送出されるので、呼び出しを `try` で囲みます。セルエラーは `ExcelError` として返るので、型の判定で扱います。

```js run
import createFormulon from '@libraz/formulon';
const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.setFormula('A1', '=1/0');
  const value = ws.getValue('A1');
  if (value instanceof formulon.ExcelError) {
    // セルエラーはデータなので、表示して処理を続けます。
    console.log(`error value ${value}`); // error value #DIV/0!
  }
  try {
    ws.setFormula('A2', '=SUM(');
  } catch (e) {
    // ホスト失敗は例外になり、構文エラーは位置を持ちます。
    if (e.name !== 'FormulonError') throw e;
    console.log(formulon.enumName(formulon.StatusCode, e.code), e.parseError.start); // ParserUnexpectedToken 5
  }
} finally {
  wb.dispose();
}
```

```python run
from formulon import ExcelError, FormulaSyntaxError, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = "=1/0"
    value = ws["A1"]
    if isinstance(value, ExcelError):
        # セルエラーはデータなので、表示して処理を続けます。
        print(f"error value {value}")  # error value #DIV/0!
    try:
        ws["A2"] = "=SUM("
    except FormulaSyntaxError as e:
        # ホスト失敗は例外になり、構文エラーは位置を持ちます。
        print(e.code.name, e.parse_error.start)  # PARSER_UNEXPECTED_TOKEN 5
```

## 次に読むもの

- [数式エンジン](/ja/workbook/formula-engine) ─ エラーの伝播
- [トラブルシュート](/ja/start/troubleshooting) ─ よくあるホスト失敗
