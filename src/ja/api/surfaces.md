---
description: Formulon の JavaScript/WASM、Native Node、Python、CLI、C の各パッケージを、実行環境、成熟度、メソッドの違いで比較し、差異があるときの対処を示します。
---

# パッケージと実行入口

| 実行入口 | パッケージ | 実行環境 |
| --- | --- | --- |
| JavaScript / WASM | `@libraz/formulon` | ブラウザ、ワーカー、Node |
| Native Node | `@libraz/formulon-native` | Node.js N-API アドオン。npm には公開していないため、ソースからビルドします（[Native Node](/ja/runtimes/node-native)）。リリース CI は darwin-arm64、linux-x64、linux-arm64 向けにビルドします |
| Python | `formulon` | `wasmtime` で動く `py3-none-any` wheel |
| CLI | GitHub Releases の `formulon-<version>-<os>-<arch>.tar.gz` | 単体の `formulon` バイナリ。darwin-arm64、linux-x64、linux-arm64 向け |
| C ABI | `src/c_api/formulon_c.h` と `formulon_static`（または共有ライブラリの `formulon`） | 独自ホスト向け。ソースからビルドします |
| MCP | `@libraz/formulon-mcp` | エージェント向け stdio MCP サーバー |
| 表計算 UI | `@libraz/formulon-cell` | ブラウザ向け表計算 UI キット |

すべての実行入口は同じ計算コアを呼び出します。違いはパッケージ構成、ホスト言語、メモリ所有権と、[後述のメソッド差分](#method-differences)です。

<DiagramLayers label="C++17 計算コアから C ABI を経て WASM / Native Node / Python / CLI の各実行入口に届き、formulon-cell と formulon-mcp は WASM パッケージの上に構築される" :layers="[
  { title: 'コア', nodes: [{ label: 'C++17 計算コア', note: 'すべての実行入口が共有' }] },
  { title: 'C ABI', nodes: [{ label: 'formulon_c.h + コアライブラリ', note: '直接または間接に到達' }] },
  { title: '実行入口', nodes: [
      { label: '@libraz/formulon', note: 'WASM・ブラウザ / Node' },
      { label: '@libraz/formulon-native', note: 'Native Node・ソースビルド' },
      { label: 'formulon (Python)', note: 'wasmtime 上の wheel' },
      { label: 'formulon (CLI)', note: '単体バイナリ' }
    ]
  },
  { title: 'WASM の上に構築', nodes: [
      { label: 'formulon-cell', note: 'ブラウザ用の表計算 UI キット', tone: 'alt' },
      { label: 'formulon-mcp', note: 'エージェント向け stdio サーバー', tone: 'alt' }
    ] }
]" caption="すべての実行入口が同じ計算コアを共有します。formulon-cell と formulon-mcp は C ABI を直接バインドせず、WASM パッケージの上に作られています。" />

`formulon-cell` と `formulon-mcp` は C ABI に直接接続せず、WASM パッケージの上に構築されています。ブラウザや Node から `@libraz/formulon` を使う場合と同じ経路で計算コアに到達します。

::: info 用語: 実行入口
共有する C++17 計算コアを各ホスト環境から呼び出すためのパッケージ境界です。WASM、Python、CLI などは、直接または間接に C ABI 経由で同じコアを呼びます。ホスト言語、メモリ所有権、入出力の形、文書化された互換性の境界は実行入口ごとに異なる場合がありますが、共通の数式挙動は共有コアが定めます。
:::

## 実行入口ごとの成熟度

| 実行入口 | 成熟度 | 補足 |
| --- | --- | --- |
| WASM | 最も広い JS API | 生成された `formulon.d.ts`。ブラウザ、ワーカー、Node 対応 |
| Python | 広いワークブック API | `wasmtime` で動くラッパー。Python 3.10 以降。`with` ブロックを抜けるとワークブックを解放 |
| CLI | 用途を絞ったツール | `eval` / `recalc` / `dump` / `paginate` |
| Native Node | WASM と同じメソッド構成のネイティブバイナリ | API、エラー、値の意味は WASM と同じ。違いは下表のとおり |
| C ABI | 低レベル API 境界 | 他の実行入口が包んでいるすべての関数 |
| MCP | エージェント向け API | WASM の上に構築し、許可リストに基づいて呼び出す |
| `formulon-cell` | UI キット | TypeScript、React、Vue から埋め込める表計算 UI |

## メソッド差分 {#method-differences}

3 つのライブラリ用バインディングは、ワークブックモデル、`Workbook` と `Sheet` の分担、ハンドルクラス（`Table`、`Pivot`、`PivotCache`、`Drawing` と `Picture`、`Chart`、`Shape`、`Slicer`）、ジオメトリ、テーマとスタイル、型付き AutoFilter、テーブル、入力規則、コメント、画像、ピボットテーブル、印刷設定、プロファイル関連のヘルパーを共通で持ちます。名前は `wb.`（`Workbook`）、`ws.`（`Sheet`）、`formulon.`（モジュールまたはパッケージのオブジェクト）、ハンドルの変数名（`pivot.`、`chart.`、`table.`）で示します。違いがあるのは次の項目です。

| 機能 | WASM | Native Node | Python |
| --- | --- | --- | --- |
| ワークブックの解放 | `wb.dispose()` または `using` 宣言。メソッド実行中は `StatusCode.GraphRecalcReentrant` の `FormulonError` | `wb.dispose()` または `using` 宣言。メソッド実行中は `StatusCode.GraphRecalcReentrant` の `FormulonError` | `wb.close()` または `with` ブロック |
| メモリ使用量の推定 | `wb.getMemoryUsage()` | `wb.getMemoryUsage()` | `wb.get_memory_usage()` |
| 並列再計算 | `wb.recalcParallel()` と `wb.recalcFullParallel()`。ワーカーを使うのは `@libraz/formulon/threads` だけ | `wb.recalcParallel()` と `wb.recalcFullParallel()` | — |
| 読み取りが返すネイティブ値 | `getValue`、`getValues`、`listCells`、`iterRows`、`evaluateFormula`: `null`、`number`、`boolean`、`string`、`ExcelError`、2 次元配列 | WASM と同じ | `ws[...]`、`get_value`、`get_values`、`list_cells`、`iter_rows`、`evaluate_formula`: `None`、`float`、`bool`、`str`、`ExcelError`、行のリスト |
| タグ付きの値 | `getTypedValue`、`getTypedValues`、`evaluateTypedFormula`、`evaluateTypedFormulaArray` | WASM と同じ | `get_typed_value`、`get_typed_values`、`evaluate_typed_formula`、`evaluate_typed_formula_array` |
| 読み取り専用評価 | `ws.evaluateFormula()`（1×1 ならスカラー、それ以外は 2 次元配列）、`ws.evaluateFormulaArray()`（常に 2 次元） | WASM と同じ | `ws.evaluate_formula()`、`ws.evaluate_formula_array()` |
| パーツ単位のメンバー | `wb.ooxml.*`、`ws.ooxml.*` | WASM と同じ | `wb.ooxml.*`、`ws.ooxml.*`（snake_case） |
| 日付 | `ws.setValue(cell, Date)`（ローカルのフィールド）、`ws.getDate(cell)`、`wb.setPinnedNow(Date)` | WASM と同じ | `set_value` が `date`・`datetime`・`time` を受け取る。`ws.get_date(cell)`。`wb.set_pinned_now(datetime)`（naive はローカル、タイムゾーン付きは例外） |
| 色 | 入力は `ColorInput`（`'#RRGGBB'`、`'#AARRGGBB'`、`Color`）、出力は `Color`。`ws.getTabColor()` / `setTabColor()` | WASM と同じ | 同じ。`ws.get_tab_color()` / `set_tab_color()` |
| 反復計算の進捗コールバック | `wb.setIterativeProgress()` | `wb.setIterativeProgress()` | — |
| ログの受け取り先 | `formulon.setLogSink()` | `formulon.setLogSink()` | —（`formulon.set_log_min_level()` のみ） |
| プロファイル、関数カタログ、画像のヘルパー | `formulon` のメンバー: `localizeFormula()`、`getLocaleFacts()`、`compareText()`、`getFunctionMetadata()`、`getImageInfo()` など | WASM と同じ | モジュール関数: `formulon.localize_formula()`、`formulon.get_locale_facts()`、`formulon.compare_text()`、`formulon.get_function_metadata()`、`formulon.get_image_info()` など |
| 失敗の型とコード | `FormulonError`。`code` は `StatusCode.InvalidArgument` | WASM と同じ | サブクラスを持つ `FormulonError`。`code` は `StatusCode.INVALID_ARGUMENT` |
| 数式の構文エラー | `code` が 1000〜1014 で `parseError`（`{ code, start, end, line, column }`）を持つ `FormulonError` | WASM と同じ | `parse_error`（`code`、`start`、`end`、`line`、`column`）を持つ `FormulaSyntaxError`（`FormulonError` かつ `InvalidArgumentError`） |
| 読めないファイル | `Io*` の `StatusCode` を持つ `FormulonError` | WASM と同じ | `InvalidFileError` |
| エラーの表示名 | `ErrorDisplayName[code]` | `ErrorDisplayName[code]` | `ErrorCode.display_name` |
| セルへの添字アクセス | —（`ws.getValue('A1')`） | — | `ws['A1']`、`ws[row, col]`、`ws['A1:B2']`（行のリスト）、および同じ形の代入 |
| 手元の `Value` をネイティブ値にする | `formulon.toNative(value)` | `formulon.toNative(value)` | `formulon.to_native(value)` |
| シートの取得 | `wb.sheet(key)`、`wb.listSheets()`、`for (const ws of wb)` | WASM と同じ | `wb[key]`、`len(wb)`、反復、`in`、および `wb.sheet(key)` |
| 読み込み | `Workbook.load(bytes)`: `Uint8Array`、`ArrayBuffer`、型付き配列 | WASM と同じ | `Workbook.load(source)`: bytes、パス、バイナリストリーム |
| XLSB の保存 | `wb.save(WorkbookFormat.Xlsb)` | WASM と同じ | `wb.save('out.xlsb')`。ほかの拡張子では `format=` |
| enum の名前 | `formulon.enumName(table, value)` | WASM と同じ | `formulon.enum_name(table, value)` |
| 実行モデル | `createFormulon()` ごとに別のモジュールインスタンス | プロセス内のネイティブアドオン | プロセスに WebAssembly インスタンスが 1 つ。呼び出しは直列化、メモリは返却されず、アドレス空間は 32 ビット、トラップで全ワークブックが使用不能。並列処理は `multiprocessing` |

セルの引数は 3 つのバインディングすべてで `(row, col)` と A1 文字列のどちらでも受け取り、矩形は `'A1:B2'` を受け取ります。コレクションは `list*` で読み、テーブル、ピボット、条件付き書式のルール、保護範囲は番号でも名前でも指定できます。引数の契約はバインディング間で共通です。

2 つの JS パッケージは、エンジン呼び出しの前にすべての位置引数を検査します。必須引数の欠落、型の誤り、オブジェクトが宣言された位置へのプリミティブまたは `null` は `TypeError` で、どちらのパッケージも必須引数を既定値で補いません。型が正しい呼び出しをエンジンが拒否した場合は `FormulonError` を送出し、不正な値には `StatusCode.InvalidArgument`（2）を使います。

`@libraz/formulon-native` の TypeScript 宣言は `@libraz/formulon` と同じ列挙型（`PivotAxis`、`PivotAggregation`、`PivotSortOrder` など）を使うため、一方のパッケージの型で書いたコードは他方でもコンパイルできます。

Python は `Value` のペイロードを検証し（`ValueError` または `TypeError`）、整数引数の範囲を検査します（`ValueError`）。`FormulonError` のサブクラスは `ValueError`、`KeyError`、`IndexError` も兼ねます。

C ABI は不正な UTF-8 を `FM_STATUS_BINDING_UTF8ENCODING_ERROR`（7002）で拒否し、インデックス、個数、アウトラインレベルの引数の範囲を検査します。どのバインディングもこれらのステータスを返します。

C のレコードは先頭の `uint32_t struct_size`（`FM_STRUCT_INIT` で設定）によって末尾にフィールドを増やせ、値型は固定されているため、古いヘッダーでビルドしたネイティブのクライアントもそのまま動きます。`FM_CHECK_VERSION()` はヘッダーとリンクしたライブラリを比較します。

C ABI には、数式の構文エラーの位置を返す `fm_get_last_parse_error` もあり、ポインタを返す関数は `Lifetime: static`、`transient`、`owned (until <destroy fn>)` のいずれかを明記します。

CLI が公開するのは一部だけです。並列再計算の `--threads`、`--iterative`、ワークブックに対する `eval`（`--in`）、`dump --range`、[CLI リファレンス](/ja/api/cli) のサブコマンドがあります。解析できない数式は終了コード `65` です。

## 実行入口ごとの結果が食い違ったとき

同じワークブック・同じプロファイルで 2 つの実行入口が異なる値を返したら、不具合か、文書化された互換性差分として扱います。リポジトリの `make parity-test` は、CLI、npm の WASM パッケージ、Python wheel で共有の検証用ワークブックを評価し、ビルドされていないチャネルと値の不一致を分けて報告します。その他の違いはネイティブスレッド、コピーコスト、WASM のメモリ上限などの運用面です。

## 次に読むもの

- [WASM API](/ja/api/wasm) ─ JavaScript API
- [Python API](/ja/api/python) ─ トップレベルラッパー
- [CLI リファレンス](/ja/api/cli) ─ コマンド API
- [実行入口を選ぶ](/ja/start/choose-runtime) ─ 判断ガイド
- [シンボル索引](/ja/api/index-symbols) ─ 各実行入口のシンボル一覧
