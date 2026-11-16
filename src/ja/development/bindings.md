---
description: 'Formulon のバインディングが担う役割と担わない役割を説明します。ホスト型の変換と C ABI の呼び出しに徹し、計算とロケールの処理はコアに置きます。'
---

# バインディング

バインディングはホスト環境にワークブック操作を公開し、計算はコアに残します。各言語で使いやすい型や操作方法に合わせて、C ABI を呼び出します。

::: info 用語: バインディング
ホスト側の型（`Uint8Array` / `bytes` / `bytearray` / バイト列のポインタと長さなど）をエンジン入力に、エンジン出力をホスト側の型に変換する薄い層です。バインディングは数式の意味論を実装せず、データの形を整え、リソースの寿命を管理します。
:::

<DiagramLayers
  label="ホスト側の型はバインディング（WASM、Native Node、Python、CLI、MCP）を通って入り、いずれも C++17 コアの手前にある C ABI を呼び出します。"
  caption="バインディングが行うのはホスト側の型と寿命の変換だけで、計算は常に C ABI の先にあるコアで行われます。"
  :layers="[
  { title: 'ホスト側の型', nodes: [
    { label: 'Uint8Array / Buffer', note: 'WASM・Native Node' },
    { label: 'bytes / bytearray', note: 'Python' },
    { label: 'バイト列のポインタ + 長さ', note: 'C ABI への入力' },
    { label: 'JSON 入力', note: 'MCP ツール' }
  ] },
  { title: 'バインディング', nodes: [
    { label: 'WASM', note: 'シングルと pthread の入口' },
    { label: '@libraz/formulon-native', note: 'ソースからビルド、npm 未公開' },
    { label: 'Python', note: 'コンテキストマネージャー・bytes' },
    { label: 'CLI', note: 'argv・stdio・終了コード' },
    { label: 'MCP', note: 'JSON 入出力・セッション' }
  ] },
  { title: '境界', nodes: [{ label: 'C ABI', note: '互換性を保つインターフェース' }] },
  { title: 'コア', nodes: [{ label: 'C++17 コア', note: 'パーサ・評価器・計算グラフ・ファイル入出力' }] }
]" />

## 担当すること

- ホストのバッファを C ABI が受け取れるワークブックのバイト列に変換します。
- ワークブックハンドルとリソースの寿命（いつ解放するか）を管理します（WASM の `dispose()`、Python のコンテキストマネージャー、Native Node の `dispose()` と GC フォールバック、CLI のプロセス終了、MCP セッションの終了）。
- スプレッドシート値をホスト値（ネイティブな数値、文字列、`ExcelError`、日付、色）に変換し、タグ付きの `Value` も取得できるようにします（セルエラーが例外ではなく値であり続けるようにします）。
- 計算エラーと入出力エラーを公開します（スプレッドシートのエラー値を失わない形にします）。
- セルを引数に取る呼び出しは A1 文字列でも `(row, col)` でも、矩形は `'A1:B2'` でも受け取り、コレクションは `list*` メソッド 1 つで読み、テーブル・ピボット・ルール・保護範囲の名前は番号に解決します。これらはバインディングのファサードにあり、C ABI は数値の番号のままです。
- 各ホスト用の [API](/ja/api/) を公開します。

ロケールの挙動はコアに置きます。C ABI と JS / Python バインディングは、完全な Excel プロファイル ID（`ProfileId`）を渡してプロファイル選択、関数名の変換、数式のローカライズ、ロケール情報の取得を行います。人間向けの関数メタデータはホスト側の責務で、エンジンのカタログではロケールに依存しません。

## 担当しないこと

バインディングは次のことを **しません**。

- 数式の意味論を実装しません（パーサ / 評価器はコアが担当します）。
- ワークブックの読み込みを重複実装しません（OOXML / XLSB のリーダーはコアが担当します）。
- プロファイル固有の挙動を追加しません（プロファイルはワークブック状態であり、C ABI 経由で設定されます）。
- 独自の再計算が必要なセルの集合・依存関係グラフ・再計算スケジューラを導入しません（すべてコアが担当します）。

::: warning バインディングで Excel を再実装しないこと
関数結果の特別扱いや、コアと異なる値変換が必要なら、コア側を修正します。評価器にケースを追加し、Oracle ゴールデンデータを追加すれば、すべてのバインディングが同じ挙動を取り込めます。バインディングごとに修正するとずれが広がります。
:::

npm の WASM バインディングは、単一スレッドの `@libraz/formulon` 入口と pthread の `@libraz/formulon/threads` 入口を公開します。どちらも C ABI、ワークブック API、TypeScript 宣言を共有し、ワーカーを使う並列再計算に対応するのは後者だけです。

## 実例

| バインディング | ホスト側で扱う型・操作 | 触らない領域 |
| --- | --- | --- |
| WASM | `ArrayBuffer` と型付き配列、ネイティブな値の読み取り、`ExcelError`、`FormulonError` による失敗、非同期モジュールファクトリ、直列版／pthread 版の入口選択 | 関数の意味論・ファイルの読み込み・計算グラフ |
| Native Node | N-API `Buffer`、ネイティブな値の読み取り、同期 API、`dispose()` / `getMemoryUsage()` | 関数の意味論・ファイルの読み込み・計算グラフ |
| Python | `bytes`、コンテキストマネージャー、`FormulonError`、ネイティブな値の読み取り、`ExcelError`、`FormulaSyntaxError` | 関数の意味論・ファイルの読み込み・計算グラフ |
| CLI | `argv`、stdin / stdout / stderr、終了コード | 関数の意味論・ファイルの読み込み・計算グラフ |
| MCP | JSON 入出力、セッションマップ、エンジンが宣言するメソッドの呼び出し | 関数の意味論・ファイルの読み込み・計算グラフ |

## 値の契約

どのバインディングも、値の境界では同じ契約に従います。JavaScript のパッケージと Python は同じ形を共有し、C ABI はその下にあるタグ付きの形式です。

| 項目 | JavaScript（WASM、Native Node） | Python | C ABI |
| --- | --- | --- | --- |
| 読み取り | `getValue`、`getValues`、`evaluateFormula` は `null`、数値、真偽値、文字列、`ExcelError`、2 次元配列のいずれかを返します | `ws["A1"]`、`get_value`、`evaluate_formula` が同じ形を返します。数値は `float` です | `kind` を持つ `fm_value_t` |
| タグ付きの読み取り | `getTypedValue`、`evaluateTypedFormula` は `Value` を返します | `get_typed_value`、`evaluate_typed_formula` | `fm_value_t` そのもの |
| Excel エラー | `code` と `toString()` を持つ `ExcelError` | `code` と `str()` を持つ `ExcelError` | コードの序数を持つ `FM_VALUE_KIND_ERROR` |
| 日付 | `setValue(cell, new Date(...))` はシリアル値で保存します（ローカルの成分、date1904 に対応）。`getDate(cell)` で `Date` として読み戻します | `date`、`datetime`、`time` はシリアル値で保存します。`get_date` で `datetime` として読み戻します | シリアル値のみ |
| 色 | 入力は `ColorInput`（`'#RRGGBB'`、`'#AARRGGBB'`、`Color`）。出力は `Color { kind, argb, theme, tint, indexed }` で、`argb` は AARRGGBB の数値です | 同じ形 | `fm_color_t` |
| パーツ単位のメンバー | `wb.ooxml.*`、`ws.ooxml.*`（フォント、塗りつぶし、罫線、表示形式、XF 番号、XML 断片） | `wb.ooxml.*`、`ws.ooxml.*` | 数値の番号を使うパーツ単位の関数 |
| 解析できない数式 | パーサーステータスと `parseError` を持つ `FormulonError` | `parse_error`（`ParseError`）を持つ `FormulaSyntaxError` | パーサーステータス。位置は `fm_get_last_parse_error` |
| 入力のバイト列 | `ArrayBuffer` または型付き配列 | `bytes` 互換 | バイトポインターと長さ |
| レコード | 素のオブジェクト。余分な位置引数は `TypeError` | キーワード引数と位置引数 | 先頭が `uint32_t struct_size` のレコード。`FM_STRUCT_INIT(T)` で設定します |

読み取りは、計算モードが自動のとき、再計算待ちのセルを先に再計算します。そのため、バインディングは読み取りの前に `recalc()` を呼びません。手動の計算モードでは、読み取りはキャッシュ値を返します。このため C ABI の読み取り関数は `FM_STATUS_GRAPH_*` のステータスを返すことがあります。

`struct_size` により、呼び出し側を壊さずにレコードを拡張できます。最初のレイアウトより小さいサイズは `FM_STATUS_INVALID_ARGUMENT` を返し、それより大きいサイズは、ライブラリが知っているフィールドまで読まれます。値型（矩形、値、色、スタイルのレコード、グラフのパーツ）は固定です。`FM_CHECK_VERSION()` は、プログラムをビルドしたヘッダーと読み込んだライブラリを比較します。ポインターを返す関数はすべて、寿命を `static`、`transient`、`owned (until <destroy function>)` のいずれかで文書化しています。JavaScript と Python のバインディングは `struct_size` を自分で設定します。

## 次に読むもの

- [アーキテクチャ](/ja/development/architecture) ─ バインディング層の位置
- [C++ コア](/ja/development/core) ─ バインディングが呼ぶ対象
- [実行環境一覧](/ja/api/surfaces) ─ 各バインディングが現在公開している範囲
