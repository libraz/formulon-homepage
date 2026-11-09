---
description: 'SharedArrayBuffer のエラー、Vite の node: 警告、ワークブックの読み込み失敗、Python の WASM エラー、Excel との結果の違いへの対処です。'
---

# トラブルシュート

よくある組み込み時の失敗を扱います。

<DiagramLayers
  :layers="[
    {
      title: 'ブラウザとバンドラ',
      nodes: [
        { label: 'SharedArrayBuffer が使えない', note: '/threads 用にページをオリジン間分離する' },
        { label: 'バンドラが node:* を警告する', note: 'node: を external にし optimizeDeps を除外' }
      ]
    },
    {
      title: 'ワークブックの結果',
      nodes: [
        { label: 'Workbook.load が例外を送出する', note: 'FormulonError の code と message を確認' },
        { label: 'セルに #DIV/0! や #VALUE! が出る', note: 'Excel エラーは値。種類を確認する' }
      ]
    },
    {
      title: 'Python と CLI',
      nodes: [
        { label: 'Python から WASM が見つからない', note: 'wheel を入れるか make python-package' },
        { label: 'CLI の結果が Excel と違う', note: 'プロファイル、揮発性関数、スタブを確認' }
      ]
    }
  ]"
  label="トラブルシューティング早見表。ブラウザとバンドラ、ワークブックの結果、Python と CLI の症状ごとに、最初に試す対処を示す"
  caption="セルに #DIV/0! が出ていても、それは結果であってホストの失敗ではありません。ホストの失敗は例外か 0 以外の終了コードで表れます。"
/>

## SharedArrayBuffer が使えない

既定の `@libraz/formulon` 入口は単一スレッドで、`SharedArrayBuffer` を必要としません。このエラーは、アプリケーションが `@libraz/formulon/threads` や別の pthread 統合を明示的に読み込んだ場合に発生します。そのページはオリジン間分離して配信してください。ヘッダーは [オリジン間分離](/ja/runtimes/wasm#cross-origin-isolation) にあります。

::: tip 本番ホストで確認する
ローカル開発サーバーではなく、実際の CDN / アプリケーションサーバーでヘッダーを確認してください。
:::

## Vite が `node:` のインポートを警告する

WASM パッケージには Node 実行環境向けの分岐が含まれ、threads 入口には `node:worker_threads` の分岐も含まれます。ブラウザ向けバンドラでは `node:module` や `node:worker_threads` の警告が出る場合があります。Vite では、`@libraz/formulon` を `optimizeDeps.exclude` に追加し、`build.rollupOptions.external: [/^node:/]` で `node:` の読み込みを外部として指定します。Vite、webpack、esbuild の設定全体は [バンドラーの要件](/ja/runtimes/wasm#bundler-requirements) にあります。

## ワークブックの読み込みが例外を送出する

`Workbook.load(bytes)` は、不正な入力に対して `FormulonError` を送出します。空の入力は `StatusCode.InvalidArgument`、ZIP アーカイブではないファイルは `StatusCode.IoZipCorrupt` で失敗し、メッセージは ZIP の読み込み処理から返ります。`context` には `key=value` 形式の構造化された詳細が入ります。

```js run
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
try {
  formulon.Workbook.load(new Uint8Array([1, 2, 3]))
} catch (e) {
  if (!(e instanceof formulon.FormulonError)) throw e
  console.log(e.code === formulon.StatusCode.IoZipCorrupt) // true
}
```

Python の `Workbook.load(data)` も同じように `FormulonError` を送出し（空の入力は `InvalidArgumentError`）、パスやバイナリストリームも受け取ります。

```python run
import formulon

try:
    formulon.Workbook.load(b"\x01\x02\x03")
except formulon.FormulonError as e:
    print(e.code.name)  # IO_ZIP_CORRUPT
```

## 数式が Excel エラーを返す

Excel エラーは値です。`#DIV/0!`、`#VALUE!`、`#NAME?` はホスト API の失敗ではありません。読み取ると `ExcelError` が返ります（`instanceof` で確認するか、`getTypedValue` で `ValueKind.Error` を調べます）。`String(value)`（Python は `str(value)`）が `#DIV/0!` などの文字列で、`ErrorDisplayName[code]`（Python は `error_code.display_name`）を使うと、ワークブックなしでコードだけを文字列に変換できます。

構文として読めない数式のテキストは、`#NAME?` ではなくホスト側の失敗です。`setFormula()` と、`=` で始まる文字列を渡した `setValue()` は、`FormulonError`（Python は `FormulaSyntaxError`）を送出します。`code` は 1000 から 1014 のパーサーステータスで、既存の数式とキャッシュ値は変わらず、位置は `parseError`（`start`、`end`、`line`、`column`）に入ります。`#NAME?` は、構文は正しいが未知の名前を参照している数式のためのものです。CLI も同じ規則です。`formulon eval '=SUM('` は終了コード `65` で終わり、標準エラー出力に `formulon: eval: <message> at <line>:<column>` を出力します。`formulon eval '=1/0'` は `#DIV/0!` を出力して終了コード `0` を返します。数式がないなど使い方の誤りは `64` です。

XLSX / XLSB に保存済みの不正な数式は読み込めますが、読み取ったセルの値は `#NAME?` になります。ファイルを往復できることと、互換性検査で不正な数式を検出できることを両立できます。

## 読み取りが `null` や古い値を返す

既定の `Auto` モードでは、読み取りの前に再計算待ちのセルが計算されるので、数式セルが古い値のままになることはありません。`CalcMode.Manual` ではキャッシュ値が返ります。最後の計算のあとに書いた数式では `null` が、前提セルが変わったセルでは古い結果が返ります。`recalc()` を呼ぶか、`setCalcMode(CalcMode.Auto)` で戻してください。3 つの動作は [ワークブックを再計算する](/ja/start/recalculate#when-a-calculation-happens) にまとめています。

## 入力規則が空セルを拒否する

`allowBlank` の既定値は、Excel のダイアログと同じく WASM、Native Node、Python のいずれでも `true` です。空セルを拒否する入力規則は、ここで、または読み込んだファイルの中で `allowBlank: false`（Python は `allow_blank=False`）と書かれています。空セルを許可する場合は `allowBlank: true`（Python は `allow_blank=True`）を指定してください。

## Python が WASM 実行環境を読み込めない

公開 wheel をインストールして pip に互換性のある `wasmtime` wheel を解決させるか、リポジトリのルートで配置処理を実行します。

```sh
make python-package
```

Python 3.10 以降が必要です。ソースツリーから読み込む場合は、C ABI の WASM モジュールが `packages/python/formulon/_wasm/formulon_capi.wasm` に配置されている必要があります。別の場所でビルドしたモジュールを使うには、`FORMULON_WASM_PATH` にそのパスを設定します。同梱の配置場所が優先されます。

プロセスは WASM インスタンスを 1 つ動かします。呼び出しは直列化され、インスタンスが拡張したメモリは返却されず、アドレス空間は 32 ビットです。トラップが起きると、開いているすべてのワークブックが使えなくなるので、新しいプロセスを始めてください。並列処理では、`multiprocessing` のワーカーごとに自分のワークブックを持たせます。

## CLI の結果が Excel と違う

まず次を確認してください。

- `PY` や CUBE 接続関数のように、外部サービスのスタブとして登録されているため意図的に Excel エラーを返す関数か。
- 選択したプロファイル（既定は `win-365-en_US`）と異なるロケールの挙動に依存していないか。
- CLI またはホストが意図した完全なプロファイル ID を適用しているか（ロケール変換は数値ロケールコードではなくプロファイル ID を使います）。
- 揮発性関数が絡んでいないか。
- 比べている値が、ファイルに保存されていた値か、再計算した値か。`dump` は `--view values` を付けない限り保存されている値を表示し、`recalc` は常に再計算します。
- 保持はされるが評価対象ではないワークブック構造に依存していないか。

最小の数式ケースを作り、[数式カバレッジ](/ja/compatibility/formula-coverage) と [Oracle テスト](/ja/compatibility/oracle-testing) を確認してください。
