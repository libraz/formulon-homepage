---
outline: [2, 3]
description: Excel なしで動かせるか、対応する関数・ロケール・.xlsx の範囲、実行環境の選び方、データの扱い、MCP、ライセンスをまとめた FAQ です。
---

<script setup>
import { MCP_TOOL_COUNT } from '@/data/facts'
</script>

# FAQ

## エンジンと互換性

### Excel 本体は必要ですか？

実行時には不要です。Formulon は Excel、COM、Microsoft ランタイムを起動せず、ワークブックの読み込み、数式評価、再計算、保存を Formulon 内で行います。

Excel を使うのは、開発・検証時に *Oracle データ*（実 Excel が返した参照値）を取得するときです。Windows Excel ブリッジによるピボットテーブルと印刷ページ分割の検証もテスト用の仕組みであり、本番実行時の依存ではありません。

### 既定の Excel プロファイルは？

既定は `win-365-en_US` です。Windows 版 Excel 365 の米国英語ロケール相当を基準にします。Mac と Windows で 14 ロケール、計 28 種類のプロファイルを選べます。対応一覧と実測・推定の区別は[ロケールプロファイル](/ja/compatibility/locale-profiles)を参照してください。

### Excel 関数は何件使えますか？

Formulon は **{{ FUNCTION_COUNT }}** 件の Excel 関数名を認識します。そのうち **{{ FUNCTION_IMPLEMENTED }}** 件が実装済みで、この中には環境に依存する `CELL` / `INFO` の {{ FUNCTION_ENV_BOUND }} 件も含まれます。残る {{ FUNCTION_STUBS }} 件は、関数名と引数を認識して利用不可のエラーを返す外部サービススタブです。

外部サービススタブには `COPILOT`、`PY`、`IMAGE`、`RTD`、`STOCKHISTORY`、`WEBSERVICE`、`TRANSLATE`、`DETECTLANGUAGE`、CUBE 関数群があります。名前と引数の形は認識しますが、ローカルでは実行しません。詳しくは[数式カバレッジ](/ja/compatibility/formula-coverage)を参照してください。

### `COPILOT`、`PY`、`STOCKHISTORY`、`WEBSERVICE` は実行できますか？

できません。これらは Microsoft 365 のクラウドサービス、クラウド Python 実行環境、市場データサービス、HTTP 通信、OLAP 接続など、Formulon の外にある実行環境を必要とします。

Formulon はこれらの関数名を認識します。未知の関数名として構文解析で失敗するのではなく、Excel と同じ形で予測可能に失敗するようにするためです。外部サービスを内蔵したり、代替サービスへ接続したりする機能はありません。

### 独自の関数を追加できますか？

できます。プログラムから JavaScript、Python、C のいずれかでワークブックに [ホスト関数](/ja/tasks/host-functions) を登録すると、数式から名前で呼び出せます。応答は同期、非同期、ストリームのいずれでも返せます。ファイルに含まれるアドイン関数の呼び出し（`_xll.NAME(...)`）やリンク先ブックの関数の呼び出しにも応答します。組み込み関数と同じ名前は登録できないため、`WEBSERVICE` などのサービススタブを置き換えることはできません。

### 数式の結果は Excel と完全に一致しますか？

Formulon は `win-365-ja_JP` などのプロファイルごとに、実 Excel から取得した Oracle データと突合します。ただし、すべてのワークブックについて無条件に同一結果を保証するものではありません。ロケール依存、揮発性関数、外部サービス依存、ファイル構造、Excel 側の未文書挙動は差分要因になります。

<DiagramFlow
  :steps="[
    { label: 'Excel', note: '参照実装', tone: 'alt' },
    { label: 'Oracle データ', note: 'Excel の観測結果を取得', tone: 'alt' },
    { label: 'プロファイル', note: 'win-365-ja_JP などの名前付き設定' },
    { label: 'divergence.yaml', note: '許容した差異と理由を記録' },
    { label: 'Formulon の出力', note: 'Oracle データと照合' }
  ]"
  label="Excel プロファイルの構築と検証の流れ。Excel の挙動を Oracle データとして取得し、プロファイルごとに整理し、許容する差異は divergence.yaml に記録して、Formulon の出力を照合する"
  caption="Excel との差異は理由つきで記録され、原因不明の不一致として放置されません。"
/>

実 Excel を参照実装とし、その実測挙動を Oracle データとして取得します。それを `win-365-ja_JP` のような名前付きプロファイルにまとめ、参照実装との差分のうち許容するものは理由と最終確認済みの Excel ビルドとともに `divergence.yaml` に記録します。説明のつかない不一致として Formulon の出力に残すのではなく、明示的に管理する仕組みです。パイプライン全体は[Oracle テスト](/ja/compatibility/oracle-testing)を参照してください。

業務上重要なワークブックは、対象プロファイルと Formulon のバージョンを固定し、代表的な検証ファイルを持つ運用にしてください。

### Excel 全体をクローンしようとしているのですか？

いいえ。Formulon は画面を持たない（ヘッドレスな）計算・ワークブック処理エンジンです。Excel のデスクトップ UI、グラフ描画、VBA 実行環境、Power Query、外部データ更新、旧 `.xls` の処理は対象外です。

`.xlsx` / `.xlsb` を読み込み、ローカルで数式を計算し、対応するワークブック構造を保持して保存します。同じコアを WASM、Python、CLI、Native Node、MCP から利用できます。

### Excel、オフィスソフト、数式ライブラリ、クラウド表計算 API ではだめですか？

用途に応じて選んでください。VBA、Power Query、外部データ接続、最終的な見た目の確認が必要なら Excel が適しています。デスクトップのオフィスソフトは、ファイルの一括変換に向く場合があります。数式だけが必要で `.xlsx` の読み込み・保存がいらないなら、数式専用のライブラリで足ります。クラウド表計算 API は、データがすでにそのサービスにある場合に便利です。

Formulon が想定しているのは別の用途です。デスクトップアプリを自動操作したり、ワークブックをホスト型表計算サービスへ送ったりせず、ローカルで組み込める `.xlsx` 計算とワークブック変更が必要なアプリケーション向けです。

### Excel 互換はそもそも無理では？

Excel の全機能に対する互換性は保証していません。Formulon は対象の Excel 環境をプロファイルで指定し、実際の Excel の結果を Oracle データとして記録して、許容する差分を明示します。

揮発性関数、文書化されていない型変換、ロケール依存の書式、浮動小数点の丸め、外部サービスなどには差分が残る可能性があります。また、ファイル内のデータを保持できても、その機能を実行できるとは限りません。実際に使うワークブックで検証してください。

### どのロケールが実測で、どれが推定ですか？

数式 Oracle は対応する全 14 ロケールの Mac Excel 365 で取得し、いずれも CI の検証対象です。プライマリは `mac-365-ja_JP` です。`win-365-ja_JP` は Windows で実測しており、Windows COM ブリッジで取得するピボット・印刷のワークブック Oracle のプライマリでもあります。ほかの 13 種類の Windows プロファイルは、Mac での取得結果と既知のホスト差から推定しています。ロケールによって、区切り文字、真偽値とエラーの表記、日付の解析、テキスト書式、コードページ、関数名の表示、[文字列の比較](/ja/compatibility/text-collation)が変わります。

## ファイル形式とワークブック機能

### 読み書きできるファイル形式は？

WASM、Python、Native Node、CLI、MCP は `.xlsx` と `.xlsb` を読み込めます。入力形式はファイルの内容から判定します。出力形式はサーフェスごとに決まります。

- 出力形式を明示するには `WorkbookFormat` を `save(format)`（Python では `save(format=...)`）に渡します。バイト列として保存するときの既定は XLSX です。
- Python の `save(path)` と CLI の `recalc -o` は `.xlsx` / `.xlsb` の拡張子から形式を決め、それ以外の拡張子は形式を指定しない限り拒否します（Python は `format=`、CLI は `--format xlsx|xlsb`）。
- MCP の出力先は `.xlsx` または `.xlsb` に限られ、それぞれの拡張子に対応する形式を選びます。

`.xlsb`（MS-XLSB）の対応範囲は機能によって異なります。モデル化して書き出す要素、内容を解釈せず保持する要素、保存を保留または省略する要素があります。非対応数式は保存済みの計算結果に置き換わる場合があります。最新の詳細は[ファイル形式の比較表](/ja/compatibility/file-format-support)を参照してください。`wb.saveWithDiagnostics()` / `wb.save_with_diagnostics()` では `deferredFeatureCount` などのカウンターから、保存を保留または省略したデータを確認できます。

XLSB のピボットテーブルとそのキャッシュは、XLSX と同じくモデルに取り込みます。XLSB への保存では、エンジンがまだ XLSB に書き出さない機能を持つピボットテーブルを書き出さず、報告します。

外部参照は `[Book1.xlsx]Sheet1!A1` のようなブック名やパスを受け付け、XLSX・XLSB にリンク情報と一緒に保存できます。評価には取得済みの外部キャッシュ値を使い、リンク先のファイルは取得しません。

ふりがなは、各注釈が対応する元の文字範囲も保持します。

`.xlsm` / `.xltm` のようなマクロ付き OOXML パッケージは、`vbaProject.bin` をバイト列として保持するテストがあります。ただし、VBA は実行しません。旧 `.xls`（BIFF）は対象外です。

### VBA は実行しますか？

実行しません。VBA プロジェクトは往復保存で保持できますが、マクロは一切実行しません。マクロがセル値やワークブックの状態を書き換える前提のワークブックでは、Excel と結果が変わる可能性があります。

### Power Query、DAX、外部接続は使えますか？

使えません。Power Query、DAX、ライブ外部接続、Web / OData / OLAP からのデータ更新は Formulon の対象外です。外部データを更新したい場合は、上流でデータを更新し、更新後の `.xlsx` を Formulon に渡してください。

### ピボットテーブルは対応していますか？

ピボットキャッシュとピボットテーブルの構造保持、操作、レイアウト取得、キャッシュの参照元シート情報の取得、キャッシュ内の項目番号による絞り込みは、C API、Native Node、WASM、Python で使えます。XLSB のピボットテーブルも XLSX と同じく読み取りと編集ができます。詳しくは[ピボットテーブル](/ja/workbook/pivots)。

`cache.refresh()` で、同じワークブック内のワークシートの範囲、定義名、テーブルからピボットキャッシュを作り直せます。外部データ接続を再実行する機能はありません。その処理は Excel で行ってください。

### 印刷設定や改ページは保持できますか？

`.xlsx` のページ設定、余白、ヘッダー / フッター、印刷オプション、プリンター設定、改ページのメタデータは読み込み・保存で保持できます。WASM、Native Node、Python、C ABI では、専用の設定メソッドで印刷設定を変更し、取得できます。`ws.getPagination()`（Python では `ws.get_pagination()`）は、終端を含む印刷範囲と改ページを解決します。

Formulon は印刷プレビュー UI や PDF レンダラーではありません。最終的なページ描画は Excel や別のレンダリング層で確認してください。

### スプレッドシート UI はありますか？

Formulon 本体はヘッドレスエンジンです。セルグリッドの表示や操作 UI は本体の責務ではありません。

[`@libraz/formulon-cell`](/ja/cell/) は、React / Vue アダプターを備えたブラウザ向けの表計算 UI キットです。[埋め込み](/ja/cell/embedding)、[設定オプション](/ja/cell/options)、[モーダル](/ja/cell/modals)のガイドを参照してください。

### シートを作り直さずに言語を変えられますか？

はい。Cell は 7 言語の UI 辞書を備え、`instance.update({ locale })` でマウント済みの画面と Excel プロファイルを連動させます。[言語切り替えデモ](/ja/cell/language-switching)では、同じワークブックの保存数式と表示数式を確認できます。エンジンを直接使う場合は、[数式の言語 API](/ja/workbook/language)で各プロファイルの数式表記を変換できます。

### ユーザーがアップロードした任意の `.xlsx` を安全に処理できますか？

任意のスプレッドシートファイルを無害なものとして扱わないでください。Formulon は VBA、Power Query、外部接続、HTTP 経由の数式関数を実行しません。ただし、複雑な ZIP / XML のワークブックデータを解析し、使うインターフェースによってはファイルも読み書きします。

信頼できないアップロードを扱う場合は、プロセスとファイルシステムの権限を制限し、ファイルサイズと実行時間に上限を設けてください。ブラウザではワーカーを使うと、解析や再計算を画面の処理から分離できます。パッケージのバージョンを管理し、更新時も代表的なファイルで検証してください。

### チャート、図形、画像、書式は再計算されますか？

Formulon の計算エンジンは多くのワークブック構造を読み取り、書き込み、保持できますが、保持することは描画や意味の解釈とは異なります。エンジン自体はグラフや図形を描画せず、印刷品質の PDF も生成しません。また、`IMAGE` 関数による画像取得も行いません。ブラウザーでグラフを表示するスプレッドシート UI には [formulon-cell](/ja/cell/) を使えます。

見た目の最終確認には Excel または別のレンダリング層を使ってください。Formulon は計算とワークブック変更のためのものです。

## 実行環境とパッケージ

### なぜコアは C++17 なのですか？

C++17 を選んだのは、複数の環境に移植しやすくするためです。同じ計算ソースから、Emscripten / WASM、npm、PyPI、CLI、ネイティブ組み込み向けにビルドします。コアのビルドには C++17 対応のコンパイラが必要です。

実装では、C ABI、戻り値によるエラー処理、制御したインライン化、WASM のサイズ上限によって、バインディングと生成物を管理します。C++17、`Expected<T, Error>`、コアでの例外・RTTI の不使用、Google スタイルの書式設定を共通の規約にしています。

### なぜ Rust ではないのですか？

Rust はこの問題の一部には妥当な言語で、メモリ安全性の利点も確かです。Formulon は既存の C / C++ の基盤を前提に作られています。OOXML の解析、ZIP 処理、正規表現、数値変換、C ABI のパッケージング、Emscripten、ネイティブ組み込みがその例です。C++ を使うと、miniz、pugixml、PCRE2、double-conversion などのライブラリの周りに FFI 層を足さずに、その基盤を直接扱えます。

互換性の主なリスクも、メモリ安全性だけではありません。難しいのは Excel の挙動で、型変換の規則、エラー伝播、ロケール処理、日付、動的配列、OOXML の読み込み・保存、Oracle データのずれがあります。Rust は多くの実装リスクを減らせますが、表計算の仕様に取り組む作業はなくなりません。Formulon が土台にしているのは、C++17 の規約、C ABI の境界、フォーマッター、Oracle / CTest のゲートです。新しい表計算エンジンを C++ で書くことを勧めているわけではありません。

### どの実行環境を選べばよいですか？

アプリケーションを動かす環境で選びます。

| 用途 | 推奨パッケージ |
| --- | --- |
| ブラウザ上で計算したい | `@libraz/formulon`（WASM） |
| ネイティブアドオンを使わず Node.js で計算したい | `@libraz/formulon`（WASM） |
| ソースからビルドして Node.js でネイティブ実行したい | `@libraz/formulon-native`（`packages/npm-native` からビルド） |
| Python バッチやノートブックで使いたい | `formulon`（PyPI） |
| CI やシェルから使いたい | GitHub Releases の CLI |
| AI エージェントにワークブック操作を渡したい | `@libraz/formulon-mcp` |

詳しくは[実行入口を選ぶ](/ja/start/choose-runtime)を参照してください。

### Python wheel に Cython / NumPy / pybind11 は必要ですか？

不要です。`formulon` の wheel は `py3-none-any` で、`formulon_capi.wasm` と純 Python ラッパーを同梱します。実行時依存は `wasmtime` です。Python 3.10 以上が対象です。

### Native Node は WASM と同じ機能を全部使えますか？

はい。ソースツリーの `packages/npm-native` は、WASM と同じ `Workbook` と `Sheet` のメソッドを、同じ引数・戻り値・`FormulonError` の失敗で提供します。`createDefault` / `createEmpty` / `createForProfile` / `load` の 4 つの静的ファクトリー、テーブルの作成、AutoFilter XML、セルスタイルなども含みます。型宣言は WASM パッケージのものから生成されるので、共通のレコードやメソッドに差はありません。

どちらのパッケージにも `getMemoryUsage()` があります。セル、共有文字列、保持する未解析データ、ワークブックのメタデータを含むメモリ使用量の推定値を返し、Native Node では呼び出すと V8 への外部メモリ使用量の報告も更新されます。どちらのパッケージも、ワークブックは `dispose()`（または `using` 宣言）で解放します。Native Node では、解放し忘れた場合にガベージコレクションが処理します。同じワークブックのメソッドが実行中（たとえばコールバックの中）に `dispose()` を呼ぶと `StatusCode.GraphRecalcReentrant` の `FormulonError` を送出し、ハンドルはそのまま残ります。

ソースツリー内のパッケージをビルドし、実行環境に合う `.node` バイナリを配置できるなら Native Node を選べます。ネイティブスレッドの利用や、`Workbook.load` / `save` でのメモリコピー削減を重視する用途向けです。ブラウザやネイティブアドオンを配置できない Node.js 環境では WASM を使います。

### WASM と Native Node では不正な JavaScript 引数をどう報告しますか？

どちらのパッケージも、エンジン呼び出しの前にすべての位置引数を検査します。

- 必須引数の欠落、プリミティブ型またはネストしたフィールドの型の誤り、関数でないコールバック、オブジェクトが宣言された位置へのプリミティブまたは `null` は `TypeError` になります。
- 有限でない値・小数・範囲外の整数は `RangeError` になります。
- 負の位置は `IndexOutOfRange`、負の座標や数量は `InvalidArgument` です。
- 欠落した必須引数を既定値で補うことはありません。ネストしたレコードも検査し、ワークブックを変更する前に失敗します。
- 形式は正しくてもエンジンが拒否する引数は `FormulonError` を送出し、たとえば `StatusCode.InvalidArgument`（2）になります。
- 64 bit のカーソルやオフセットは `Number.MAX_SAFE_INTEGER` 以下に制限され、省略または null のオプション項目は宣言された既定値を使います。

- `Workbook.load` は `Uint8Array`、そのほかの型付き配列、`ArrayBufferView`、`ArrayBuffer` を受け取ります。画像 API には `Uint8Array` が必要です。Node の `Buffer` は `Uint8Array` なので使えますが、文字列と `Blob` は使えません（`Blob` は `await blob.arrayBuffer()` で読み取ります）。
- 文字列の引数と項目は、ネストしたものも含めて JavaScript の文字列だけを受け取ります。バッファーや型付き配列は `TypeError` です。
- これらのバインディング入力エラーは、`FormulonError` や Excel のセルエラー値とは別のものです。詳しくは[エラーモデル](/ja/compatibility/errors)を参照してください。

### オフラインで動きますか？

ローカル計算はオフラインで動きます。WASM、Python、Native Node、CLI は、渡された数式やワークブックのバイト列をローカルで処理します。

外部サービス関数（`WEBSERVICE`、`STOCKHISTORY`、`TRANSLATE`、`COPILOT` など）は、オフラインでもオンラインでも Formulon では実行しません。

### ワークブックデータはどこかに送信されますか？

コアエンジンはワークブックのバイト列をローカルで処理します。WASM、Python、Native Node、CLI の計算に Formulon 側のホストサービスは不要です。

ただし、ホストアプリケーションをそのように作れば、ファイルを外部に送ることはできます。MCP の運用も、エージェントに与えるクライアント権限とファイルシステム権限に依存します。

### ブラウザでは COOP / COEP ヘッダーが必要ですか？

必要なのは pthread 版の WASM だけです。既定の `@libraz/formulon` は共有メモリを使わず、ブラウザのクロスオリジン分離を必要としません。`@libraz/formulon/threads` は `SharedArrayBuffer` が必要で、ない環境では初期化関数が失敗します。ヘッダーと、分離が必要なものの一覧は[クロスオリジン分離](/ja/runtimes/wasm#cross-origin-isolation)にまとめています。UI キットの設定は[formulon-cell のバンドラ設定](/ja/cell/bundler)を参照し、エンジン初期化の失敗は `onError` または `try` / `catch` で処理してください。

### `node:module` や `node:worker_threads` に関する Vite の警告は問題ですか？

ブラウザ向けのバンドラーでは、`node:module` や `node:worker_threads` をブラウザ用の出力から除外したという警告が出ることがあります。`@libraz/formulon` の WASM ファクトリーには Node.js 用の分岐があり、threads 版には `node:worker_threads` の分岐も含まれるためです。ブラウザでは使わない分岐なので、多くの場合は動作に影響しません。

ビルドが失敗する場合は、ワーカーを ES モジュール形式にし、ビルドターゲットを `es2022` 以上にしてください。詳しくは[トラブルシュート](/ja/start/troubleshooting)を参照してください。

## 使いどころ

### どんな用途に向いていますか？

Excel ワークブックをアプリや業務フローの一部として扱う用途に向いています。たとえば、ブラウザ上の見積もり・料金計算、サーバー側の帳票計算、CI での計算差分検査、Python バッチ、AI エージェントによるワークブック編集です。

反対に、Excel そのものを置き換えるデスクトップ UI、VBA 実行環境、Power Query / DAX 実行基盤、外部データ接続の更新基盤として使うものではありません。用途別の詳しい紹介は[利用例](/ja/scenarios/)を参照してください。

### 速いですか？

表計算の速度を 1 つのベンチマーク値で言い表すことはできません。処理時間は、ワークブックの構造、数式の種類、動的配列、共有数式、ファイルサイズに加えて、読み込み・再計算・保存のどこを測るか、呼び出し元の言語の処理時間を含めるかにも左右されます。

実際に言えるのは構成面の話です。各ランタイムは 1 つのネイティブ C++ コアを共有し、WASM、Python、CLI、Native Node はそのコアを包むパッケージ形態です。応答時間や運用コストを見積もるには、実際に扱う代表的なワークブックで測定してください。メモリにも上限があります。WASM の実行環境は 32 ビットのアドレス空間で、Python のプロセスはメモリを返却しないエンジンインスタンスを 1 つ共有します。[メモリの上限](/ja/runtimes/wasm#memory-limits)と[スレッドとメモリ](/ja/runtimes/python#threads-and-memory)を参照してください。

### 本番投入できますか？

1.0 より前の開発段階です。数式エンジンは広い範囲を扱えますが、API とパッケージ構成は今後変わる可能性があります。業務上重要な用途では、Formulon のバージョンと対象プロファイルを固定し、代表的なワークブックで継続的に検証してください。

本番で使いやすい領域は、入力ワークブックの形式と数式範囲を管理できるサーバー処理、CI、社内ツール、組み込み計算です。任意の Excel ファイルを完全互換で処理する汎用 Excel 代替としては扱わないでください。

### 実際の組み込みで壊れやすいのはどこですか？

よくある失敗は単純な四則演算ではありません。未対応の外部データ更新、マクロへの暗黙依存、ロケール依存のパース、揮発性関数、隠れたワークブック状態、未対応のファイル構造、保持された表示オブジェクトがレンダリングまたは再計算されたという思い込みです。

まず代表的なワークブックを少数用意し、数式をダンプし、対象 Excel プロファイルと出力を比較し、そのファイルを CI に入れてください。

### 値を読む前に `recalc()` を呼ぶ必要はありますか？

ありません。既定の `CalcMode.Auto` では、`getValue`、`getValues`、`getDisplayText`（Python は `get_value`、`get_values`、`get_display_text`）と `save()` が、編集で再計算待ちになったセルを先に計算してから答えます。そのため、書き込みの後に読めば新しい値が見えます。

`recalc()` は「再計算待ちのセルを今すぐ計算する」ための呼び出しとして残ります。再計算の失敗を決まった位置で表面化させたいとき、`recalcParallel` を実行するとき、`CalcMode.Manual` に切り替えて編集をまとめるときに使います。

`CalcMode.Manual` では読み取りがキャッシュ値を返し、キャッシュがなければ `null`（Python は `None`）です。編集が再計算を待っているかどうかは `wb.hasDirtyCells()`（Python は `has_dirty_cells()`）で確認できます。[再計算](/ja/workbook/recalculation)を参照してください。

### ファイルに保存されている値を、再計算せずに読むには？

ファイルを読み込むと数式は再計算待ちの扱いになり、最初の読み取りか `save()` で再計算されます。ファイルが持つキャッシュ値を読むには、読み込んだ直後に `wb.setCalcMode(CalcMode.Manual)`（Python は `set_calc_mode(CalcMode.MANUAL)`）を呼びます。そのまま保存したいときは `wb.setCalcOnSave(false)` も加えます。`NOW` や `RAND` のような揮発性関数は、変更があったときか `recalc()` のときに再計算され、読み取りのたびには再計算されません。

### 読み取りが `Value` ではなく数値を返すのはなぜですか？

読み取りはネイティブ値を返します。`null`、数値、真偽値、文字列、`#DIV/0!` のような Excel エラーを表す `ExcelError`、または 2 次元配列です（Python は `None`、`float`、`bool`、`str`、`ExcelError`、行のリスト）。Excel の数値はすべて double なので、Python の数値は `float` になります。

空セルと空文字列の区別のように Excel の型が必要なときは、タグ付きの読み取りを使います。`getTypedValue`、`getTypedValues`、`evaluateTypedFormula`（Python は `get_typed_value` など同じ系列）です。`toNative(value)` は、すでに手元にある `Value` を変換します。

### 信頼できないテキストをセルに入れるには？

必ずテキストとして保存する `ws.setText(cell, text)`（Python は `ws.set_text(cell, text)`）を使います。

`setValue`、`setValues`、`ws[...] = ...` に `=` で始まる文字列を渡すと、`setFormula` と同じ経路で数式として入力されます。フォームの入力欄や CSV から取った値が `=` で始まると、数式になりうるということです。構文として解釈できない数式は `FormulonError`（Python は `FormulaSyntaxError`）を送出し、位置は `parseError` に入ります。先頭が `+`、`-`、`@` の文字列と、全角の `＝` で始まる文字列は数式になりません。

### Microsoft Excel と法的に結びついていますか？

実行時に Microsoft のランタイム、サービス、SDK、製品ライセンスは必要ありません。Excel は開発時に Oracle データを取得するための参照実装として使います。

Excel は Microsoft の製品および商標です。Formulon は独立した Apache-2.0 プロジェクトであり、Microsoft Excel そのものでも、Microsoft が支援する実装でもありません。

## AI / MCP

### `formulon-mcp` とは？

`@libraz/formulon-mcp` は、Formulon のワークブック操作 API を stdio MCP サーバーとして公開するパッケージです。AI エージェントが `.xlsx` または `.xlsb` を開き、構造を調べ、セルやシートを編集し、文書を組み立てて装飾し、印刷設定を扱い、再計算して保存するための {{ MCP_TOOL_COUNT }} 個のツールを提供します。[画像操作](/ja/mcp/drawings#images)では画像を取得・挿入・削除でき、プレビューは対応する画像を描画して描画オブジェクトとページのメタデータを返します。Node.js 22 以上が必要です。

```sh
npx -y @libraz/formulon-mcp
```

詳しくは [MCP](/ja/mcp/) を参照してください。

### エージェントから任意コードを実行できますか？

ツールからシェルや汎用のコード評価器を呼び出す機能はありません。MCP サーバーは入力を検証し、開いているワークブックを `sessionId` で識別します。低レベルの `formulon_workbook_call` が呼び出すのも、インストールされたエンジンがワークブック、そのハンドル、モジュールに宣言しているメソッドだけです。保存、破棄、生のバイト列、コールバックは受け付けません（[呼び出せるメソッド](/ja/mcp/advanced#what-is-allowlisted)）。セッション ID はワークブックの識別子であり、アクセス権限を制限する仕組みではありません。

ただし、MCP はファイルを読み書きするツールです。運用時は、MCP クライアント側の権限、作業ディレクトリ、扱うファイルの範囲を制御してください。

## ライセンス

### ライセンスは？

`formulon`、`formulon-cell`、`formulon-mcp` は Apache-2.0 です。ライセンス条文の範囲で使用、改変、再配布できます。
