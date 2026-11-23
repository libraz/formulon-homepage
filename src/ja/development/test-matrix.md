---
description: '変更内容に応じて Formulon のどのテストを実行するかを整理します。コアテスト、Excel オラクル検証、パッケージのスモークテスト、パリティ、ファジングです。'
---

# テストマトリクス

テストの対象範囲は `make test` 1 つに収まりません。Formulon は 1 つのソースツリーから複数パッケージを出荷するため、コア、Oracle、パッケージング、実行環境間の一致を別々に検証します。

::: info 用語: CTest のラベル
CTest はテストにテキストのラベル（`SLOW` / `BENCH` / `TSAN` / `PARITY` / `VARIANT`）を付けます。ラベルのないテストが高速な層です。ターゲットはラベルで対象を含めたり除外したりできるので、コミット前は遅いテストや診断用テストを省き、CI ではそれらも実行できます。
:::

<DiagramLayers
  label="テストターゲットは 4 グループです。コアテスト、Excel のゴールデンと比べる Oracle テスト、バインディングごとのパッケージングテスト、実行環境間の一致テストがあります。"
  caption="一致テストが比べるのは Formulon の各実行環境どうしで、Excel と比べるのは Oracle テストだけです。"
  :layers="[
  { title: 'コア', nodes: [{ label: 'make test', note: 'SLOW / BENCH / TSAN を除外' }, { label: 'make test-all', note: '有効なテストをすべて実行' }] },
  { title: 'Oracle', nodes: [{ label: 'make oracle-verify', note: 'ゴールデンとの比較', tone: 'alt' }, { label: 'VARIANT テスト', note: 'FORMULON_ORACLE_VARIANTS=ON', tone: 'alt' }] },
  { title: 'パッケージング', nodes: [{ label: 'WASM', note: 'wasm / test-wasm / npm-test' }, { label: 'Python', note: 'python-test' }, { label: 'Native Node', note: 'node-test' }, { label: 'CLI', note: 'tests/cli の CTest' }] },
  { title: '実行環境間の一致', nodes: [{ label: 'make parity-test', note: 'CLI・WASM・Python を比較' }] }
]" />

## コアテスト

```sh
make build
make test
make test-slow
make test-all
```

`make test` は `SLOW`・`BENCH`・`TSAN` ラベルを除外します。`make test-slow` は `SLOW` を含め、`BENCH`・`TSAN` は除外します。`make test-all` は現在のビルド設定で有効なテストをすべて実行します。コミット前に `make test`、コアを変更する PR の前に `make test-all` を実行します。

## Oracle テスト

```sh
make oracle-verify
```

Oracle 検証は Excel 由来のゴールデンデータと Formulon 出力を比較します。Excel を起動しないので CI でも安全です。

バリアント Oracle テストは明示的に有効化します。

```sh
cmake -B build-variants -DCMAKE_BUILD_TYPE=Debug -DFORMULON_ORACLE_VARIANTS=ON
cmake --build build-variants --target formulon_oracle_variant_tests formulon_workbook_oracle_variant_tests --parallel
ctest --test-dir build-variants -L VARIANT --output-on-failure
```

検証済みの取得元情報があるバリアントだけが対象です。オプションを有効にしても、取得済みデータがすべて自動的にテスト対象になるわけではありません。プロファイル固有差分の調査や、対応するプロファイルを追加する前に使います。

現在のプロファイルカタログは 14 ロケール、28 個の ID です。数式 Oracle のゲートは Mac 14 プロファイルを対象とし、Windows のワークブックターゲットは実測済みの `win-365-ja_JP` です。残り 13 個の Windows プロファイルは、Mac での実測値と Windows ホストの規則から推定しています。Windows の Excel 取得がなくても、ロケール切り替え、数式変換、ロケール情報の取得はコアとバインディングのテストで検証します。

## パッケージングのスモークテスト

| 実行環境 | コマンド |
| --- | --- |
| WASM | `make wasm`、`make test-wasm`、`make npm-test` |
| Python | `make python-test` |
| Native Node | `make node-test` |
| CLI | `tests/cli` 配下の CTest ターゲット |

各バインディングの `load → mutate → recalc → save` ループがコア変更後も成立することを確認します。ホスト側の値変換とリソースの寿命も検証します。

## 実行環境間の一致

```sh
make parity-test
```

一致を検証するツールは、ローカルで利用できる CLI・npm WASM・Python の実行環境を比較します。利用できない実行環境はスキップします。比較には 2 つ以上の実行環境が必要で、足りない場合は終了コード 77 を返すため、`make` は正常終了しません。結果の不一致、評価エラー、検証用データの期待値との不一致で失敗します。Native Node、pthread 版 npm 入口、MCP、セル UI は別途検証します。

::: tip パリティと Oracle の違い
パリティは利用可能な実行環境同士の一致を確認します。Oracle はコアと Excel の一致を確認します。リリース前には両方の結果が必要です。
:::

## ドキュメントのスニペット {#documentation-snippets}

```sh
make docs-snippets FORMULON_DOCS_DIR=../formulon-homepage/src
```

サイトのページで `run` が付いたフェンスは、完結したスクリプトです。npm（WASM）、Native Node、Python のスニペットランナーが、`input.xlsx` を含むフィクスチャーディレクトリの作業用コピーでそれぞれを実行し、標準出力をフェンス内に書かれた期待値と比較します。期待値は、`console.log` や `print` の行末の `// value`（Python は `# value`）と、末尾に並ぶコメント行です。

`run:node-server` のフェンスは `PORT` で HTTP サーバーを起動し、ランナーが `input.xlsx` を POST して応答の本文を確認します。`no-run` のフェンスは型の検査だけを行い、ブラウザー専用の DOM コードとバンドラーの設定に使います。

`@libraz/formulon-native` を import する JavaScript のフェンスは native ランナーで、それ以外の JavaScript は WASM ランナーで、`python` のフェンスは Python ランナーで実行されます。

ホームページの `yarn check:docs` は、フェンスの周辺の構造を検査します。`start/` と `scenarios/` の実行可能なフェンスにはマーカーがちょうど 1 つ付いていること、英語と日本語のページでマーカーが同じ順序で並ぶこと、ドキュメントのバージョンがリテラルではなく `{{ DOCS_VERSION }}` で書かれていること、description の長さが範囲内で重複がないこと、ビルド済みサイトのすべての内部リンクとアンカーが解決することを確認します。

## 診断

| コマンド | 目的 |
| --- | --- |
| `ctest -R RegistryCatalog.CoverageReport -V --output-on-failure`（`make build` の後、build ディレクトリで実行） | 正規カタログに対する実行時の関数登録状態 |
| `make function-status` | カテゴリごとの認識数、実装数、スタブ数、環境依存の数。ビルドせずにカタログファイルから読む |
| `make behavior-status` | 細かな挙動のカタログの状態 |
| `make coverage` | ローカルカバレッジ診断 |
| `make mutation` | ローカルミューテーションテスト診断 |

`RegistryCatalog.CoverageReport` は診断専用の gtest ケースです。常に成功し、カバレッジ比率を標準出力に出すだけなので、`ctest -V` を付けたときにしか表示されません。合否の判定ではなく、現在の数値を読むために使ってください。

## 追加の診断

| ターゲット | 目的 |
| --- | --- |
| `make bench` | `BENCH` ラベルのベンチマーク検査を実行します。`build/` をリリース構成に変更します |
| `make fuzz` / `make fuzz-long` | パーサ、評価器、ファイル形式、印刷設定のファジングハーネスを実行します |
| `bash tools/ci/run_tsan.sh` | CI で使う ThreadSanitizer テストを実行します |

ファジングハーネスは `-DFM_BUILD_FUZZ=ON` で構成したビルドにだけ存在し、そこでは `SLOW` ラベルが付きます。既定のビルドにも CI にも含まれません。

libFuzzer ランタイムを同梱した Clang が必要で、Apple のツールチェーンには含まれないため、macOS では別途 LLVM を用意します。macOS では AddressSanitizer も既定で無効です。最近の動的リンカーと組み合わせると、ASan 自身のシャドウメモリ初期化でデッドロックするためです。そのため macOS でのファジングで検出できるのはクラッシュ、タイムアウト、未定義動作までで、ヒープ破壊は検出できません。

## 次に読むもの

- [ソースからビルド](/ja/development/build-from-source) ─ テスト対象のビルド方法
- [Oracle データの提供](/ja/development/oracle-contribution) ─ `oracle-verify` が消費するデータ
- [リリースチェックリスト](/ja/development/release-checklist) ─ リリース時に各テストを実行する時期
