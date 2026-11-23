---
description: 'Formulon が認識する Excel 関数名のうち、ローカルで実行できるものと、COPILOT や WEBSERVICE などの外部サービス向けスタブになるものを確認できます。'
---

# 数式カバレッジ

このページは、Formulon が認識する Excel 関数名の一覧と、各関数をローカルで評価できるかどうかを説明します。内部的には、実行時レジストリの `RegistryCatalog.CoverageReport` と、`tools/catalog/function_status.tsv` の対応状況注記に基づきます。

<CellFeatureDemo feature="lookup-functions" />

::: warning 認識対象は「ローカルで実行できる関数」と同じではありません
{{ FUNCTION_COUNT }} という数は、Formulon が名前を認識する Excel 関数の数です。この中には `COPILOT`、`PY`、`IMAGE`、`RTD`、`STOCKHISTORY`、`WEBSERVICE`、翻訳関数、CUBE 接続関数のように、Excel 側では外部サービスやホスト固有の状態へ処理を委ねる関数も含まれます。これらは意図的に名前を認識しますが、ローカル実装済みではありません。
:::

## 概要

Formulon は **{{ FUNCTION_COUNT }}** 件の Excel 関数名を認識します。**{{ FUNCTION_IMPLEMENTED }} 件の実装（環境依存の {{ FUNCTION_ENV_BOUND }} 件、`CELL` と `INFO` を含む）と、{{ FUNCTION_STUBS }} 件の未提供スタブ**に分かれます。

| 状態 | 件数 | 意味 |
| --- | ---: | --- |
| 実装済み | {{ FUNCTION_IMPLEMENTED }} | ローカルで評価する。{{ FUNCTION_ENV_BOUND }} 件（`CELL`、`INFO`）の結果はワークブック / ホスト状態に依存する |
| 外部サービススタブ | {{ FUNCTION_STUBS }} | 名前と引数数は認識するが、必要な外部サービスが Formulon の外にあるため、決定的な Excel エラーを返す |
| **認識対象の合計** | **{{ FUNCTION_COUNT }}** | |

<DiagramLayers
  label="認識する {{ FUNCTION_COUNT }} 件の関数名のうち、{{ FUNCTION_IMPLEMENTED }} 件はローカルで実装済みで、{{ FUNCTION_STUBS }} 件は外部サービスが必要なスタブとして決まった Excel エラーを返します。"
  caption="関数名を認識していても、ローカルで実行できるとは限りません。{{ FUNCTION_STUBS }} 件は外部サービスを必要とします。"
  :layers="[
  { title: '認識する {{ FUNCTION_COUNT }} 件の関数名', nodes: [
    { label: '{{ FUNCTION_IMPLEMENTED }} 件が実装済み', note: 'CELL・INFO を含む（ホスト状態に依存）' },
    { label: '{{ FUNCTION_STUBS }} 件が利用不可のスタブ', note: 'Excel のエラー値を決まった形で返す', tone: 'alt' }
  ] }
]" />

Formulon は認識する関数のほとんどをローカルで評価しますが、Microsoft 365 のクラウドサービス、クラウド Python 実行環境、HTTP クライアント、OLAP キューブ接続、RTD COM プロバイダー、Copilot を内蔵しているわけではありません。

下のパネルは、同じレジストリを実行時に読み出します。一覧は `formulon.listFunctionNames()`、正規名・引数の数・対応状況は `formulon.getFunctionMetadata(name)` から取得し、件数もこのページではなくエンジンから数えています。「試す」欄では呼び出しをその場で評価できるので、名前は認識するがローカル実装ではない関数が何を返すかを確かめられます。関数メタデータはロケールに依存せず、シグネチャや説明文のような人間向けテキストを持ちません。ホスト側で独自のローカライズ済みヘルプを重ねられます。

<FunctionLookupDemo />

## カテゴリ別の認識対象

| カテゴリ | 認識対象 | 注記 |
| --- | ---: | --- |
| 数学 / 三角 | 82 | ローカル実装 |
| 統計 | 149 | ローカル実装 |
| 論理 | 20 | ローカル実装 |
| テキスト | 54 | ローカル実装 |
| 日付 / 時刻 | 25 | ローカル実装 |
| 検索 / 参照 | 39 | 動的配列対応の検索挙動を含むローカル実装。`IMAGE` と `RTD` は外部サービススタブ |
| 財務 | 56 | `STOCKHISTORY` は外部サービススタブ |
| エンジニアリング | 54 | ローカル実装 |
| 情報 | 19 | 環境依存の `CELL` と `INFO` を含む。このカテゴリに外部サービススタブはない |
| データベース | 12 | ローカル実装 |
| Web | 4 | `ENCODEURL` と `FILTERXML` は実装済み。`WEBSERVICE` と `PY` は外部サービススタブ |
| キューブ | 7 | 外部サービススタブとして名前を認識する。ライブ OLAP 接続は Formulon の対象外 |
| 2024 / 2025 追加関数 | 6 | `COPILOT`、`TRANSLATE`、`DETECTLANGUAGE` などの外部サービススタブを含む |

## 関数名とローカライズされた数式テキスト

レジストリは正規の英語名を使います。`getFunctionMetadata(name)` はすべてのプロファイルで同じですが、`localizeFunctionName(name, profileId)` と `localizeFormula(formula, profileId)` は選択した Excel プロファイルで利用者が見る表記を返します。JavaScript ではこれらは `Workbook` のメソッドで、Python ではモジュール関数 `formulon.get_function_metadata`、`formulon.localize_function_name`、`formulon.localize_formula` として提供されます。逆変換メソッド（`canonicalizeFunctionName`、`canonicalizeFormula`）は正規名と不変の保存用数式テキストを返します。この分離により、エディターの表示言語を切り替えてもワークブックの保存形式を変えずに済みます。変換の境界は [ワークブックの言語](/ja/workbook/language)、対話型エディターの流れは [セルの言語切り替え](/ja/cell/language-switching) を参照してください。

`getFunctionMetadata` にロケール引数を渡さないでください。ローカライズはプロファイルを明示する操作です。現在のプロファイル一覧は [ロケールプロファイル](/ja/compatibility/locale-profiles) にあります。

`FILTERXML` は Windows プロファイルではローカルで評価しますが、Mac 版 Excel には存在しないため、`mac-*` では `#NAME?` になります。`WEBSERVICE` も Mac では名前が認識されません。関数カタログに名前があることと、選択したホストで使えることは別です。

## 外部サービススタブ

次の関数名は意図的に認識します。解析の途中で未知の名前として `#NAME?` にするのではなく、予測可能な Excel 風のエラーに落とすためです。いずれも Formulon がローカル計算として扱う範囲の外にあります。

| 関数 | ローカル実装ではない理由 | Formulon の挙動 |
| --- | --- | --- |
| `COPILOT` | Microsoft 365 Copilot / LLM サービスが必要 | 固定の `#NAME?` |
| `PY` | Microsoft 365 のクラウド Python 実行環境が必要 | 固定の `#NAME?` |
| `IMAGE` | 画像取得と描画を行うホスト機能が必要 | 固定の `#VALUE!` |
| `RTD` | 外部の Real-Time-Data プロバイダーが必要 | 固定の `#N/A` |
| `STOCKHISTORY` | Microsoft の市場データサービスまたはネットワーク I/O が必要 | 固定の `#VALUE!` |
| `WEBSERVICE` | HTTP・ネットワーク I/O が必要 | Windows は `#VALUE!`、Mac は `#NAME?` |
| `TRANSLATE`, `DETECTLANGUAGE` | クラウド翻訳 / 言語判定サービスが必要 | 固定の `#NAME?` |
| `CUBEKPIMEMBER`, `CUBEMEMBER`, `CUBEMEMBERPROPERTY`, `CUBERANKEDMEMBER`, `CUBESET`, `CUBESETCOUNT`, `CUBEVALUE` | ライブ OLAP キューブ接続が必要 | 固定の `#N/A` |

## 実務上の確認

既存ワークブックでは、関数カバレッジを最初の確認項目として扱ってください。最終的な判断には、業務上重要な数式群ごとに小さな検証ファイルを作り、対象の Excel プロファイルと結果を比較します。

ワークブックが使う数式は CLI で書き出せます。

```sh
formulon dump --view formulas workbook.xlsx > formulas.txt
```

Oracle の現在の検証とレポート用コマンドは、[検証の種類](/ja/compatibility/oracle-testing#verification-tracks)を参照してください。

## 一次情報源

認識対象の一覧は `tools/catalog/functions.txt` にあります。対応状況の注記は `tools/catalog/function_status.tsv` にあり、そこに載っていない項目はローカル実装として扱います。実行時レジストリのテストは「認識対象の名前が実行時に解決できること」を検証しますが、その数をローカル実装数と取り違えないように、対応状況ファイルで分類しています。
