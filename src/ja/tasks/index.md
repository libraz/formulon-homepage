---
description: 'Formulon のガイドの案内です。ファイル、数式、テーブル、ピボット、グラフの手順と機能リファレンスを対応づけ、アプリケーション例にもつなげます。'
---

# ガイド {#use-cases}

以下のページは、それぞれ 1 つの作業を最初から最後まで扱います。例には JavaScript と Python のタブがあり、コマンドラインでできる作業には CLI のタブもあります。JavaScript と Python の例はどれも完結したプログラムです。サイトのチェックで、ドキュメントの対象リリースに対して 1 つずつ実行しています。コメントに書いた出力は、実際に得られる結果です。

行と列は 0 始まりで、セルは A1 形式の文字列でも指定できます。既定の計算モードでは、読み取りのたびに未計算のセルが再計算されます。そのため、例では書き込みと読み取りのあいだで `recalc()` を呼んでいません。まだインストールしていなければ、[インストール](/ja/start/install) から始めてください。

各表は、実行できる例で作業を順に説明する手順のページと、同じ話題を網羅する機能リファレンスのページを対にしています。空欄は、その側に専用のページがないことを示します。

## ファイル・セル・シート {#files-cells-sheets}

| 手順 | 機能リファレンス |
| --- | --- |
| [開いて編集し保存する](/ja/tasks/files) — 読み込み・編集・保存・キャッシュ値 | [ライフサイクル](/ja/workbook/lifecycle) — バイト列とモデルの往復 |
| [セルを読み書きする](/ja/tasks/cells) — 値・ブロック・日付・表示形式 | [シート・セル・構造](/ja/workbook/operations) — シート・セル・範囲・構造編集 |
| [挿入・削除・移動する](/ja/tasks/structure) — ずらし方の規則と数式への影響 |  |
| [名前を定義する](/ja/tasks/names) — ワークブックとシートの名前 | [名前とリンク](/ja/workbook/names-links) — 名前・結合・ハイパーリンク・アウトライン・保護 |
|  | [書式と設定](/ja/workbook/styles) — セルの書式・名前付きスタイル・ワークブック設定 |
|  | [ファイル形式](/ja/workbook/file-formats) — OOXML と保持境界 |
|  | [XLSB](/ja/workbook/xlsb) — XLSB ライターが保持するもの、拒否するもの |

## 数式と計算 {#formulas-calculation}

| 手順 | 機能リファレンス |
| --- | --- |
| [数式を入力して再計算する](/ja/tasks/formulas) — 計算モード・構文エラー・その場での評価 | [再計算](/ja/workbook/recalculation) — 再計算待ちセル・依存関係・部分再計算 |
| [動的配列をスピルさせる](/ja/tasks/dynamic-arrays) — スピル範囲・`#SPILL!`・従来の配列 | [動的配列](/ja/workbook/dynamic-arrays) — スピルと形状に応じた再計算 |
| [エラーを処理する](/ja/tasks/errors) — `FormulonError`・ステータスコード・エラー値 | [数式エンジン](/ja/workbook/formula-engine) — 値の種類・座標・関数挙動 |
| [プロファイルとロケールを扱う](/ja/tasks/locale) — Excel プロファイル・翻訳・照合 | [数式の言語](/ja/workbook/language) — 数式の入力・表示の言語 |
| [メインスレッドの外で動かす](/ja/tasks/concurrency) — Web Worker・Node ワーカー・Python プロセス |  |
| [独自の関数を追加する](/ja/tasks/host-functions) — ホスト関数・非同期とストリームの結果・アドインの呼び出し |  |
|  | [計算設定](/ja/workbook/calculation-settings) — 計算モード・互換性バージョン・反復計算 |

## テーブル・ピボット・入力規則 {#tables-pivots-rules}

| 手順 | 機能リファレンス |
| --- | --- |
| [テーブルを使う](/ja/tasks/tables) — 構造化参照・集計行 | [テーブルと AutoFilter](/ja/workbook/tables-autofilter) — テーブル・列・スタイル・AutoFilter の範囲 |
| [ピボットテーブルを作る](/ja/tasks/pivots) — フィールド配置・値の追加・更新 | [ピボットテーブル](/ja/workbook/pivots) — キャッシュに基づく集計 |
| [入力を検証して行を絞り込む](/ja/tasks/validation) — 入力規則・型付きオートフィルター | [フィルターと入力規則](/ja/workbook/filters-validation) — 表示行の判定と入力候補の検証 |
| [条件付き書式を追加する](/ja/tasks/conditional-formats) — 強調ルール・スケール・バー・アイコン | [条件付き書式](/ja/workbook/conditional-formats) — ルール・差分書式・評価 |
|  | [ピボットキャッシュ](/ja/workbook/pivot-caches) — ワークシートソース・更新・手動作成 |
|  | [ピボットのフィールド設定](/ja/workbook/pivot-fields) — 配置・フィルター・グループ化・計算フィールド |
|  | [スライサー](/ja/workbook/slicers) — テーブルスライサー |

## グラフ・描画・表示 {#charts-drawings-display}

| 手順 | 機能リファレンス |
| --- | --- |
| [グラフを作成して編集する](/ja/tasks/charts) — プロット・軸・系列・読み戻し | [グラフ](/ja/workbook/charts) — 読み取り・作成・編集・系列の解決 |
| [メモとコメントを付ける](/ja/tasks/comments) — メモ・スレッドコメント・メンション | [コメントとメモ](/ja/workbook/comments) — スレッドコメント・人物・メモ |
| [独自 UI に描画する](/ja/tasks/render) — 表示文字列・スタイル・寸法・ウィンドウ枠 | [表示とレイアウト](/ja/workbook/presentation) — 表示文字列・テーマ・寸法・ページ分割 |
| [印刷を設定する](/ja/tasks/printing) — 印刷範囲・タイトル・ページ設定・改ページ |  |
|  | [画像と描画](/ja/workbook/images) — 描画オブジェクト・画像のアンカー・セル内画像 |
|  | [図形](/ja/workbook/shapes) — 図形・テキストボックス・コネクタ |
|  | [スパークライン](/ja/workbook/sparklines) — スパークライングループ |

## アプリケーション例 {#applications}

ここまでのページは単独の作業を扱います。[アプリケーション例](/ja/scenarios/) では、それらを組み合わせた構成を紹介しています。

| アプリケーション例 | 目的 |
| --- | --- |
| [ブラウザで開く](/ja/scenarios/browser-upload) | アップロードした `.xlsx` をブラウザ内で再計算 |
| [Node サービスで再計算](/ja/scenarios/node-service) | API の裏側でワークブックを再計算 |
| [Python で一括再計算](/ja/scenarios/python-batch) | ジョブで帳票やモデルを再計算 |
| [openpyxl で値が None](/ja/scenarios/openpyxl-formula-values) | openpyxl が `None` と読む値を補う |
| [CI で回帰検査](/ja/scenarios/ci-regression) | CI で数式や計算値のずれを検出 |
| [アプリケーション例の一覧](/ja/scenarios/) | 概要、共通のライフサイクル、互換性ゲート |

機能のすべてのオプションは、各ページ末尾のリンクから機能リファレンスと [API リファレンス](/ja/api/) をたどってください。
