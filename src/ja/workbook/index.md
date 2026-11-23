---
description: Formulon のワークブックエンジンの概要です。.xlsx・.xlsb を開き、シートをモデル化して編集し、数式を再計算して保存するまでの流れを説明します。
---

# ワークブックエンジン

このセクションでは、Formulon がワークブックをどうモデル化し、編集し、再計算し、保存するかを説明します。各ホストからエンジンを呼ぶ方法は実行入口のページで扱い、ここでは呼び出したあとエンジンが何をするかを扱います。流れはどの実行入口でも同じです。違うのはパッケージの形、メモリの所有権、エラー報告の仕方です。

<DiagramFlow :steps="[
  { label: 'バイト列を開く', note: 'XLSX または XLSB' },
  { label: 'ワークブックモデル', note: 'シート・セル・スタイル・名前' },
  { label: '編集', note: 'セルまたは構造' },
  { label: '依存関係グラフ', note: 'セル間の参照関係' },
  { label: '再計算', note: '読み出し・保存・recalc() のとき' },
  { label: '読む / 保存', note: 'キャッシュ値、またはバイト列' }
]" label="ワークブックの流れ: バイト列を開き、モデルを作り、編集し、依存関係グラフを更新して再計算し、値を読むかバイト列を保存する" caption="どのホストでも流れは同じで、違うのはパッケージ、メモリの所有、エラーの報告方法だけです。" />

## 次に読むもの {#read-next}

数式とキャッシュ値の違いを初めて学ぶ場合は、[基本概念](/ja/start/concepts) から進めてください。続いて、ライフサイクルと計算の流れを確認してから、個別の機能を読みます。

### ファイル・セル・シート {#files-cells-sheets}

- [ライフサイクル](/ja/workbook/lifecycle) ─ バイト列とモデルの往復
- [シート・セル・構造](/ja/workbook/operations) ─ シート / セル / 範囲 / 構造編集
- [名前・結合・ハイパーリンク・アウトライン](/ja/workbook/names-links) ─ 定義名、結合、ハイパーリンク、アウトラインのレベル、シート保護
- [書式とワークブック設定](/ja/workbook/styles) ─ セルの書式、名前付きセルスタイル、ワークブックの設定と保護
- [ファイル形式](/ja/workbook/file-formats) ─ OOXML、保持境界
- [XLSB](/ja/workbook/xlsb) ─ XLSB ライターが書き出すもの、保持するもの、省くもの、拒否するもの

### 数式と計算 {#formulas-calculation}

- [数式エンジン](/ja/workbook/formula-engine) ─ 値の種類・座標・関数挙動
- [数式の言語](/ja/workbook/language) ─ 数式の入力・表示の言語と Excel プロファイル
- [再計算](/ja/workbook/recalculation) ─ 再計算待ちセル・依存関係・部分再計算
- [計算設定と反復計算](/ja/workbook/calculation-settings) ─ 計算モード・互換性バージョン・反復計算
- [動的配列](/ja/workbook/dynamic-arrays) ─ スピルと形状に応じた再計算

### テーブル・ピボット・入力規則 {#tables-pivots-rules}

- [テーブルと AutoFilter](/ja/workbook/tables-autofilter) ─ テーブルの作成、列とスタイル、AutoFilter の範囲
- [フィルターと入力規則](/ja/workbook/filters-validation) ─ 表示行の判定と入力候補の検証
- [条件付き書式](/ja/workbook/conditional-formats) ─ ルール、差分書式、描画のための評価
- [ピボットテーブル](/ja/workbook/pivots) ─ キャッシュに基づく集計の作成と確認
- [ピボットキャッシュ](/ja/workbook/pivot-caches) ─ ワークシートソース・更新・キャッシュの手動作成
- [ピボットのフィールド設定](/ja/workbook/pivot-fields) ─ フィールドの配置・フィルター・グループ化・計算フィールド
- [スライサー](/ja/workbook/slicers) ─ テーブルスライサー

### グラフ・描画・表示 {#charts-drawings-display}

- [グラフ](/ja/workbook/charts) ─ グラフの読み取り・作成・編集と、セル値に対する系列の解決
- [画像と描画](/ja/workbook/images) ─ 描画オブジェクト、画像のアンカー、セル内の画像
- [図形](/ja/workbook/shapes) ─ 図形、テキストボックス、コネクタ
- [スパークライン](/ja/workbook/sparklines) ─ スパークライングループ
- [コメントとメモ](/ja/workbook/comments) ─ スレッドコメント、人物、メモ
- [表示とレイアウト](/ja/workbook/presentation) ─ 表示文字列、テーマ、実効書式、寸法、ページ分割
