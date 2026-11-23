---
title: デモ
description: Formulon のドキュメントサイトにある対話型デモを、試せる内容ごとにまとめました。
---

# デモ

どのデモも、ブラウザー内で実際のエンジンが動きます。サーバーには何も送信しません。各リンクは、デモとその解説が載っているページを開きます。

## 数式と再計算

- [数式を評価する](/ja/start/evaluate): 数式を入力し、エンジンの結果と値の種類を確認できます。`#DIV/0!` などのエラーが値として返ることも見られます。
- [ワークブックを再計算する](/ja/start/recalculate): `.xlsx` を読み込むかサンプルを生成して再計算し、保存したバイト列をダウンロードできます。同じデモは[ブラウザーでのワークブックアップロード](/ja/scenarios/browser-upload)にもあります。
- [アドホック数式評価](/ja/workbook/operations#ad-hoc-formula-evaluation): 数式をセルに書き込まずに、単独で、またはサンプルシートに対して評価できます。
- [依存関係の追跡](/ja/workbook/recalculation): 数式の連鎖でセルを選択し、先行セルと依存セルを深さを変えながら確認できます。
- [反復計算](/ja/workbook/calculation-settings): 循環参照を解き、許容誤差を変えると残差の曲線がどう変わるかを見られます。
- [読む / 保存する](/ja/workbook/lifecycle): ワークブックを読み込むかサンプルを生成して再計算し、保存したバイト列をダウンロードできます。
- [数式と関数名を翻訳する](/ja/tasks/locale): 言語を切り替えて、保存された 1 つの数式が各言語でどう表示されるかを確認できます。

## ワークブック機能

- [入力規則の検証](/ja/workbook/filters-validation): 候補の数値を保存せずに検証し、エンジンへの直接書き込みでは規則外の値も保存できることを確認します。
- [動的配列](/ja/workbook/dynamic-arrays): 配列数式のスピル範囲をプレビューし、シートに反映できます。`#SPILL!` になる場合も試せます。
- [ピボットテーブル](/ja/workbook/pivots): ピボットテーブルを設定し、エンジンが投影するセルを確認できます。
- [行と列の挿入・削除](/ja/workbook/operations): 構造を編集し、編集前後の数式を比べられます。`#REF!` になる参照も確認できます。
- [範囲に対する条件付き書式の評価](/ja/workbook/conditional-formats#範囲を評価する): 小さなグリッドの値を書き換えて、しきい値ルールとカラースケールについて `evaluateCfRange()` が返す一致を確認できます。
- [テーブルの作成と行の挿入](/ja/workbook/tables-autofilter): テーブルを作成し、見出し行と集計行を切り替え、行を挿入して、テーブルの範囲と `[#Totals]` の参照が更新される様子を確認できます。
- [XLSX と XLSB の往復](/ja/workbook/file-formats): 1 つのワークブックを両方のコンテナーに書き出し、それぞれ読み戻せます。
- [保存する前に値を確認する](/ja/tasks/validation): 0 以上 100 以下の規則に対して数値を検証し、続けて直接書き込んで保存されることを確認できます。
- [描画用にレイアウトを読む](/ja/tasks/pivots): 行フィールド、列フィールド、集計方法を切り替えて、`getLayout()` が返すセルを確認できます。
- [#REF! になる参照を確認する](/ja/tasks/structure): 数式が参照している行や列を削除して、操作前後の数式を見比べられます。

## 互換性

- [互換性をどこまで詰めているか](/ja/compatibility/edge-cases): 浮動小数点、日付、型変換、ロケール、スピルの細かいケースを実行し、Excel から取得した値と結果を照合します。
- [関数検索](/ja/compatibility/formula-coverage): 動作中のエンジンから読み出した関数カタログを検索し、引数の数と実装状況を確認できます。
- [エラーモデル](/ja/compatibility/errors): 数式のエラー値と、不正なバイト列を読み込んだときのホスト側の失敗を見比べられます。
- [エラー: 誤った呼び出しと拒否された値](/ja/guides/api-conventions#errors-a-wrong-call-and-a-refused-value): エラーを返す数式の評価と、投げられる読み込みの失敗を並べて見られます。
- [認識対象の関数](/ja/workbook/formula-engine#function-catalog): 関数名や用途でカタログを検索できます。件数は実行中のエンジンから取得しています。
- [Mac と Windows のテキスト照合](/ja/compatibility/text-collation#mac-and-windows-profiles-use-different-models): `MATCH`、`CODE`、`LENB` を 2 つの日本語プロファイルで実行して比べられます。

## formulon-cell の UI

- [グラフ](/ja/cell/charts): サンプルデータを選んでグラフを挿入し、フルデモで系列や設定を試せます。
- [動的な言語切り替え](/ja/cell/language-switching): 同じワークブックで 7 言語を切り替え、Excel プロファイル、表示数式、保存数式、結果を比べられます。
- [フルスプレッドシートデモ](/ja/cell/demo): サンプルのワークブックを編集し、メニューとダイアログ、テーマ、プラットフォーム UI の切り替え、表示する部品の変更を試せます。
- [読み取り専用のレポートビューア](/ja/cell/embedding): 表示範囲を固定し、選択とコピーだけを許可した埋め込みです。
- [入力セルを限定したフォーム](/ja/cell/embedding): 指定したセルだけが入力を受け付けるシートです。
- [UI プロファイル](/ja/cell/options): 再マウントせずに `update({ ui })` で表示密度と周辺 UI を切り替えられます。
- [ホスト更新とイベント](/ja/cell/host-integration): ホストから値を反映し、シートが発行するイベントを確認できます。
- [テーマとロケールの切り替え](/ja/cell/theming): マウント済みのシートでテーマと UI 辞書を切り替えられます。
- [ネイティブダイアログ内のオーバーレイ](/ja/cell/modals): シートと浮動 UI を 1 つのダイアログの境界内に収めます。
