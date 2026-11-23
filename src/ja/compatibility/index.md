---
description: 'ブックの結果が Excel と違うときの入口です。関数の対応状況、ファイル形式、ロケールプロファイル、エラー値、オラクルテストへのリンクをまとめています。'
---

# 互換性

Formulon は互換性を、確認して再現できる性質として扱います。このセクションは、ワークブックの結果が Excel と違うとき、または実装済みの数式やファイル機能を理解したいときに読む場所です。

::: warning 互換性はワークブックごとに確認する
「Excel 互換」は、どのワークブックもあらゆる Excel ビルドと完全に一致するという意味ではありません。文書化されたプロファイル、実装済みの関数群、ファイル形式サポート、Oracle テストが、処理したいワークブックに合っているかを確認してください。
:::

Formulon が実際にどこまで Excel に合わせているかは、[互換性をどこまで詰めているか](/ja/compatibility/edge-cases)で確認できます。浮動小数点、日付、型変換、ロケール、スピルの各ケースを、Excel から取得した値とその場で照合しています。

## 確認すること

1. [数式カバレッジ](/ja/compatibility/formula-coverage) と数式を照合する。
2. [ファイル形式サポート](/ja/compatibility/file-format-support) でワークブック構造を確認する。
3. [ロケールプロファイル](/ja/compatibility/locale-profiles) を固定し、比較・並べ替え・検索が重要なら [テキスト照合](/ja/compatibility/text-collation) を確認する。
4. [エラーモデル](/ja/compatibility/errors) でセルエラーとホスト側エラーの扱いを確認する。

::: info 現在の状態
Formulon はまだ 1.0 未満です。認識する関数名 **{{ FUNCTION_COUNT }}** 件のうち **{{ FUNCTION_IMPLEMENTED }}** 件が実装済み（環境依存の {{ FUNCTION_ENV_BOUND }} 件、`CELL` と `INFO` を含む）、残り **{{ FUNCTION_STUBS }}** 件が意図的な外部サービススタブです。API は今後も変わりうるため、結果が重要な場合はバージョンを固定し、検証用の小さなワークブックを用意してください。
:::

## 確認領域

| 領域 | 確認内容 |
| --- | --- |
| 数式関数 | ローカル実装数、外部サービススタブ、検証ガイダンスを [数式カバレッジ](/ja/compatibility/formula-coverage) で確認 |
| ファイル | 読み込み / 書き出し / 保持の境界を [ファイル形式サポート](/ja/compatibility/file-format-support) で確認 |
| ロケールと言語 | 28 個のプロファイル ID、ロケール情報、数式ローカライズ、実行時エディターリンクを [ロケールプロファイル](/ja/compatibility/locale-profiles) と [ワークブックの言語](/ja/workbook/language) で確認 |
| テキスト挙動 | Mac の実測照合、Windows の単語順、関数ごとの強度を [テキスト照合](/ja/compatibility/text-collation) で確認 |
| エラー | `#VALUE!`、`#REF!`、パーサー失敗、ホスト例外の扱いを [エラーモデル](/ja/compatibility/errors) で確認 |
| 検証 | プロファイルごとに取得した Excel の値、受け入れ済み差分、関数カタログの検証完了チェックを [Oracle テスト](/ja/compatibility/oracle-testing) で確認 |

## このセクションのページ {#pages}

| グループ | ページ | 内容 |
| --- | --- | --- |
| 互換性 | [数式カバレッジ](/ja/compatibility/formula-coverage) | ローカルで実行できる関数と外部サービススタブ |
| 互換性 | [ファイル形式サポート](/ja/compatibility/file-format-support) | 形式ごとの読み込み、書き出し、保持の境界 |
| 互換性 | [ロケールプロファイル](/ja/compatibility/locale-profiles) | プロファイル ID、ロケール情報、数式ローカライズ |
| 互換性 | [文字列の比較と並べ替え](/ja/compatibility/text-collation) | 照合の挙動と関数ごとの強度 |
| 互換性 | [エラーモデル](/ja/compatibility/errors) | セルのエラー値とホスト側の失敗の区別 |
| 互換性をどこまで詰めているか | [概要](/ja/compatibility/edge-cases) | Excel から取得した値と照合した代表的なケース |
| 互換性をどこまで詰めているか | [数値と丸め](/ja/compatibility/edge-cases/numbers) | 浮動小数点と丸めの残差 |
| 互換性をどこまで詰めているか | [日付と時刻](/ja/compatibility/edge-cases/dates) | 日付のシリアル値と時刻の扱い |
| 互換性をどこまで詰めているか | [空白・型変換・エラーの優先順位](/ja/compatibility/edge-cases/coercion) | 型変換とエラーの優先順位 |
| 互換性をどこまで詰めているか | [ロケールと OS による文字列の違い](/ja/compatibility/edge-cases/text) | ロケールと OS で変わる文字列の結果 |
| 互換性をどこまで詰めているか | [検索・共通部分・スピル](/ja/compatibility/edge-cases/lookup-spill) | 検索の一致、共通部分、スピルの形 |
| 互換性をどこまで詰めているか | [編集と保存](/ja/compatibility/edge-cases/workbook) | 編集と保存をまたぐワークブックの挙動 |
| 互換性をどこまで詰めているか | [残っている差分](/ja/compatibility/edge-cases/differences) | Excel との既知の差分 |
| 互換性をどこまで詰めているか | [他のアプリケーションで確かめる](/ja/compatibility/edge-cases/evaluate) | 同じケースを別のアプリケーションで試す方法 |
| 検証のしくみ | [互換性モデル](/ja/compatibility/model) | 互換性の意味と範囲の決め方 |
| 検証のしくみ | [Oracle テスト](/ja/compatibility/oracle-testing) | 取得した Excel の値、受け入れ済み差分、検証完了チェック |
| 検証のしくみ | [対象外の機能](/ja/compatibility/non-goals) | Formulon が意図的に扱わないもの |
