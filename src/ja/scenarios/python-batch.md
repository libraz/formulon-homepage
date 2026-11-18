---
title: Python で .xlsx ファイルを再計算する
description: スケジュール実行のジョブやノートブックの Python から、テンプレートの読み込み、入力の設定、再計算された値の読み取り、検証、.xlsx の保存までを行う方法です。
---

# Python で .xlsx ファイルを再計算する

スケジュールジョブ、ノートブック、データパイプラインの一部としてスプレッドシートの再計算を組み込むパターンです。ブラウザで動くエンジンと同じものを、ホスト言語だけ Python に置き換えて動かします。

::: tip ワークブックの入出力は端にまとめる
最初にワークブックを読み込み、入力を設定し、結果を読んで検証し、最後にファイルを書き出します。無関係なデータ読み込みの処理をこの範囲に混ぜなければ、失敗の原因を切り分けやすく、ジョブのテストも書きやすくなります。
:::

## 流れ

<DiagramFlow
  :steps="[
    { label: 'テンプレートを読む', note: 'Workbook.load(パスかバイト列)、with ブロックで' },
    { label: 'プロファイルと時刻を固定', note: 'set_profile_id / set_pinned_now' },
    { label: '入力を設定', note: 'ws[B4] = 125000.0、または set_values' },
    { label: '結果を読む', note: 'ws[B9] は先に再計算（Auto モード）' },
    { label: '検証', note: '数値と ExcelError を確認' },
    { label: 'save() か例外', note: '成功はファイル書き込み、失敗はログと例外' }
  ]"
  label="バッチジョブの流れ。テンプレートを読み込み、プロファイルと時刻を固定し、入力を設定し、結果を読み（このとき再計算される）、検証する。検証に成功したら保存し、失敗したらログを記録して例外を送出する"
  caption="with ブロックにより、例外を送出する経路でもエンジンのハンドルが解放されます。"
/>

`Workbook` を包む `with` ブロックは、失敗分岐で例外が送出された場合も含め、ブロックを抜けるときにエンジンのハンドルを解放します。

## ジョブの例

```python run
import datetime
from pathlib import Path
from formulon import Workbook

def report(input_path: Path, output_path: Path, a1: float) -> float:
    with Workbook.load(input_path) as wb:
        wb.set_profile_id("win-365-en_US")
        wb.set_pinned_now(datetime.datetime(2026, 10, 9, 9, 30, 0))
        ws = wb[0]
        # A1 は入力セル。C1 には =A1+B1 が入っている。
        ws["A1"] = a1
        total = ws["C1"]
        wb.save(output_path)
    return total

print(report(Path("input.xlsx"), Path("report.xlsx"), 125_000.0))  # 125020.0
```

プロファイルと時刻はファイルに保存されないため、このジョブは実行のたびに両方を設定します。設定しないと、ロケールや日付に依存する結果が実行ごとに変わる可能性があります。詳しくは [ロケールプロファイル](/ja/compatibility/locale-profiles) を参照してください。

`ws["C1"]` は素の `float` を返します（Excel の数値はすべて double です）。ワークブックは既定の Auto 計算モードなので、読み取りの時点で書き込みが残した再計算待ちのセルが計算されます。読み取りの前に `recalc()` を呼ぶ必要はありません。`wb.recalc()` は「再計算待ちのセルを今すぐ計算する」ための動詞として残り、たとえば `CalcMode.MANUAL` で編集をまとめた後に使います。`save(path)` は拡張子（`.xlsx` または `.xlsb`）からコンテナ形式を決め、それ以外の拡張子は `format=` を指定しない限り拒否します。`wb.save("report.dat")` は `ValueError` を送出し、`wb.save("report.dat", format=WorkbookFormat.XLSX)` なら `.xlsx` を書き出します。

## 複数セルを変更する

```python run
from formulon import ExcelError, Workbook

INPUTS = [
    ("Sheet1", "A1", 125_000.0),
    ("Sheet1", "B1", 80_000.0),
]

with Workbook.load("input.xlsx") as wb:
    for sheet, cell, value in INPUTS:
        wb[sheet][cell] = value

    total = wb[0]["C1"]
    if isinstance(total, ExcelError) or total < 0:
        raise RuntimeError(f"Unexpected total: {total}")

    wb.save("report.xlsx")
    print(total)  # 205000.0
```

`ws["A1"] = value` はネイティブ値を書き込みます。シートはインデックス（`wb[0]`）または名前（`wb["Sheet1"]`）で選びます。ブロックなら `ws["A1:B1"] = [[125_000.0, 80_000.0]]` か `ws.set_values("A1", [[125_000.0, 80_000.0]])` で複数の入力をまとめて書け、`ws["A1:B1"]` は行のリストとして読み戻せます。`=` で始まる文字列は数式として入力されます。ジョブの外から来た文字列は、必ずテキストとして保存する `ws.set_text(cell, text)` に渡します。詳しくは [シート・セル・構造](/ja/workbook/operations) を参照してください。

## 検証パターン

リポジトリに小さな検証用ワークブックを置きます。

```sh
python jobs/recalc_reports.py
formulon dump --profile win-365-en_US --now 2026-10-09T09:30:00 --view values report.xlsx > report.values.txt
git diff --exit-code report.values.txt
```

ジョブを実行し、その出力を `dump --view values` でスナップショットすると、ジョブのコードとワークブックのどちらの変更も検知できます。

::: warning 揮発性の入力は要対処
`NOW` / `TODAY` / `RAND` / `RANDBETWEEN` は揮発性関数です。`WEBSERVICE`、CUBE 関数、`STOCKHISTORY` など外部サービス依存の関数はネットワークへアクセスせず、利用不可を表す固定の Excel エラーを返します。期待値スナップショットでは、揮発性の入力をテンプレート側で固定値に置き換えるか対象範囲から外し、外部サービス依存のセルは [数式カバレッジ](/ja/compatibility/formula-coverage) に従って記録するか除外してください。
:::

## エラー処理

```python run
from formulon import ExcelError, FormulaSyntaxError, FormulonError, Workbook

with Workbook.load("input.xlsx") as wb:
    ws = wb[0]
    try:
        ws["D1"] = "=SUM(A1:"
    except FormulaSyntaxError as e:
        # 位置つきのホスト失敗。数式テキストを解釈できなかった。
        print(e.parse_error.line, e.parse_error.column)  # 1 9
    except FormulonError:
        # 読み込めないワークブックのバイト列など、その他のホスト失敗。
        raise

    ws["D2"] = "=1/0"
    value = ws["D2"]
    # セルの Excel エラーは例外ではなくデータ。
    print(isinstance(value, ExcelError), value)  # True #DIV/0!
```

構文として解釈できない数式は `FormulaSyntaxError` を送出します。これは `FormulonError` であり `InvalidArgumentError` でもあり、`parse_error`（`code`・`start`・`end`・`line`・`column`）で渡したテキスト中の位置が分かります。`#NAME?` になるのは、構文として正しい数式が未知の名前を参照している場合だけです。

## 適合性の確認

| ワークフロー | 推奨実行入口 |
| --- | --- |
| cron 駆動の夜間レポート | Python |
| Jupyter / Colab ノートブック | Python |
| ブラウザ内再計算 | WASM |
| 大規模処理を高スループットで行う Node サービス | Native Node |
| シェル駆動の CI スナップショット | CLI |

## 次に読むもの

- [Python API](/ja/api/python) ─ トップレベル API
- [ワークブックの流れ](/ja/workbook/lifecycle) ─ スクリプトの裏で動くエンジンの流れ
- [CI でワークブックの回帰を検出](/ja/scenarios/ci-regression) ─ Python とスナップショットの組み合わせ
- [openpyxl で数式セルの値が None になる](/ja/scenarios/openpyxl-formula-values) ─ openpyxl が読むキャッシュ値を埋める
