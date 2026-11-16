---
title: openpyxl で数式セルの値が None になる
description: openpyxl で保存したブックの数式セルが None になる理由と、Formulon で .xlsx を再計算して値を読めるようにする Python の手順です。
---

# openpyxl で数式セルの値が None になる

openpyxl は数式を計算しません。`data_only=True` で読めるのはファイルに保存された計算結果のキャッシュで、このキャッシュを書くのは数式を計算するプログラムだけです。そのため openpyxl で保存したブックには数式はあっても計算結果がなく、数式セルを読むと `None` が返ります。

Formulon でファイルを再計算すると、このキャッシュが書き込まれます。数式はそのまま残り、openpyxl から値を読めるようになります。Excel のインストールは不要です。

## 再計算してから読む

```sh
pip install formulon openpyxl
```

```python run
from pathlib import Path
from formulon import CalcMode, Workbook

# input.xlsx は openpyxl が書いたレポートの代わり。数式入りで、C1 は =A1+B1。
path = Path("input.xlsx")

with Workbook.load(path) as book:
    book.set_profile_id("win-365-en_US")
    book.save(path)

with Workbook.load(path) as stored:
    # Manual モードの読み取りはファイルに保存された値を返す。openpyxl が見るのもこの値。
    stored.set_calc_mode(CalcMode.MANUAL)
    print(stored["Sheet1"]["C1"])  # 30.0
```

ファイルを読み込むと数式は再計算待ちの扱いになり、最初の読み取りか `save()` で再計算されて、保存したファイルに結果がキャッシュ値として入ります。2 つ目のブロックはそのファイルを手動モードで読み直し、再計算せずに保存済みの値を返します。これは `load_workbook(path, data_only=True)` が見ているものと同じで、`sheet["C1"].value` は `None` ではなく `30.0` になります。`data_only` を付けずに `load_workbook(path)` で開けば数式が返るので、同じファイルをそのまま openpyxl の処理に戻せます。

## 注意点

- **再計算は最後に行います。** Formulon は `save()` の時点で、再計算待ちのセルを計算したうえで持っている値を書き込みます。その後に openpyxl で編集して保存すると、キャッシュはまた消えます。
- **プロファイルを指定します。** 表示形式、小数点の記号、一部の文字列関数は Excel のロケールで結果が変わります。プロファイルはファイルに保存されないので、読み込むたびに `set_profile_id` で指定してください。詳しくは [ロケールプロファイル](/ja/compatibility/locale-profiles) を参照してください。
- **日付を扱うなら時刻を固定します。** `NOW()` と `TODAY()` は現在時刻を読みます。結果を再現させたいときは、読み取りや保存の前に `set_pinned_now(datetime.datetime(...))` を呼びます。
- **使っている機能を確認します。** 対応する関数と、保存時に残る `.xlsx` の要素は、[数式カバレッジ](/ja/compatibility/formula-coverage) と [ファイル形式サポート](/ja/compatibility/file-format-support) にまとめています。

## 関連ページ

- [Python で .xlsx ファイルを再計算する](/ja/scenarios/python-batch)：バッチ処理での入力の設定と結果の検証。
- [Python API](/ja/api/python)：`Workbook` と `Sheet` のすべてのメソッド。
