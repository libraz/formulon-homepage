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

```python
from pathlib import Path
from formulon import Workbook
from openpyxl import load_workbook

path = Path("report.xlsx")  # openpyxl で保存したファイル。A3 は =SUM(A1:A2)

with Workbook.load(path.read_bytes()) as book:
    book.set_excel_profile_id("win-365-en_US")
    book.recalc()
    path.write_bytes(book.save())

sheet = load_workbook(path, data_only=True).active
print(sheet["A3"].value)  # 200
```

`data_only` を付けずに `load_workbook(path)` で開けば数式 `=SUM(A1:A2)` が返るので、同じファイルをそのまま openpyxl の処理に戻せます。

## 注意点

- **再計算は最後に行います。** Formulon は `save()` の時点で持っている値を書き込みます。その後に openpyxl で編集して保存すると、キャッシュはまた消えます。
- **プロファイルを指定します。** 表示形式、小数点の記号、一部の文字列関数は Excel のロケールで結果が変わります。プロファイルはファイルに保存されないので、読み込むたびに指定してください。詳しくは[ロケールプロファイル](/ja/compatibility/locale-profiles)を参照してください。
- **日付を扱うなら時刻を固定します。** `NOW()` と `TODAY()` は現在時刻を読みます。結果を再現させたいときは、`recalc()` の前に `set_pinned_now(datetime.datetime(...))` を呼びます。
- **使っている機能を確認します。** 対応する関数と、保存時に残る `.xlsx` の要素は、[数式の対応状況](/ja/compatibility/formula-coverage)と[ファイル形式の対応](/ja/compatibility/file-format-support)にまとめています。

## 関連ページ

- [Python で .xlsx ファイルを再計算する](/ja/scenarios/python-batch)：バッチ処理での入力の設定と結果の検証。
- [Python API](/ja/api/python)：`Workbook` と `Sheet` のすべてのメソッド。
