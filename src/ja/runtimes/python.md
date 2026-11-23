---
title: Python 向けの Excel 計算エンジン
description: formulon パッケージを使い、Python のスクリプト、ノートブック、データパイプラインから Excel を起動せずにブックを再計算・編集できます。
---

# Python 向けの Excel 計算エンジン

`formulon` パッケージを使うと、スクリプト、ノートブック、テスト、データパイプラインから、Excel を起動せずにワークブックを再計算・編集できます。

## インストールと最初の呼び出し

```sh
python -m pip install formulon=={{ DOCS_VERSION }}
```

```python run
import formulon
from formulon import Workbook

print(formulon.evaluate_formula("=SUM(1,2,3)"))  # 6.0

with Workbook.create_default() as wb:
    # wb.sheet(0) と wb["Sheet1"] は同じ Sheet ハンドルを返す。
    ws = wb.sheet(0)
    ws["A2"] = 21
    ws["A1"] = "=A2*2"
    print(ws["A1"])  # 42.0
```

読み取りは Python のネイティブ値を返します。空セルは `None`、数値は `float`（Excel の数値はすべて double なので `6` ではなく `6.0`）、さらに `bool`、`str`、Excel エラーを表す `ExcelError` です。`ws[...]`、`set_value`、`set_values` に `=` で始まる文字列を渡すと数式として入力されます。外部から来た文字列は、必ずテキストとして保存する `ws.set_text(cell, text)` で書きます。

セルの操作は、`wb.sheet(key)`（または `wb[key]`）が返す `Sheet` ハンドルにあり、セルは 0 始まりの `(row, col)` の組か、A1 文字列 1 つで指定します。

`with` ブロックを抜けると、例外が発生した場合も含めてワークブックを解放します。コンテキストマネージャーを使えない箇所では `close()` を呼んでください。

既定の Auto 計算モードでは、読み取りが、直前の書き込みで再計算待ちになったセルを先に計算します。そのため上の例では書き込みと読み取りの間に `recalc()` はありません。「今すぐ計算する」ための呼び出しとしては `wb.recalc()` が残ります。

::: tip 向いている用途
バッチジョブや分析ワークフローの一部にスプレッドシートが含まれるなら Python、ワークブックをブラウザ内にとどめたいなら WASM を使います。
:::

## パッケージ構成

PyPI パッケージは Python 3.10 以降向けの `py3-none-any` wheel 1 つです。中身は WebAssembly にコンパイルした [C ABI](/ja/api/c) である `formulon_capi.wasm` と、純 Python のラッパーです。`pip` はプラットフォーム別のランタイムとして `wasmtime` も一緒にインストールします。Cython、pybind11、NumPy には依存しません。

::: info 用語: wasmtime
Bytecode Alliance がメンテナンスするスタンドアロンの WebAssembly ランタイムです。`formulon` はインポート時に `wasmtime` でモジュールを読み込むため、`wasmtime` の wheel があるプラットフォームならどこでも同じ wheel 1 つで動きます。
:::

## バッチ再計算パターン

```python run
from formulon import Workbook

with open("input.xlsx", "rb") as f:
    blob = f.read()

with Workbook.load(blob) as wb:
    ws = wb.sheet(0)
    ws["A1"] = 125_000.0
    output = wb.save()

with open("output.xlsx", "wb") as f:
    f.write(output)
```

`load → mutate → read → save` が基本の流れで、読み取りと保存は再計算待ちのセルを先に再計算します。

`Workbook.load` と `save` はパスやバイナリストリームも受け取ります。`save(path)` は拡張子からコンテナ形式を決めます。`.xlsx` と `.xlsb`（大文字小文字は問いません）はその形式で書き出し、それ以外の拡張子は `format=WorkbookFormat.XLSX` か `WorkbookFormat.XLSB` を渡さない限り `ValueError` になります。

`save()` で保存先を省略した場合やストリームへの保存は、`format` で指定しない限り XLSX です。完全な例は [Python で一括再計算](/ja/scenarios/python-batch) を参照してください。

## 他の実行環境との違い

- `recalc()` は直列に実行します。Python には `recalc_parallel()` がないため、並列スケジューラが必要な場合は `@libraz/formulon/threads`、Native Node、CLI の `--threads` を使います。Python のスレッドを増やしても並列にはなりません。[スレッドとメモリ](#threads-and-memory) を参照してください。
- `evaluate_formula()` は新規ワークブックで評価し、`Sheet.evaluate_formula()` と `Sheet.evaluate_formula_array()` は読み込んだワークブックに対して読み取り専用で評価します。1x1 の結果はスカラー、それ以外は行のリストで、`evaluate_formula_array()` は常に行のリストです。
- ワークシートを解析するときのメモリ上限は npm の WASM ビルドと同じです。[メモリの上限](/ja/runtimes/wasm#memory-limits) を参照してください。
- `wb.get_profile_id()` と `wb.set_profile_id(id)` で Excel プロファイルを読み取り、選択します。新規ワークブックは `win-365-en_US` を使います。

ほかのバインディングとの違いは [メソッド差分](/ja/api/surfaces#method-differences) にまとめています。

## スレッドとメモリ {#threads-and-memory}

wheel は Python プロセスの内部でエンジンを WebAssembly として動かすため、次の制約があります。

- WebAssembly インスタンスはプロセスに 1 つで、そこへの呼び出しは直列化されます。スレッドを使ってもワークブックの処理は並列に動かず、長い呼び出しは Formulon を呼ぶほかのスレッドをすべて止めます。
- インスタンスが拡張したメモリは、プロセスが生きている間は返却されません。巨大なワークブックを 1 つ読み込むと、プロセスが終わるまでそのピークが残ります。
- インスタンスのアドレス空間は 32 ビットで、npm の WASM ビルドと同じ上限です。
- インスタンスでトラップが起きると、開いているワークブックはすべて使えなくなります。続けるには新しいプロセスを起動します。
- 並列に処理したい場合は `multiprocessing` を使い、プロセスごとに別のワークブックを持たせます。プロセスを使い回さず入れ替えるワーカープールなら、メモリも返却されます。

## エラー

不正なバイト列や範囲外のシートなど、ホスト側の失敗は `FormulonError` を送出します。Excel のセルエラーは値として扱い、読み取りは `ExcelError` を返します（`str(value)` は `#DIV/0!`）。タグ付きの `Value` が必要なら `get_typed_value()` を使います。

構文として解釈できない数式テキストは、`FormulonError` かつ `InvalidArgumentError` である `FormulaSyntaxError` を送出し、`parse_error`（`code`・`start`・`end`・`line`・`column`）で位置が分かります。`#NAME?` になるのは、構文として正しい数式が未知の名前を参照している場合だけです。

例外は `code`（`StatusCode`）、`message`、`context` を持ち、サブクラスとして `InvalidArgumentError`、`NotFoundError`、`IndexOutOfRangeError`、`WorkbookClosedError` があります。例外の属性は [Python API](/ja/api/python#error-handling) を参照してください。

## 次に読むもの

- [Python API](/ja/api/python) ─ API 詳細
- [ワークブックの流れ](/ja/workbook/lifecycle) ─ エンジン側から見た同じフロー
- [Python で一括再計算](/ja/scenarios/python-batch) ─ 一連の処理例
- [openpyxl で数式セルの値が None になる](/ja/scenarios/openpyxl-formula-values) ─ openpyxl が書いたブックを再計算する
