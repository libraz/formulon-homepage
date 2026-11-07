---
description: formulon Python パッケージのリファレンスです。Workbook と Sheet、Value、FormulonError、列挙型、各メソッドを説明します。
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# Python API

Python パッケージは、`formulon_capi.wasm` にコンパイルされた Formulon C ABI を呼ぶ Python 向けラッパーです。公開 wheel は `py3-none-any` 形式で、pip が実行環境に `wasmtime` をインストールします。

::: info 用語: py3-none-any wheel
Python ABI タグ・プラットフォームタグ・ネイティブコードのいずれも持たない wheel。互換する `wasmtime` wheel が利用できる CPython 3.9 以降で動作します。プラットフォーム依存部分は `wasmtime` が提供し、`formulon` 自体には含まれません。
:::

## トップレベル API

モジュール関数（`formulon.evaluate_formula`、`formulon.get_version`、`formulon.get_status_name`、`formulon.set_log_min_level`、プロファイル・関数カタログ・`formulon.get_image_info` のヘルパー、`formulon.merge_function_metadata`）は、ワークブックとシートのメソッドと一緒に [関数とメソッド](#functions-and-methods) に載せています。`formulon.__version__` はインストール済みパッケージのバージョンです。`set_log_min_level()` はプロセス全体に効きます。既定の `LogLevel.OFF` では何も出力せず、`WARN` 以下にすると 1 行 1 件の JSON を stderr に書きます。Python にはログの受け取り先を渡すコールバックはありません。主な型は、ワークブックのハンドル `Workbook`、シートのハンドル `Sheet`、セル値のレコード `Value` とその種類を表す enum `ValueKind`、ホスト側の失敗を表す例外 `FormulonError` です。

パッケージは、ワークブックとシートのメソッドが使う enum とデータクラスのレコード（`Cell`、`Comment`、`ConditionalFormat`、`DataValidation`、`Pagination`、`PivotLayout`、`ThemeFonts` など。一覧は `formulon.__all__`）も公開します。

| 分野 | enum |
| --- | --- |
| 値とステータス | `ErrorCode`（`NULL = 0`、`DIV0 = 1`、… `UNKNOWN = 16`。`ErrorCode.DIV0.display_name` は `#DIV/0!`）、`StatusCode`（`FormulonError` の `code`） |
| 寸法と表示 | `GeometryMode`（`DISPLAY = 0`、`PRINT = 1`）、`DisplayStatus`（`OK = 0`、`OVERFLOW = 1`、`INVALID_FORMAT = 2`） |
| AutoFilter | `FilterKind`、`FilterOperator`、`DynamicFilterType`、`SortBy`、`SortMethod`、`DateTimeGrouping` |
| 入力規則 | `ValidationErrorStyle`（`STOP = 0`、`WARNING = 1`、`INFORMATION = 2`） |
| テーマとスタイル | `ColorContext`、`ColorResolution`、`ThemeSource`、`EffectiveStyleSource` |
| 画像と描画 | `ImageFormat`、`DrawingObjectKind`、`AnchorKind`、`AnchorEditAs` |
| ピボットテーブル | `PivotAxis`、`PivotAggregation`、`PivotShowValuesAs`、`PivotFilterType`、`PivotFilterValueKind`、`PivotDatePeriod`、`PivotCalendar`、`PivotSortOrder`、`PivotReportLayout`、`PivotCellKind` |
| テキスト照合 | `CollationStrength`（`COMPARE = 0`、`DYNAMIC = 1`、`CLASSIC_EXACT = 2`） |
| ワークブック状態 | `CalcMode`、`RefMode`、`SheetVisibility`、`WorkbookFormat`、`ExternalLinkKind` |
| ログ | `LogLevel`（`DEBUG = 0`、`INFO = 1`、`WARN = 2`、`ERROR = 3`、`OFF = 4`） |

関数カタログは責務ごとに分かれています。`formulon.get_function_metadata(name)` が返すのは構造情報（正規名、引数の個数、利用可否）だけで、人間向けのシグネチャと説明は `None` です。Excel での表示名と数式テキストにはプロファイル指定のヘルパーを使い、翻訳済みの説明には、ホストが持つ BCP-47 の UI ロケールとともに `formulon.merge_function_metadata()` を使います。

## Workbook クラス

```python
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_formula("A1", "=SUM(1,2,3)")
    wb.recalc()
    print(ws.get_value("A1").to_python())  # 6.0
```

`create_default()` は Calibri 11 を含む通常の 1 シートワークブックを作成します。`create_for_profile(profile_id)` は選択したプロファイルを記録し、本文用フォントと必要なロケールのふりがな用フォント、ローカライズされた `Normal` スタイルと最初のシート名、セル XF の配置、ふりがな設定、ページ余白、Mac の行の高さと基本列幅といった新規ワークブックの既定値を適用します。テーマパーツは書き込まないため、作成直後のワークブックは既定の Office テーマを使うものとして読まれます。Windows の行・列の寸法はエンジンの既定値です。`Workbook.load(source)` は `bytes`、ファイルパス、バイナリストリームを受け取り、`.xlsx` か `.xlsb` かをバイト列から判別します。`Workbook()` を直接呼ぶと `TypeError` になります。

## シート {#sheets-and-handles}

ワークブック全体の操作は `Workbook` に、1 枚のシートを対象にする操作は `Sheet` ハンドルにあります。下の一覧に出てくる名前は、どれも呼び出し先のオブジェクトで始まります。モジュール関数は `formulon.`、ファクトリは `Workbook.`、`Workbook` のインスタンスメソッドは `wb.`、`Sheet` のインスタンスメソッドは `ws.`、ハンドルクラスは `table.`、`pivot.`、`cache.`、`drawing.`、`picture.`、`chart.`、`shape.`、`slicer.` です。

| オブジェクト | 取得方法 | 担当する操作 |
| --- | --- | --- |
| `formulon`（モジュール） | `import formulon` | 数式 1 つの評価、バージョンとログ、関数カタログ、プロファイルのヘルパー、テキスト比較、画像情報 |
| `wb`（`Workbook`） | `Workbook.create_default()`、`create_empty()`、`create_for_profile(id)`、`load(source)` | 保存、再計算と計算設定、プロファイル、シート管理、定義名、テーブル、セルスタイル、テーマ、ユーザー、ピボットキャッシュ |
| `ws`（`Sheet`） | `wb[key]`、`wb.sheet(key)`、`wb.list_sheets()`、`wb.add_sheet(name)`、`wb.copy_sheet(...)`、`wb.get_active_sheet()`、`for ws in wb` | セルと数式、セルの書式、評価、構造編集、行と列、表示、印刷設定、結合、コメント、入力規則、条件付き書式、描画・グラフ・ピボットテーブルの取得と `add_*` / `remove_*` / `list_*` |
| `table`、`pivot`、`cache`、`drawing`、`picture`、`chart`、`shape`、`slicer` | `wb.table(ref)`、`ws.pivot(ref)`、`wb.pivot_cache(id)`、`ws.drawing(id)`、`ws.picture(id)`、`ws.chart(id)`、`ws.shape(id)`、`ws.slicer(id)`、各 `list_*`、各 `add_*` が返すオブジェクト | 1 つのテーブル、ピボット、ピボットキャッシュ、描画オブジェクトに対する操作すべて。[ハンドルクラス](#handle-classes) を参照 |

シートの操作はシート引数を取りません。行と列は 0 始まりです。セルを引数に取るメソッドは、`(row, col)` と A1 文字列のどちらでも受け取ります。

```python
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]  # インデックスで指定。wb["Sheet1"] や wb.sheet("Sheet1") でも取得できます
    ws.set_value("A1", 2)
    ws.set_value("A2", 3)
    ws.set_formula("A3", "=SUM(A1:A2)")
    wb.recalc()
    print(ws.get_value("A3").to_python(), ws[2, 0], ws.name, ws.index)  # 5.0 5.0 Sheet1 0
```

`wb[key]` と `wb.sheet(key)` は、シート名（大文字小文字を区別しない）、0 始まりのインデックス、`Sheet` のいずれかを受け取ります。`len(wb)` はシート数で、ワークブックを反復するとシート順にハンドルが得られます。ワークブックはシートごとにハンドルを 1 つだけ保持するため、`wb[0] is wb["Sheet1"]` が成り立ちます。ハンドルは `add_sheet`、`copy_sheet`、`Sheet.move`、`Sheet.rename`、`remove_sheet` の後も同じシートを指し続けます。`remove_sheet` の後は、そのハンドルのすべての操作が `NotFoundError` を送出し、`close()` の後はすべての操作が `WorkbookClosedError` を送出します。`ws["A1"]` と `ws[row, col]` はセルのネイティブな値（`ws.get_value(...).to_python()`）を返し、`ws["A1"] = value` と `ws[row, col] = value` は `set_value` と同じ規則で書き込みます。範囲のキー（`ws["A1:B2"]`）は `InvalidArgumentError`、整数やスライスのキーは `TypeError` です。ブロックには `get_values()` を使います。

### A1 アドレスとブロックの読み書き {#a1}

セルを引数に取るメソッドは、`(row, col)` の組の代わりに A1 文字列 1 つも受け取ります（`ws.set_number("A1", 5)`、`ws.evaluate_cf_formula("B2", "A1", "=TRUE")`）。セルの組を 2 つ取るメソッドは、両方を座標で渡すか両方を A1 で渡すかのどちらかで、混在させると `TypeError` になります。座標は位置引数だけで受け付け、`row=` と `col=` は使えません。その後ろの引数はキーワードで渡せます（`ws.set_value("A1", value=1)`）。シート名の接頭辞が付いた文字列、1 セルを期待する位置の範囲、アドレスではない文字列（`"Sheet1!A1"`、`"A1:B2"`、`""`）は `InvalidArgumentError` を送出します。矩形の引数は `CellRect` に加えて `"A1:B2"` も受け取ります。

`ws.get_values(range)` はブロックの行を `Value` のリストのリストで返し、空のセルは空白の `Value`、スピルした値も含みます。4,194,304 セルを超える範囲は `InvalidArgumentError` です。`ws.set_values(a1, values)`（または `set_values(row, col, values)`）は、長方形の行の並びを `set_value` と同じ規則で書き込みます。`None` は空白、`=` で始まるテキストはテキストのままです。最初のセルを書く前に、すべての要素と形を検証します。エンジン自身が途中で拒否した書き込みでは、それまでに書いたセルが残ります。`ws.list_cells(range=None)` は、値を持つセルだけを `Cell` レコードで返します。

```python
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [[1, "x"], [True, None]])
    print([[v.kind.name for v in row] for row in ws.get_values("A1:B2")])
    # [['NUMBER', 'TEXT'], ['BOOL', 'BLANK']]
```

### 再計算と読み取り {#dirty}

再計算は明示的なままです。読み取り（`get_value`、`get_values`、`get_display_text`）が返すのは、最後の全体 `recalc()` の時点の値です。`wb.has_dirty_cells()` は、それ以降に編集があれば `True` です。数式を持つワークブックは `load()` の直後から `True`、新規または値だけのワークブックは `False` を返します。`recalc_viewport` は表示中のセルを計算しますが、このフラグは下げません。`NOW()` のような揮発性関数はフラグを立てません。

```python
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_value("A1", 1)
    ws.set_formula("B1", "A1+1")
    print(wb.has_dirty_cells())  # True
    wb.recalc()
    print(wb.has_dirty_cells(), ws["B1"])  # False 2.0
```

### 部分更新、列挙、名前による指定 {#patches}

部分更新は、既定値が `formulon.UNCHANGED` のキーワード専用引数で行います。省略した引数は値を保ち、`None` は消去できるものを消去します。この形のメソッドは `ws.set_view`、`pivot.update_field`、`pivot.update_item`、`pivot.set_style_info`、`ws.set_print_options`、`ws.set_header_footer`、`chart.set_legend`、`table.update`、`pivot.set_options`、`ws.set_format_defaults`、`wb.set_iterative`、`cache.set_options`、`ws.update_sparkline_group`、`ws.update_protected_range`、`shape.update`、`slicer.update` です。`chart.set_legend(None)` は凡例を削除します。背景の規則は [API の規約](/ja/start/api-rules) にあります。

```python
ws.set_view(zoom_scale=125, show_grid_lines=False)  # ほかのビューのフィールドは値を保ちます
```

コレクションは `list_*` メソッド 1 つで読み、毎回新しいリストを返します。`list_fonts()`、`list_fills()`、`list_borders()`、`list_cell_xfs()`、`list_cell_style_xfs()`、`list_dxfs()`、`ws.list_pivots()`（ハンドル）、`pivot.list_field_items(field)`、`cache.list_fields()`、`cache.list_field_shared_items(field)`、`ws.list_cells()` です。件数とインデックスの組はなく、残るのは `cache.get_record_count` だけです。

テーブル、ピボット、条件付き書式のルール、保護範囲は、番号でも名前でも指定できます。`ws.remove_pivot("Pivot1")`、`wb.remove_table("Sales")` のように書きます。テーブルは `display_name`、条件付き書式のルールは id で照合します。数字に見える文字列も名前として扱い、`bool` は `TypeError` です。最初に一致したものが使われ、一致がなければ `NotFoundError`、範囲外の番号は `IndexOutOfRangeError` です。

## プロファイルのヘルパー

プロファイルと数式テキストのヘルパーは、ワークブックに依存しないモジュール関数で、完全なプロファイル ID を受け取ります。

```python
import formulon

profile = "mac-365-de_DE"
shown = formulon.localize_formula("=SUM(1.5,TRUE)", profile)
stored = formulon.canonicalize_formula(shown, profile)
facts = formulon.get_locale_facts(profile)
print(shown, stored, facts.decimal_separator, facts.true_name)
```

`localize_function_name()` / `canonicalize_function_name()` は 1 つの関数名を変換します。`localize_formula()` は関数名、リスト / 配列区切り、小数点、真偽値名、エラー名を変換し、文字列、引用符付きシート名、外部修飾子、構造化参照の角括弧を保持します。`canonicalize_formula()` はこの変換を戻します。これらのヘルパーは数値のロケールコードではなく完全なプロファイル ID を使い、数式の検証や設定は行いません。プロファイルのカタログは 28 個です。ロケール情報は、すべての `mac-*` と `win-365-ja_JP` で実測値、残り 13 個の Windows プロファイルでは推定値を使います。`LocaleFacts.collation_measured` は別のフラグで、`mac-*` プロファイルだけが true です。ワークブック自体のプロファイルは `wb.set_excel_profile_id()` で設定します。

`formulon.compare_text(a, b, strength, profile_id)` は `-1`、`0`、`1` のいずれかを返します。`formulon.get_collation_classes(values, strength, profile_id)` は `CollationClasses(class_ids, class_count)` を返します。ID は `Value` ごとに 1 つの連番で、SORT の昇順に並び、その呼び出しの中でだけ意味を持ちます。各 `CollationStrength` の畳み込みとクラスの規則は [テキスト照合](/ja/compatibility/text-collation) にあります。

```python
import formulon
from formulon import CollationStrength, Value, ValueKind

profile = "mac-365-en_US"
order = formulon.compare_text("a", "b", CollationStrength.COMPARE, profile)
values = [Value(kind=ValueKind.TEXT, text="A"), Value(kind=ValueKind.TEXT, text="a")]
classes = formulon.get_collation_classes(values, CollationStrength.DYNAMIC, profile)
print(order, classes.class_ids, classes.class_count)
```

## 関数とメソッド {#functions-and-methods}

パッケージの Python ソース（`formulon/__init__.py`、`workbook.py`、`sheet.py`、`table.py`、`pivot.py`、`pivot_cache.py`、`drawing.py`、`metadata.py`）から生成した一覧です。シグネチャは型注釈付きの `def` から、説明は docstring から取得しています。`formulon.` で始まる名前はモジュール関数、`Workbook.` で始まる名前はクラスメソッドまたは静的メソッド、`wb.` で始まる名前は `Workbook` のインスタンスメソッド、`ws.` で始まる名前は `Sheet` のインスタンスメソッド、`table.`、`pivot.`、`cache.`、`drawing.`、`picture.`、`chart.`、`shape.`、`slicer.` で始まる名前はそれぞれのハンドルクラスのメンバーです。`closed`、`workbook`、`index`、`name` はプロパティです。オーバーロードのある関数は、オーバーロードごとに 1 行ずつ載せています。説明列は docstring の最初の 1 文です。`Workbook` はコンテキストマネージャーでもあり、`with` ブロックを抜けると `close()` が呼ばれます。

::: info 参照元
この一覧は、ドキュメント対象 {{ reference.version }} のコアソースから生成しています。<a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">取得元のコミット</a>を固定し、WASM・Python・C の宣言を同じリビジョンで照合しています。デモは公開済みパッケージを使い、実行バージョンを別に表示します。
:::

### ライブラリ、診断、ログ {#library}

<ApiReferenceTable surface="python" family="library" />

### ワークブックのライフサイクルと入出力 {#lifecycle}

<ApiReferenceTable surface="python" family="lifecycle" />

### シートと構造 {#sheets}

<ApiReferenceTable surface="python" family="sheets" />

### セル {#cells}

<ApiReferenceTable surface="python" family="cells" />

### 再計算 {#calculation}

<ApiReferenceTable surface="python" family="calculation" />

### 読み取り専用の評価 {#evaluation}

<ApiReferenceTable surface="python" family="evaluation" />

### プロファイル、ロケール、テキスト {#profiles}

<ApiReferenceTable surface="python" family="profiles" />

### 定義名 {#names}

<ApiReferenceTable surface="python" family="names" />

### テーブル {#tables}

<ApiReferenceTable surface="python" family="tables" />

### 依存関係、スピル、外部リンク {#dependencies}

<ApiReferenceTable surface="python" family="dependencies" />

### シートの表示と保護 {#view}

<ApiReferenceTable surface="python" family="view" />

### 行、列、ジオメトリ {#rows-columns}

<ApiReferenceTable surface="python" family="rows-columns" />

### 表示テキスト {#display}

<ApiReferenceTable surface="python" family="display" />

### スタイル {#styles}

<ApiReferenceTable surface="python" family="styles" />

### テーマと色 {#themes}

<ApiReferenceTable surface="python" family="themes" />

### セルの結合 {#merges}

<ApiReferenceTable surface="python" family="merges" />

### コメントとハイパーリンク {#comments-links}

<ApiReferenceTable surface="python" family="comments-links" />

### スレッド形式のコメントと人物 {#threaded-comments}

<ApiReferenceTable surface="python" family="threaded-comments" />

### オートフィルター {#filters}

<ApiReferenceTable surface="python" family="filters" />

### データの入力規則 {#validation}

<ApiReferenceTable surface="python" family="validation" />

### 条件付き書式 {#conditional-formats}

<ApiReferenceTable surface="python" family="conditional-formats" />

### 画像と描画オブジェクト {#images}

<ApiReferenceTable surface="python" family="images" />

### グラフ {#charts}

<ApiReferenceTable surface="python" family="charts" />

### 印刷設定とページ分割 {#print}

<ApiReferenceTable surface="python" family="print" />

### ピボットテーブル {#pivots}

<ApiReferenceTable surface="python" family="pivots" />

### ピボットキャッシュ {#pivot-caches}

<ApiReferenceTable surface="python" family="pivot-caches" />

### ハンドルクラス {#handle-classes}

テーブル、ピボットテーブル、ピボットキャッシュ、描画オブジェクトは、他のオブジェクトが追加・削除されても自分の対象に付いたままのハンドルです。親には `add_*`、`remove_*`、`list_*` と取得用のメソッドが残り、`add_*` はどれもハンドルを返します。以下の名前は、そのクラスを普通に代入する変数名で始まります。`Picture`、`Chart`、`Shape`、`Slicer` は `Drawing` のメンバーも持ち、メンバーは `Drawing` の下に 1 度だけ載せています。

#### Table {#table-handle}

<ApiReferenceTable surface="python" family="table" />

#### Pivot {#pivot-handle}

<ApiReferenceTable surface="python" family="pivot" />

#### PivotCache {#pivot-cache-handle}

<ApiReferenceTable surface="python" family="pivot-cache" />

#### Drawing {#drawing-handle}

<ApiReferenceTable surface="python" family="drawing" />

#### Picture {#picture-handle}

`Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="python" family="picture" />

#### Chart {#chart-handle}

`Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="python" family="chart" />

#### Shape {#shape-handle}

`Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="python" family="shape" />

#### Slicer {#slicer-handle}

`Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="python" family="slicer" />

## メソッドの補足

`CellStyle` は `wb.set_cell_style()` と `wb.get_cell_style()` が使う名前付きスタイルのレコードです。フィールドは `name`、`xf_id`、`builtin_id`、`i_level`、`hidden`、`custom_builtin` で、`name` と `xf_id` は必須、ほかはデータクラスの既定値を使います。カスタムスタイルでは `builtin_id` を既定値のままにします。`xf_id` が指すのはセルごとの XF テーブルではなく、名前付きスタイル用の XF テーブルです。

行と列のスタイル、`ws.clear_cell_xf_index()` と `ws.set_cell_xf_index(..., 0)` の違い、`ws.get_range_style_bases()` → `ws.remap_range_style()` による編集と、`ws.snapshot_range_style()` / `ws.restore_range_style()` による元に戻す用の記録は [ワークブック操作](/ja/workbook/operations) に従います。`wb.get_theme_fonts()` はテーマの 4 つの書体を返し、`wb.get_theme_script_font(major=..., script=...)` / `wb.set_theme_script_font()` は 1 つのスクリプトのエントリを読み書きします。スクリプト別フォントの規則は [表示とレイアウト](/ja/workbook/presentation) にあります。

`ws.evaluate_formula(row, col, formula)` は数式を読み取り専用で評価して `Value` を 1 つ返します（配列の結果は左上の要素です）。`ws.evaluate_formula_array(row, col, formula)` は結果全体を `Value` の行のリストとして返し、`ws.evaluate_cf_formula(row, col, anchor_row, anchor_col, formula)` は条件付き書式の述語を評価して `bool` を返します。どれも座標の代わりに A1 文字列を受け取ります。

`wb.get_iterative()` は `IterativeSettings(enabled, max_iterations, max_change)` を返します。エンジンは `max_iterations` の上限を `32767` に丸め、丸めた値を報告します。`wb.set_iterative(enabled=..., max_iterations=..., max_change=...)` はキーワード引数を受け取り、省略した引数は保存済みの値を保ちます。

`wb.set_calc_mode(mode)` は `CalcMode` を受け取ります。これはファイルに保存される設定で、エンジンが再計算するのは `recalc()` を呼んだときだけです（`AUTO` でも同じです）。`AUTO_NO_TABLE` のとき、`recalc()` は `wb.recalc_data_tables()` を呼ぶまでデータテーブルの結果を飛ばします。`get_full_precision()`、`get_calc_on_save()`、`get_ref_mode()`、`get_date1904()` は対応する `<calcPr>` と `<workbookPr>` の設定を読み、それぞれ `set_` で始まる対の関数があります。そのほかの `<calcPr>` 属性は再保存しても保たれます。

`wb.get_active_sheet()` / `wb.set_active_sheet(sheet)` はアクティブなタブを読み書きし、`Sheet` ハンドルを返す／受け取ります。設定したシートはタブ選択状態がそのシートだけになり、非表示のシートは拒否されます。アクティブなシートを非表示にするか削除すると、右側で最初に見えるシートが、なければ左側で最も近い見えるシートがアクティブになります。`ws.set_view(...)` は `SheetView` のフィールドをキーワードで書き込みます（スクロール起点の `top_left_row` / `top_left_col` と `pane_top_left_row` / `pane_top_left_col`、ツイップ単位の `split_x` / `split_y`、`freeze_rows` / `freeze_cols`、`show_*` フラグ、`zoom_scale`、`view_mode`、`right_to_left`、`tab_selected`、`visibility`）。`ws.get_view()` はレコード全体を返します。固定と分割は排他で、両方を設定すると `TypeError` になります。分割は固定を置き換え、固定も分割を置き換え、`0` でどちらも解除します。引数はマージ後の状態に対して検査してから書き込みます。エンジンが途中で失敗を報告した場合は、すでに適用したフィールドが残ります。`ws.get_selection()` / `ws.set_selection()` はアクティブなペインの選択範囲を扱います。

`ws.set_row_collapsed()` と `ws.set_column_collapsed()` は、`list_row_overrides()` と `list_column_overrides()` が報告するアウトラインの `collapsed` フラグを設定します。アウトラインレベルが 7 を超えると `FormulonError` を送出します。

`ws.add_data_table(rect, row_input=..., col_input=...)`、`ws.get_data_table(row, col)`、`ws.remove_data_table(row, col)` は What-If のデータテーブル（`<f t="dataTable">`）を管理します。`recalc()` は、1 変数（列入力または行入力）と 2 変数のテーブルを、各値を入力セルに代入し、それを読むセルを再計算して、入力を元に戻す方法で埋めます。結果セルへの書き込みは `FormulonError` を送出し、テーブルやそのヘッダー行・列を横切る行・列の挿入と削除も同様です（`StatusCode.PRECONDITION_FAILED`）。結果セルは数式の getter から `=TABLE(row_input,col_input)` と報告され、`FORMULATEXT` は `{=TABLE(...)}` を返し、`ISFORMULA` は TRUE になります。

`ws.list_shapes()`、`ws.add_shape()`、`shape.update()`、`ws.remove_drawing()` は、シートの描画にある図形、テキストボックス、コネクタ、グループを扱います。更新は指定したフィールドだけを書き換え、図形の XML の残りは保ちます。レコードで表現できない図形は `ShapePaint.OTHER` または空のフィールドで列挙され、保存してもそのまま通過します。

`ws.list_sparkline_groups()`、`ws.add_sparkline_group()`、`ws.update_sparkline_group()`、`ws.remove_sparkline_group()` は、シートの `x14:sparklineGroups` を管理します。更新ではレコードの外側にある属性と子要素を保ちます。グループの `sparklines` は保存済みのものを置き換えます。

`ws.list_slicers()`、`ws.add_slicer(table, column, ...)`、`slicer.update()`、`ws.remove_drawing()` はテーブルのスライサーを管理します。`table` はインデックスまたは `display_name` で、テーブルは別のシートにあってもかまいません。追加するとスライサーのパーツ、キャッシュ、拡張エントリ、定義名、描画フレームが作られます。スライサーを削除すると、ほかのスライサーが使っていなければキャッシュも削除されます。テーブルやシートを削除すると、それに結び付いたスライサーも削除されます。ピボットキャッシュに対するスライサーはそのまま通過し、列挙されません。

`wb.get_workbook_protection()` / `wb.set_workbook_protection()` は `<workbookProtection>` を読み書きし、`ws.list_protected_ranges()`、`ws.add_protected_range()`、`ws.update_protected_range()`、`ws.remove_protected_range()` はシートの `<protectedRange>` を管理します。パスワードのハッシュは、ホストが計算した値のまま保存します。どちらの保護もセルの編集では強制されません。

`table.update(name=..., display_name=...)` はテーブル名を変更し、セル、定義名、条件付き書式、入力規則、集計列と集計行の数式、グラフ系列にある構造化参照も書き換えます。そのテーブルを元にしたピボットキャッシュも追従します。同じ呼び出しでスタイル名と、先頭列・最終列・行縞・列縞の切り替えも設定できます。`table.set_column_totals()` は 1 列の集計関数、ラベル、数式を設定します。集計行をオンにすると、各列の集計セルが書き込まれます。`wb.get_table_style()`、`wb.set_table_style()`、`wb.remove_table_style()`、`wb.get_table_style_defaults()`、`wb.set_table_style_defaults()` は、カスタムの `<tableStyles>` と、テーブル・ピボットテーブルの既定スタイル名を管理します。`pivot.get_style_info()` / `pivot.set_style_info(...)` はピボットテーブルのスタイルを読み書きします。`wb.set_defined_name(DefinedNameInput(...))` は、同じスコープに同名の定義名がなければ追加し、あればすべての属性を置き換えます。そのためコメントや非表示フラグを省略すると既定値に戻ります。

`ws.get_comment_visible()` / `ws.set_comment_visible()` は、従来のメモを常時表示するかどうかを読み書きします。`ws.get_cell_show_phonetic()` / `ws.set_cell_show_phonetic()` はセルごとの「ふりがなの表示」フラグを読み書きします。保存ファイルに記録されるのは定数と空白セルだけで、数式セルには記録されません。

`wb.add_sheet()` と `ws.rename()` は、空の名前、UTF-16 で 31 文字を超える名前、`: \ / ? * [ ]` を含む名前、アポストロフィで始まるか終わる名前、大文字小文字を畳み込んだ結果がほかのシート名と一致する名前に対して、`StatusCode.INVALID_SHEET_NAME` の `FormulonError` を送出します。既定を含む `win-*` プロファイルでは、大文字小文字を問わず `History` も拒否され、`mac-*` プロファイルは受け付けます。表示中の唯一のシートを非表示にするか削除すると `FormulonError` を送出します。データテーブル、従来の配列ブロック、ピボットテーブルを横切る行・列の挿入と削除や、それらやテーブルをグリッドの端の外へ押し出す挿入も同様です。

`ws.set_view(visibility=...)` は `SheetVisibility.VISIBLE`、`HIDDEN`、`VERY_HIDDEN` を受け取り、`ws.get_view().visibility` は解決済みの 3 状態の値を返します。`ws.set_range_xf_index()` は、両端を含む矩形に 1 つのスタイル XF インデックスを適用し、存在しないセルを書式だけの空白セルとして作ります。

`wb.add_table(range=..., name=..., columns=[...])` の `columns` は範囲の幅と一致している必要があり、ヘッダーセルは呼び出し側が書き込みます。`table.update()` は渡さなかったフィールドを保ち、既存のテーブル AutoFilter は範囲を付け替えても条件と拡張を保ちます。`ws.get_auto_filter_xml()` / `ws.set_auto_filter_xml()` は、ワークシートの AutoFilter を完全な不透明の `<autoFilter>` 断片として読み書きし、空文字列で削除します。行・列の挿入と削除では、AutoFilter の `ref` と、モデル化された条件・並べ替えのオフセットがセルと一緒に移動します。不透明のままのワークシート XML はバイト単位で保たれます。

`ws.add_hyperlink_range()` は、両端を含む矩形に 1 つのハイパーリンクを追加します。読み戻した `Hyperlink` には `last_row` と `last_col` が含まれます。`DataValidationInput` で `allow_blank` を省略すると `False` になります。空のセルを許可するには `allow_blank=True` を渡してください。

条件付き書式は、視覚的なペイロードを `ColorScale`、`DataBar`、`IconSet` として持ちます。`DataBar` は `x14` の制御項目 `gradient`、`axis_position`（`0` 自動、`1` 中央、`2` なし）、`negative_fill`、`border`、`negative_border`、`axis_color`、`direction`（`0` コンテキスト、`1` 左から右、`2` 右から左）を公開します。省略した値はモデルの既定値になり、保存と読み込みを経ても保たれます。

新しく作ったピボットキャッシュには、設定するまでワークシートソースがありません。たとえば `cache.set_worksheet_source(ref="A1:C10", sheet="Data")` で設定します。読み込んだキャッシュはソースのメタデータを保ち、ワークシート以外のソースや外部ソースを指す場合もあります。`pivot.add_field_shared_item()` は、手動フィルター項目をキャッシュの共有項目インデックスで指定します。空白メンバーを特定できるのはこの形式だけで、`pivot.add_field_item()` に空のラベルを渡しても特定できません。

`ws.get_cells_in_range(cell_range, cursor=None, limit=None)` は、行優先の順序で `cells` と `next_cursor` を持つ `CellsInRange` を返します。各 `Cell` は `row`、`col`、`formula`、`value` を持ちます。`next_cursor` が `None` になるまで、返された値を次の呼び出しに渡します。`limit` を省略するか `0` にすると、上限の 65,536 セルになります。数式セル、空白でない値、スピル先のセルは含まれ、書式だけの空白セルは含まれません。`ws.get_invalid_cells()` も同じページングの規則です。

寸法のメソッドは、96 DPI の画面モデルに `GeometryMode.DISPLAY` を、DPI に依存しないページ分割モデルに `GeometryMode.PRINT` を使います。`ws.get_display_text()` と `wb.format_value()` は、値が書式で表現できる範囲を超える場合に `########` とともに `DisplayStatus.OVERFLOW` を、書式コードが不正な場合に `DisplayStatus.INVALID_FORMAT` を返します。不正な書式は標準の表示にフォールバックします。

`formulon.get_image_info(data)` は、ワークブックを変更せずに PNG、JPEG、GIF、BMP の寸法を読み取ります。`ws.list_drawings()` はアンカー付きオブジェクトを `Drawing` ハンドルとして文書順に返します。`picture.get_properties()` は画像のバイト列をコピーし、`ws.add_picture()` は既存の描画内容を保ち、`ws.remove_drawing()` は画像、グラフ、図形、スライサーのフレームを削除して、ほかのオブジェクトが参照していなければメディアも解放します。スレッドコメントのメソッドは返信を含み、ユーザーのリストは `wb.list_people()` などで管理します。コメントやメンションが参照しているユーザーの削除は失敗します。

AutoFilter の条件は、行の表示状態とは別に保存されます。一致するセルは `ws.evaluate_auto_filter()` で調べ、非表示の行は `ws.apply_auto_filter()` で更新します。`ws.clear_auto_filter()` は AutoFilter の範囲を残したまま条件を削除します。`ws.validate_value()` は提案された値を保存せずに検証し、`ws.get_invalid_cells()` は既存の違反を列挙します。

`ws.get_pagination()` は `Pagination` を返します。`page_count`、`print_area`、`row_breaks`、`column_breaks`、`paper`、`margins`、`printable`、`scale`、`page_order`、`print_titles`、`pages`、`row_break_manual`、`column_break_manual` を持ちます。`paper` はポイント単位の寸法、向き、保存された用紙コードが既知だったかどうかを報告します。`pages` は物理ページを印刷順に並べます。印刷範囲が宣言されていない場合、`print_area` は空のままで、ページ分割は使用範囲にフォールバックします（`ws.get_print_area()` は `None` を返します）。手動改ページのリストは、改ページのリストと並行します。

`ws.set_formula()` は、不正な数式テキストを `StatusCode.PARSER_UNEXPECTED_TOKEN` で拒否し、以前の数式とキャッシュ値を変更しません。XLSX や XLSB ファイルにすでに保存されている不正な数式は読み込みでき、`recalc()` の後のセルの値は `#NAME?` になります。ワンショットの `formulon.evaluate_formula()` はアドホックな経路を取り、不正な入力に対して `#NAME?` を値として返します。

`ws.list_cells(range=None)` は、値を持つセルを行優先の順に `Cell` レコードで列挙します。対象は数式セル、空でない値、スピル先のセルで、書式だけの空白セルは含みません。`ws.get_cells_in_range()` と違い、カーソルと上限はありません。詳しくは [ワークブック操作](/ja/workbook/operations) の「範囲を調べる」を参照してください。

## 保存時の診断

`wb.save_with_diagnostics(format=...)` は、保存した `bytes` と、ライターが観測した損失・保留機能のカウンターを持つ `SaveDiagnostics` を返します。`wb.get_diagnostics()` は、ワークブックの読み込み時に記録したカウンターを持つ `ReadDiagnostics` を返します。カウンターの対象範囲は限定的です。すべてゼロでも、文書化された損失が起きていないことを意味するだけで、パッケージをバイト単位で比較したことや、診断イベントがログに出ていないことまでは意味しません。

| 結果 | フィールド | 意味 |
| --- | --- | --- |
| `SaveDiagnostics` | `downgraded_formula_count` | キャッシュ値のリテラルとして出力した数式セル。XLSX では常にゼロ。 |
|  | `deferred_feature_count` | レコードに落とし込めなかったシート機能。XLSX では常にゼロ。 |
|  | `dropped_part_count` | どちらのライターでも破棄したパススルーパーツ。 |
|  | `dropped_relationship_count` | 参照先パーツを破棄したために破棄したリレーションシップ。`dropped_part_count` と同じ損失を指す場合があります。 |
|  | `renumbered_part_count` | ライターが割り当てたパーツ ID で出力したテーブル。XLSB では常にゼロ。 |
| `ReadDiagnostics` | `undecoded_formula_count` | デコードできなかった保存済み数式。XLSB のみ。 |
|  | `undecoded_defined_name_count` | デコードできずに読み飛ばした定義名。XLSB のみ。 |
|  | `undecoded_part_count` | コンテンツタイプを解決できなかった XLSB のパッケージパーツ。 |
|  | `skipped_feature_count` | 参照が使えず読み飛ばした OOXML の表示オーバーレイ項目。 |
|  | `unknown_content_type_count` | コンテンツタイプを認識できなかった OOXML のワークブックパーツ。 |

```python
from formulon import Workbook, WorkbookFormat

with Workbook.create_default() as wb:
    saved = wb.save_with_diagnostics(format=WorkbookFormat.XLSB)
    print(len(saved.bytes), saved.downgraded_formula_count)
    with Workbook.load(saved.bytes) as loaded:
        print(loaded.get_diagnostics().undecoded_formula_count)
```

`dropped_part_count` と `dropped_relationship_count` は 1 つのパーツの破棄で両方が増えることがあります。失われたオブジェクトの総数として足し合わせないでください。

`wb.save(dest=None, *, format=None)` は、`dest` を省略するとアーカイブを `bytes` で返します。`dest` にパスまたはバイナリストリームを渡すとそこにバイト列を書き込み、戻り値は `None` です。`format` を省略した場合、拡張子が `.xlsb`（大文字小文字は区別しません）のパスは XLSB、それ以外の保存先（ストリームや `dest` なしを含む）は XLSX で書きます。拡張子が決めるのは入れ物の形式だけです。明示した `format` が `.xlsx` または `.xlsb` の拡張子と食い違うと `InvalidArgumentError` になります。`wb.save_with_diagnostics(dest=None, *, format=None)` も同じ規則で、`dest` を渡した場合でも、書いたバイト列を `SaveDiagnostics.bytes` に常に返します。

## 時計の固定

ワークブックの時計を固定していないと、`NOW()`、`TODAY()`、ピボットの相対期間フィルターはホストの時計を読みます。再計算の中で結果をそろえたいとき、またホストをまたいで再現したいときは、ワークブックを 1 つのローカル日時に固定します。

```python
import datetime
from formulon import Workbook

with Workbook.create_default() as wb:
    wb.set_pinned_now(datetime.datetime(2026, 8, 19, 12, 0, 0))
    print(wb.get_pinned_now())  # 2026-08-19 12:00:00
    wb.recalc()
    wb.set_pinned_now(None)  # ホストの時計に戻す
```

`get_pinned_now()` は、タイムゾーンなしの `datetime.datetime` を返し、ワークブックがホストの時計に従っているときは `None` を返します。`set_pinned_now()` はタイムゾーンなしの `datetime.datetime` を要求し、`date` は `TypeError`、タイムゾーン付きの値は `ValueError` になります。`year` を 1900〜9999 として検証し、範囲外は `InvalidArgumentError` を送出します。秒未満は切り捨てます。値はタイムスタンプではなくローカルの時刻表示なので、タイムゾーンの解釈はありません。固定や解除をしてもキャッシュ済みの数式の値は再計算されないため、明示的に `recalc()` を呼んでください。固定はワークブックのモデル状態で、ファイルの状態ではありません。保存しても記録されず、読み込み直したワークブックは固定されていません。

## 値

`Value.to_python()` は、空白、数値、真偽値、テキストの値を Python の自然な型（`None`、`float`、`bool`、`str`）に変換します。エラー、配列、参照、ラムダの値は `Value` ラッパーのまま返すため、呼び出し側で `kind` とペイロードのフィールドを調べられます。

```python
import formulon
from formulon import ValueKind

value = ws.get_value("A1")
if value.kind is ValueKind.NUMBER:
    print(value.number)
elif value.kind is ValueKind.ERROR:
    print(value.error_code.display_name)
```

`Value` は生成時にペイロードを検証します。`kind` は `ValueKind` に変換され、その種類が取らないペイロードや、必要なペイロードの欠落は `ValueError`、型の違うペイロードは `TypeError` になります。したがって `Value(ValueKind.NUMBER)` と `Value(ValueKind.BLANK, text="a")` は失敗し、`bool` は数値として受け付けません。

Python の `Value` が持つのは `error_code` だけで、`error_text` フィールドはありません。Excel の表記（`#DIV/0!`、`#VALUE!` など）は `value.error_code.display_name` で取得します。`ExcelError.__str__` も同じ文字列です。表にない `ErrorCode` の値は `ValueError` になります。

## エラー処理 {#error-handling}

`FormulonError` はホスト側の失敗を表します。不正なバイト列、範囲外のインデックス、`ws.set_formula()` に渡した不正なテキスト、`close()` 後の使用、エンジン内部の失敗が該当します。`code`（`StatusCode`。たとえば `StatusCode.PARSER_UNEXPECTED_TOKEN`）、`message`、`context`（`key=value` の組。なければ空）を持ちます。専用のステータスを持つ失敗はサブクラスとして送出されるため、組み込みの例外でも捕捉できます。

| サブクラス | 兼ねる例外 | 送出される場面 |
| --- | --- | --- |
| `InvalidArgumentError` | `ValueError` | `StatusCode.INVALID_ARGUMENT`。空のワークブックのバイト列や不明なプロファイル ID など |
| `NotFoundError` | `KeyError` | 何にも一致しない名前やキー。削除したシートのハンドル、テーブル・ピボット・ルール・保護範囲の名前、`ws.chart()`・`ws.drawing()`・`ws.remove_drawing()` に渡した存在しない id を含む |
| `IndexOutOfRangeError` | `IndexError` | コレクションの末尾を超えたインデックス。シートのインデックスを含む |
| `WorkbookClosedError` | `ValueError` | 閉じたワークブックや、その `Sheet` ハンドル、オブジェクトのハンドルに対する呼び出し |

小数や、C ABI の整数幅に収まらない整数（負の行など）を渡すと、エンジンを呼ぶ前に `ValueError` を送出します。パックされる整数引数も同じ規則で範囲を検査します。Excel のセルエラーは例外ではなく値です。

```python
import formulon
from formulon import Workbook, ValueKind, FormulonError

try:
    with Workbook.load(blob) as wb:
        wb.recalc()
        v = wb[0].get_value("A1")
        if v.kind is ValueKind.ERROR:
            handle_cell_error(v)
except FormulonError as e:
    handle_host_failure(e)
```

## 次に読むもの

- [ワークブックの流れ](/ja/workbook/lifecycle) ─ 開く / 変更 / 再計算 / 保存
- [表示とレイアウト](/ja/workbook/presentation) ─ 表示文字列、テーマ、スタイル、寸法、ページ分割
- [フィルターと入力規則](/ja/workbook/filters-validation) ─ AutoFilter と候補値の検証
- [コメントと画像](/ja/workbook/comments-images) ─ スレッドコメント、人物、描画オブジェクト、画像
- [Python バッチ再計算](/ja/scenarios/python-batch) ─ エンドツーエンドのパイプライン
