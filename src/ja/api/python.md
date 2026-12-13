---
outline: [2, 3]
description: formulon Python パッケージのリファレンスです。Workbook と Sheet、Value、FormulonError、列挙型、各メソッドを説明します。
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# Python API

Python パッケージは、`formulon_capi.wasm` にコンパイルされた Formulon C ABI を呼ぶ Python 向けラッパーです。公開 wheel は `py3-none-any` 形式で、`pip` が実行環境に `wasmtime` をインストールします。

::: info 用語: py3-none-any wheel
Python ABI タグ・プラットフォームタグ・ネイティブコードのいずれも持たない wheel。互換する `wasmtime` wheel が利用できる CPython 3.10 以降で動作します。プラットフォーム依存部分は `wasmtime` が提供し、`formulon` 自体には含まれません。
:::

## トップレベル API

モジュール関数（`formulon.evaluate_formula`、`formulon.get_version`、`formulon.enum_name`、`formulon.set_log_min_level`、プロファイル・関数カタログ・`formulon.get_image_info` のヘルパー、`formulon.merge_function_metadata`）は、ワークブックとシートのメソッドと一緒に [関数とメソッド](#functions-and-methods) に載せています。`formulon.__version__` はインストール済みパッケージのバージョンです。

`set_log_min_level()` はプロセス全体に効きます。既定の `LogLevel.OFF` では何も出力せず、`WARN` 以下にすると 1 行 1 件の JSON を stderr に書きます。Python にはログの受け取り先を渡すコールバックはありません。

主な型は次のとおりです。

- ワークブックのハンドル `Workbook` とシートのハンドル `Sheet`
- Excel のセルエラーを表す `ExcelError`
- タグ付きの読み取りが返すレコード `Value` とその種類を表す enum `ValueKind`
- ホスト側の失敗を表す例外 `FormulonError`

プロセスが動かす WebAssembly インスタンスは 1 つです。呼び出しは直列化されるため、スレッドを使ってもワークブックの処理は並列になりません。インスタンスが広げたメモリはプロセスが生きている間は返却されず、アドレス空間は 32 ビットで、トラップが起きると開いているすべてのワークブックが使えなくなります（新しいプロセスで始め直してください）。並列に処理するときは `multiprocessing` を使い、プロセスごとに別のワークブックを持たせます。

`formulon.enum_name(table, value)` は序数に対応するメンバー名を返し（`enum_name(CfRuleType, 3)` は `'DATA_BAR'`）、該当がなければ `None` です。

パッケージは、ワークブックとシートのメソッドが使う enum とデータクラスのレコード（`RangeCell`、`Comment`、`ConditionalFormat`、`DataValidation`、`Pagination`、`PivotLayout`、`ThemeFonts` など。一覧は `formulon.__all__`）も公開します。

レコードを作成または置き換えるメソッドはデータクラスの `*Input` を受け取り（`ws.add_table(TableInput(...))`、`ws.add_chart(ChartInput(...))`、`ws.set_selection(SheetSelectionInput(...))`）、setter は getter が返すレコードも受け取ります。

enum は領域別に次のとおりです。

| 分野 | enum |
| --- | --- |
| 値とステータス | `ColorKind`、`ParseErrorCode`（構文エラーの `parse_error.code`）、`ErrorCode`（`NULL = 0`、`DIV0 = 1`、… `UNKNOWN = 16`。`ErrorCode.DIV0.display_name` は `#DIV/0!`）、`StatusCode`（`FormulonError` の `code`） |
| 寸法と表示 | `GeometryMode`（`DISPLAY = 0`、`PRINT = 1`）、`DisplayStatus`（`OK = 0`、`OVERFLOW = 1`、`INVALID_FORMAT = 2`） |
| AutoFilter | `FilterKind`、`ComparisonOperator`（条件付き書式・入力規則と共通）、`DynamicFilterType`、`SortBy`、`SortMethod`、`DateTimeGrouping` |
| 入力規則 | `ValidationErrorStyle`（`STOP = 0`、`WARNING = 1`、`INFORMATION = 2`） |
| 条件付き書式 | `CfRuleType`、`DatePeriod`、`CfValueObjectType`、`IconSetName` |
| データの入力規則の種類 | `ValidationType` |
| テーブル・グラフ・スパークライン | `TableTotalsRowFunction`、`TableStyleElementType`、`ChartLegendPosition`、`ChartTickLabelPosition`、`ChartDomain`、`ChartPointState`、`BlanksAs` |
| ページ設定とテキスト | `PageOrder`、`PaperSize`（用紙コードの名前付き定数。フィールドは `int` のまま）、`PhoneticType`、`PhoneticAlignment`、`WidthPlatform`、`FontScheme`、`FunctionAvailability` |
| テーマとスタイル | `ColorContext`、`ColorResolution`、`ThemeSource`、`EffectiveStyleSource` |
| 画像と描画 | `ImageFormat`、`DrawingObjectKind`、`AnchorKind`、`AnchorEditAs` |
| ピボットテーブル | `PivotAxis`、`PivotAggregation`、`PivotShowValuesAs`、`PivotFilterKind`、`PivotDatePeriod`、`PivotCalendar`、`PivotSortOrder`、`PivotReportLayout`、`PivotCellKind`、`PivotCellExpansion` |
| テキスト照合 | `CollationStrength`（`COMPARE = 0`、`DYNAMIC = 1`、`CLASSIC_EXACT = 2`） |
| ワークブック状態 | `CalcMode`（`AUTO` は読み取りや保存の前に再計算待ちのセルを計算し、`MANUAL` は `recalc()` のときだけ計算し、`AUTO_NO_TABLE` はデータテーブルを除いた `AUTO`）、`CompatibilityVersion`、`RefMode`、`SheetVisibility`、`WorkbookFormat`、`ExternalLinkKind` |
| ログ | `LogLevel`（`DEBUG = 0`、`INFO = 1`、`WARN = 2`、`ERROR = 3`、`OFF = 4`） |

関数カタログは責務ごとに分かれています。`formulon.get_function_metadata(name)` が返すのは構造情報（正規名、引数の個数、利用可否）だけで、人間向けのシグネチャと説明は `None` です。Excel での表示名と数式テキストにはプロファイル指定のヘルパーを使い、翻訳済みの説明には、ホストが持つ BCP-47 の UI ロケールとともに `formulon.merge_function_metadata()` を使います。

## Workbook クラス

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_formula("A1", "=SUM(1,2,3)")
    print(ws["A1"])  # 6.0
```

`create_default()` は Calibri 11 を含む通常の 1 シートワークブックを作成します。

`create_for_profile(profile_id)` は選択したプロファイルを記録し、新規ワークブックの既定値として次を適用します。

- 本文用フォントと必要なロケールのふりがな用フォント
- ローカライズされた `Normal` スタイルと最初のシート名
- セル XF の配置
- ふりがな設定
- ページ余白
- Mac の行の高さと基本列幅

テーマパーツは書き込まないため、作成直後のワークブックは既定の Office テーマを使うものとして読まれます。Windows のプロファイルでは、新しいワークブックは表示倍率 100% で標準フォントが取る既定の行の高さを明示し、列の寸法はエンジンの既定値です。

`Workbook.load(source)` は `bytes`・`bytearray`・`memoryview`、ファイルパス（`str` または `os.PathLike`）、バイナリストリームを受け取り、`.xlsx` か `.xlsb` かをバイト列から判別します。`profile_id=` を渡すと、数式を再計算待ちにせずにプロファイルを指定して読み込みます。

| 条件 | 結果 |
| --- | --- |
| `Workbook.load` への空の入力 | `InvalidArgumentError` |
| ワークブックのパッケージではないバイト列 | `InvalidFileError` |
| `Workbook()` を直接呼ぶ | `TypeError` |

## シート {#sheets-and-handles}

ワークブック全体の操作は `Workbook` に、1 枚のシートを対象にする操作は `Sheet` ハンドルにあります。

下の一覧に出てくる名前は、どれも呼び出し先のオブジェクトで始まります。

| 接頭辞 | オブジェクト |
| --- | --- |
| `formulon.` | モジュール関数 |
| `Workbook.` | ファクトリ |
| `wb.` | `Workbook` のインスタンスメソッド |
| `ws.` | `Sheet` のインスタンスメソッド |
| `table.`、`pivot.`、`cache.`、`drawing.`、`picture.`、`chart.`、`shape.`、`slicer.` | ハンドルクラス |

ハンドルクラス（`Sheet`、`Table`、`Pivot`、`PivotCache`、`Chart`、`Picture`、`Shape`、`Slicer`、および `ws.ooxml` と `wb.ooxml` の `SheetOoxml` と `WorkbookOoxml`）は直接構築できません。ワークブックからだけ取得でき（`wb.sheet(...)`、`ws.table(...)` など）、コンストラクターを直接呼ぶと `TypeError` になります。

`Workbook` とすべてのハンドルクラスは、`copy.copy`、`copy.deepcopy`、pickle も `TypeError: Workbook cannot be copied; use Workbook.load(wb.save())` で拒否します。独立したコピーはこの呼び出しで作ります。

| オブジェクト | 取得方法 | 担当する操作 |
| --- | --- | --- |
| `formulon`（モジュール） | `import formulon` | 数式 1 つの評価、バージョンとログ、関数カタログ、プロファイルのヘルパー、テキスト比較、画像情報 |
| `wb`（`Workbook`） | `Workbook.create_default()`、`create_empty()`、`create_for_profile(id)`、`load(source)` | 保存、再計算と計算設定、プロファイル、シート管理、定義名、テーブル、セルスタイル、テーマ、ユーザー、ピボットキャッシュ。`wb.ooxml` は [パーツ単位のメンバー](#ooxml) を持つ |
| `ws`（`Sheet`） | `wb[key]`、`wb.sheet(key)`、`wb.list_sheets()`、`wb.add_sheet(name=None)`、`wb.copy_sheet(...)`、`wb.active_sheet()`、`for ws in wb` | セルと数式、セルの書式、タブの色、評価、構造編集、行と列、表示、印刷設定、結合、コメント、入力規則、条件付き書式、描画・グラフ・ピボットテーブルの取得と `add_*` / `remove_*` / `list_*` |
| `table`、`pivot`、`cache`、`drawing`、`picture`、`chart`、`shape`、`slicer` | `wb.table(ref)`、`ws.pivot(ref)`、`wb.pivot_cache(id)`、`ws.drawing(id)`、`ws.picture(id)`、`ws.chart(id)`、`ws.shape(id)`、`ws.slicer(id)`、各 `list_*`、各 `add_*` が返すオブジェクト | 1 つのテーブル、ピボット、ピボットキャッシュ、描画オブジェクトに対する操作すべて。[ハンドルクラス](#handle-classes) を参照 |

シートの操作はシート引数を取りません。行と列は 0 始まりです。セルを引数に取るメソッドは、`(row, col)` と A1 文字列のどちらでも受け取ります。

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]  # by index; wb["Sheet1"] and wb.sheet("Sheet1") also work
    ws.set_value("A1", 2)
    ws.set_value("A2", 3)
    ws.set_formula("A3", "=SUM(A1:A2)")
    print(ws["A3"], ws[2, 0], ws.name, ws.index)  # 5.0 5.0 Sheet1 0
    print(wb["sheet1"] is ws)  # True
```

### シートの取得

`wb[key]` と `wb.sheet(key)` は、シート名（[名前と同じ規則](/ja/workbook/names-links)で解決）、0 始まりのインデックス、`Sheet` のいずれかを受け取ります。

| 式 | 結果 |
| --- | --- |
| `len(wb)` | シート数 |
| `ref in wb` | シートの有無 |
| ワークブックの反復 | シート順のハンドル |

ワークブックはシートごとにハンドルを 1 つだけ保持するため、`wb[0] is wb["Sheet1"]` が成り立ちます。ハンドルは `add_sheet`、`copy_sheet`、`Sheet.move`、`Sheet.rename`、`remove_sheet` の後も同じシートを指し続けます。`remove_sheet` の後は、そのハンドルのすべての操作が `NotFoundError` を送出し、`close()` の後はすべての操作が `WorkbookClosedError` を送出します。

`ws["A1"]` と `ws[row, col]` はセルのネイティブ値を返し、`ws["A1"] = value` と `ws[row, col] = value` は `set_value` と同じ規則で書き込みます。範囲のキー（`ws["A1:B2"]`）はブロックを行のリストとして読み書きします。整数やスライスのキーは `TypeError` です。

### 名前の比較

名前付きのコレクションはすべて、シート名と同じく Unicode の単純なケースフォールディングで名前を比較します。対象は次のとおりです。

- 定義名
- テーブルとテーブルスタイル
- セルスタイル
- 保護範囲
- ピボットとスライサー
- 人物
- GUID の ID

`Budget` と `BUDGET` は衝突し（`AlreadyExistsError`）、`=ä` は名前 `Ä` に解決され、構造化参照とテーブルの列名も同じ規則で比較されます。GUID の ID は大文字小文字のどちらでも受け付け、大文字で保存します。

### A1 アドレスとブロックの読み書き {#a1}

セルを引数に取るメソッドは、`(row, col)` の組の代わりに A1 文字列 1 つも受け取ります（`ws.set_number("A1", 5)`、`ws.evaluate_cf_formula("B2", "A1", "=TRUE")`）。セルの組を 2 つ取るメソッドは、両方を座標で渡すか両方を A1 で渡すかのどちらかで、混在させると `TypeError` になります。

座標は位置引数だけで受け付け、`row=` と `col=` は使えません。その後ろの引数はキーワードで渡せます（`ws.set_value("A1", value=1)`）。

矩形の引数は `CellRect` に加えて `"A1:B2"` も受け取ります。

レコードは、セルや範囲を持つ位置のどこでも A1 文字列を受け取ります（`PivotInput.anchor="E1"`、入力規則や条件付き書式の範囲、印刷範囲）。範囲のリストを期待する位置には文字列 1 つを渡せます。

| 入力 | 結果 |
| --- | --- |
| シート名の接頭辞が付いた文字列、1 セルを期待する位置の範囲、アドレスではない文字列（`"Sheet1!A1"`、`"A1:B2"`、`""`） | `InvalidArgumentError` |
| `CellRect` でも A1 文字列でもない矩形の引数 | `TypeError`（`Sheet.get_values range must be a CellRect or an A1 string`） |
| 宣言より多い位置引数 | `TypeError`（`formulon: takes at most 2 positional arguments with cells as A1 strings`） |

ブロックは次のメソッドで読み書きします。

| メソッド | 動作 |
| --- | --- |
| `ws.get_values(range)` | ブロックの行をネイティブ値のリストのリストで返します。空のセルは `None`、スピルした値も含みます。`get_values` で 4,194,304 セルを超える範囲を読むと `SecurityError` です。 |
| `ws.get_typed_values(range)` | 同じブロックをタグ付きの `Value` で返します。 |
| `ws.set_values(a1, values)`（または `set_values(row, col, values)`） | 長方形の行の並びを `set_value` と同じ規則で書き込みます。先頭が `=` の文字列の扱いは [数式とテキスト](#formulas-text) にあります。 |
| `ws.list_cells(range=None)` | 値を持つセルだけを `RangeCell` レコード（`row`、`col`、`formula`、`value`（ネイティブ値）、`kind`）で返します。 |
| `ws.get_used_range()` | 値か数式を持つセルの外接矩形 `CellRect` を返します（なければ `None`）。 |
| `ws.iter_rows(range=None)` | 範囲（既定は使用範囲）の行をネイティブ値のリストとして順に返します。 |

`set_values` は、最初のセルを書く前に、すべての要素と形を検証します。エンジン自身が途中で拒否した書き込みでは、それまでに書いたセルが残ります。

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [[1, "x"], [True, None]])
    print(ws.get_values("A1:B2"))
    # [[1.0, 'x'], [True, None]]
```

### 数式とテキスト {#formulas-text}

`set_value`、`set_values`、`ws[...] =` に渡した `=` で始まる文字列は、`set_formula` と同じ経路・同じ失敗で数式として入力されます。`=` だけの文字列は構文エラーで、`+`、`-`、`@`、全角の `＝` で始まる文字列は通常のテキストです。信頼できない文字列は `ws.set_text(cell, text)` に渡します。常にテキストとして保存します。

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = "=1+1"  # formula
    ws.set_text("A2", "=1+1")  # the text "=1+1"
    print(ws["A1"], ws["A2"])  # 2.0 =1+1
```

### 日付 {#dates}

`ws.set_value(cell, value)` は `datetime.date`、`datetime.datetime`（naive はローカルの時刻表示として読みます）、`datetime.time` を受け取り、ワークブックの日付システムに従ってシリアル値として保存します。表示形式が標準のセルには日付の書式（日付、日時、時刻）も付きます。

`ws.get_date(cell)` は数値のセルを、シリアル値の暦のフィールドを持つ naive な `datetime.datetime` として読み戻し、空のセルは `None`、数値でないセルは `InvalidArgumentError` です。日付を入れたセルを `ws[...]` で読むと、シリアル値の `float` が返ります。

`wb.set_pinned_now`、`evaluate_cf_range(today=)`、`set_field_date_group` のグループ境界、ピボットキャッシュの値設定も naive な `datetime` と `date` を同じように受け取り（タイムゾーン付きの `datetime` はどのスロットでも `ValueError`）、日時の読み取りは naive な `datetime` を返します。

```python run [Python]
import datetime
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = datetime.datetime(2026, 1, 2, 12, 30)
    print(ws["A1"])  # 46024.520833333336
    print(ws.get_date("A1"))  # 2026-01-02 12:30:00
```

### 色 {#colors}

色の入力は `ColorInput` で、`"#RRGGBB"` または `"#AARRGGBB"` の文字列か `Color` です。読み取りは `kind`（`ColorKind`）、`argb`（AARRGGBB の整数）、`theme`、`tint`、`indexed` を持つ `Color` を返し、テーマ色やインデックス色は `wb.resolve_color` で実色にします。`ws.get_tab_color()` はタブの `Color` か `None` を返し、`ws.set_tab_color(color)` は `ColorInput` を受け取り、`None` で色を外します。

```python run [Python]
from formulon import Workbook, ColorKind

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.update_cell_format("A1", fill={"foreground": "#FFF2CC"}, font={"color": "#C00000"})
    ws.set_tab_color("#FF0000")
    print(ws.get_tab_color().kind is ColorKind.RGB)  # True
```

### 再計算と読み取り {#dirty}

`CalcMode.AUTO`（既定）では、値の読み取り（`get_value`、`ws[...]`、`get_values`、`get_typed_value`、`list_cells`、`get_display_text`）と `save` が、編集で再計算待ちになったセルを先に計算します。そのため書き込みの後の読み取りは、`recalc()` を呼ばなくても新しい値を返します。`CalcMode.MANUAL` では `recalc()` までは何も計算せず、読み取りはキャッシュ値を返します（なければ `None`）。`wb.recalc()` は再計算待ちのセルを今すぐ計算し、`wb.has_dirty_cells()` は再計算待ちのセルがあれば `True` です。

読み込んだファイルのすべての数式が再計算待ちになるのは、Excel が開くときに再計算するファイル、つまり `fullCalcOnLoad` を設定しているか現在の `calcId` を持たず、Manual モードでないファイルだけです。この場合、最初の読み取りか `save` で再計算されます。

それ以外のファイルは保存された値のまま開き、再計算待ちになるのはファイルが再計算の印を付けた数式とキャッシュ値のない数式だけです。Manual モードで保存されたファイルは Manual モードのまま開きます（[ファイルに保存された値を読む](/ja/workbook/recalculation#reading-the-values-stored-in-a-file)）。

`wb.recalc_full()` は、計算モードにかかわらず、再計算待ちかどうかに関係なくすべての数式を計算し直します。

再計算待ちで読み込まれるファイルの値を読むには、`load` の直後に `wb.set_calc_mode(CalcMode.MANUAL)` を呼び、変更せずに保存するには `wb.set_calc_on_save(False)` も呼びます。

`NOW()` のような揮発性関数は、変更や `recalc()` が再計算したときに評価し直され、読み取りのたびには評価されません。`recalc_viewport` は表示中のセルを計算しますが、再計算待ちのフラグは下げません。

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_value("A1", 1)
    ws.set_formula("B1", "A1+1")
    print(wb.has_dirty_cells())  # True
    print(ws["B1"])  # 2.0
    print(wb.has_dirty_cells())  # False
```

### 部分更新、列挙、名前による指定 {#patches}

部分更新は、既定値が `UNCHANGED` のキーワード専用引数で行います。省略した引数は値を保ち、`None` は消去できるものを消去します。この形のメソッドは次のとおりです。

- `ws.update_view`、`ws.update_cell_format`、`ws.update_page_setup`、`ws.update_page_margins`、`ws.update_print_options`、`ws.update_header_footer`、`ws.update_format_defaults`
- `wb.update_iterative`、`wb.update_table_style_defaults`
- `pivot.update_field`、`pivot.update_field_item`、`pivot.update_options`、`pivot.update_style_options`、`cache.update_options`
- `chart.update_legend`、`chart.update_display`、`table.update`
- `ws.update_sparkline_group`、`ws.update_protected_range`、`shape.update`、`slicer.update`

`font` や `fill` のようなグループ引数は、パッチのマッピングか、対応する getter が返すレコードです。未知のキーは `TypeError` になります。背景の規則は [API の規約](/ja/api/conventions) にあります。

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.update_view(zoom_pct=125, show_grid_lines=False, freeze_cols=2)
    ws.update_view(freeze_rows=1)
    view = ws.get_view()
    print(view.zoom_pct, view.show_grid_lines, view.freeze_rows, view.freeze_cols)  # 125 False 1 2
```

コレクションは `list_*` メソッド 1 つで読み、毎回新しいリストを返します。`list_fonts()`、`list_fills()`、`list_borders()`、`list_cell_xfs()`、`list_cell_style_xfs()`、`list_dxfs()`、`ws.list_pivots()`（ハンドル）、`pivot.list_field_items(field)`、`cache.list_fields()`、`cache.list_field_shared_items(field)`、`ws.list_cells()` です。件数とインデックスの組はなく、残るのは `cache.get_record_count` だけです。

テーブル、ピボット、条件付き書式のルール、保護範囲は、番号でも名前でも指定できます。`ws.remove_pivot("Pivot1")`、`ws.remove_table("Sales")` のように書きます。テーブルは `display_name`、条件付き書式のルールは id で照合します。数字に見える文字列も名前として扱い、`bool` は `TypeError` です。最初に一致したものが使われ、一致がなければ `NotFoundError`、範囲外の番号は `IndexOutOfRangeError` です。

## プロファイルのヘルパー

プロファイルと数式テキストのヘルパーは、ワークブックに依存しないモジュール関数で、完全なプロファイル ID を受け取ります。

```python run [Python]
import formulon

profile = "mac-365-de_DE"
shown = formulon.localize_formula("=SUM(1.5,TRUE)", profile)
stored = formulon.canonicalize_formula(shown, profile)
facts = formulon.get_locale_facts(profile)
print(shown, stored, facts.decimal_separator, facts.true_name)  # =SUMME(1,5;WAHR) =SUM(1.5,TRUE) , WAHR
```

`localize_function_name()` / `canonicalize_function_name()` は 1 つの関数名を変換します。

`localize_formula()` は関数名、リスト / 配列区切り、小数点、真偽値名、エラー名を変換し、文字列、外部修飾子、構造化参照の角括弧を保持し、シート名の修飾子にはプロファイルの表示の規則で引用符を付け直します。キーワード引数 `r1c1=True`、`base_row=`、`base_col=`（`wb.parse_reference()` と同じ引数）を渡すと、参照をプロファイルの R1C1 形式で書きます（[R1C1 形式の参照](/ja/workbook/language#r1c1)）。

`canonicalize_formula()` はこの変換を戻し、保存用の英語の規則で引用符を付け、`r1c1=True` を付けると R1C1 形式を A1 形式に戻します。

これらのヘルパーは数値のロケールコードではなく完全なプロファイル ID を使い、数式の設定は行いませんが、先に文法を検査します。解析できない数式は `FormulaSyntaxError` を送出し、`parse_error` の UTF-16 オフセットは渡したテキストを指します。

プロファイルのカタログは 28 個です。ロケール情報は、すべての `mac-*` と `win-365-ja_JP` で実測値、残り 13 個の Windows プロファイルでは推定値を使います。`LocaleFacts.collation_measured` は別のフラグで、`mac-*` プロファイルだけが true です。

ワークブック自体のプロファイルは `wb.get_profile_id()` と `wb.set_profile_id(id)` で読み取り・設定します。`ProfileId` 型が 28 個の ID を列挙します。

`formulon.compare_text(a, b, strength, profile_id)` は `-1`、`0`、`1` のいずれかを返します。`formulon.get_collation_classes(values, strength, profile_id)` は `CollationClasses(class_ids, class_count)` を返します。ID は `Value` ごとに 1 つの連番で、SORT の昇順に並び、その呼び出しの中でだけ意味を持ちます。各 `CollationStrength` の畳み込みとクラスの規則は [テキスト照合](/ja/compatibility/text-collation) にあります。

```python run [Python]
import formulon
from formulon import CollationStrength, Value, ValueKind

profile = "mac-365-en_US"
order = formulon.compare_text("a", "b", CollationStrength.COMPARE, profile)
values = [Value(kind=ValueKind.TEXT, text="A"), Value(kind=ValueKind.TEXT, text="a")]
classes = formulon.get_collation_classes(values, CollationStrength.DYNAMIC, profile)
print(order, classes.class_ids, classes.class_count)  # -1 [0, 0] 1
```

## 関数とメソッド {#functions-and-methods}

パッケージの Python ソース（`formulon/__init__.py`、`_workbook.py`、`_sheet.py`、`_table.py`、`_pivot.py`、`_pivot_cache.py`、`_drawing.py`、`_metadata.py`）から生成した一覧です。シグネチャは型注釈付きの `def` から、説明は docstring から取得しています。

| 名前の接頭辞 | 意味 |
| --- | --- |
| `formulon.` | モジュール関数 |
| `Workbook.` | クラスメソッドまたは静的メソッド |
| `wb.` | `Workbook` のインスタンスメソッド |
| `ws.` | `Sheet` のインスタンスメソッド |
| `table.`、`pivot.`、`cache.`、`drawing.`、`picture.`、`chart.`、`shape.`、`slicer.` | それぞれのハンドルクラスのメンバー |

`closed`、`workbook`、`index`、`name` はプロパティです。

オーバーロードのある関数は、オーバーロードごとに 1 行ずつ載せています。説明列は docstring の最初の 1 文です。オーバーロードや setter に固有の docstring がなければ、そのオーバーロードか対応する getter の説明を使います。`wb.ooxml` と `ws.ooxml` のメンバーは [パーツ単位のメンバー](#ooxml) にあります。`Workbook` はコンテキストマネージャーでもあり、`with` ブロックを抜けると `close()` が呼ばれます。

各節のメソッドの表の下にある 2 つ目の表は、その節に属するエクスポートされた型の一覧です。データクラス、`TypedDict`、列挙型、例外クラス、型エイリアス、定数を載せています。`__all__` の各名前を定義しているモジュールから読み取ります。

行を開くと、レコードのフィールドが型注釈、既定値、直前の `#:` コメントとともに表示され、列挙型ならメンバーとその値が表示されます。非公開の基底クラスを継承するデータクラスは、基底クラスのフィールドを先に並べます。`Workbook`、`Sheet` と各ハンドルクラスにも行がありますが、メンバーは上のメソッドの表に載っています。どの節にも属さない型は [共通の型](#common-types) にあります。

::: info 参照元
この一覧は、ドキュメント対象 {{ reference.version }} のコアソースから生成しています。<a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">取得元のコミット</a>を固定し、WASM・Python・C の宣言を同じリビジョンで照合しています。デモは公開済みパッケージを使い、実行バージョンを別に表示します。
:::

### ライブラリ、診断、ログ {#library}

<ApiReferenceTable surface="python" family="library" />

<ApiReferenceTable surface="python" family="library" kind="types" />

### ワークブックのライフサイクルと入出力 {#lifecycle}

<ApiReferenceTable surface="python" family="lifecycle" />

<ApiReferenceTable surface="python" family="lifecycle" kind="types" />

### シートと構造 {#sheets}

<ApiReferenceTable surface="python" family="sheets" />

<ApiReferenceTable surface="python" family="sheets" kind="types" />

### セル {#cells}

<ApiReferenceTable surface="python" family="cells" />

<ApiReferenceTable surface="python" family="cells" kind="types" />

### 再計算 {#calculation}

<ApiReferenceTable surface="python" family="calculation" />

<ApiReferenceTable surface="python" family="calculation" kind="types" />

### ホスト関数 {#host-functions}

<ApiReferenceTable surface="python" family="host-functions" />

<ApiReferenceTable surface="python" family="host-functions" kind="types" />

### 読み取り専用の評価 {#evaluation}

<ApiReferenceTable surface="python" family="evaluation" />

### プロファイル、ロケール、テキスト {#profiles}

<ApiReferenceTable surface="python" family="profiles" />

<ApiReferenceTable surface="python" family="profiles" kind="types" />

### 定義名 {#names}

<ApiReferenceTable surface="python" family="names" />

<ApiReferenceTable surface="python" family="names" kind="types" />

### テーブル {#tables}

<ApiReferenceTable surface="python" family="tables" />

<ApiReferenceTable surface="python" family="tables" kind="types" />

### 依存関係、スピル、外部リンク {#dependencies}

<ApiReferenceTable surface="python" family="dependencies" />

<ApiReferenceTable surface="python" family="dependencies" kind="types" />

### シートの表示と保護 {#view}

<ApiReferenceTable surface="python" family="view" />

<ApiReferenceTable surface="python" family="view" kind="types" />

### 行、列、ジオメトリ {#rows-columns}

<ApiReferenceTable surface="python" family="rows-columns" />

<ApiReferenceTable surface="python" family="rows-columns" kind="types" />

### 表示テキスト {#display}

<ApiReferenceTable surface="python" family="display" />

<ApiReferenceTable surface="python" family="display" kind="types" />

### スタイル {#styles}

<ApiReferenceTable surface="python" family="styles" />

<ApiReferenceTable surface="python" family="styles" kind="types" />

### テーマと色 {#themes}

<ApiReferenceTable surface="python" family="themes" />

<ApiReferenceTable surface="python" family="themes" kind="types" />

### セルの結合 {#merges}

<ApiReferenceTable surface="python" family="merges" />

### コメントとハイパーリンク {#comments-links}

<ApiReferenceTable surface="python" family="comments-links" />

<ApiReferenceTable surface="python" family="comments-links" kind="types" />

### スレッド形式のコメントと人物 {#threaded-comments}

<ApiReferenceTable surface="python" family="threaded-comments" />

<ApiReferenceTable surface="python" family="threaded-comments" kind="types" />

### オートフィルター {#filters}

<ApiReferenceTable surface="python" family="filters" />

<ApiReferenceTable surface="python" family="filters" kind="types" />

### データの入力規則 {#validation}

<ApiReferenceTable surface="python" family="validation" />

<ApiReferenceTable surface="python" family="validation" kind="types" />

### 条件付き書式 {#conditional-formats}

<ApiReferenceTable surface="python" family="conditional-formats" />

<ApiReferenceTable surface="python" family="conditional-formats" kind="types" />

### 画像と描画オブジェクト {#images}

<ApiReferenceTable surface="python" family="images" />

<ApiReferenceTable surface="python" family="images" kind="types" />

### グラフ {#charts}

<ApiReferenceTable surface="python" family="charts" />

<ApiReferenceTable surface="python" family="charts" kind="types" />

### 印刷設定とページ分割 {#print}

<ApiReferenceTable surface="python" family="print" />

<ApiReferenceTable surface="python" family="print" kind="types" />

### ピボットテーブル {#pivots}

<ApiReferenceTable surface="python" family="pivots" />

<ApiReferenceTable surface="python" family="pivots" kind="types" />

### ピボットキャッシュ {#pivot-caches}

<ApiReferenceTable surface="python" family="pivot-caches" />

<ApiReferenceTable surface="python" family="pivot-caches" kind="types" />

### パーツ単位のメンバー {#ooxml}

`wb.ooxml` と `ws.ooxml` には、ファイルのパーツを直接読み書きするメンバーを置いています。日常の書式設定には要りません。`ws.update_cell_format(range, ...)` と `ws.get_cell_format(cell)` を使い、列や行全体には `update_cell_format("B:B", ...)` を使います。

- `wb.ooxml` は、インデックスで指すスタイルレコードの表（`list_fonts`、`list_fills`、`list_borders`、`list_cell_xfs`、`list_dxfs`、`get_font`、`add_font`、`add_number_format`、`get_number_format`、`list_cell_style_xfs`、`add_cell_style_xf`、`add_cell_xf`）とパススルーパーツ（`list_passthroughs`、`has_passthrough`）を持ちます。名前付きスタイルは `wb` 自身にあります（`list_cell_styles`、`get_cell_style`、`set_cell_style`、`remove_cell_style`）。
- `ws.ooxml` は、セル・行・列の XF インデックス（`get_cell_xf_index`、`list_cell_xf_indices`、`set_cell_xf_index`、`reset_cell_xf_index`、`get_row_xf_index`、`set_row_xf_index`、`get_column_xf_index`、`set_column_xf_index`、`set_range_xf_index`、`get_range_xf_bases`、`remap_range_xfs`）、セルの解決済みの書式（`get_effective_style(row, col)`）、保存されているワークシートの XML 断片（`get_auto_filter_xml`、`get_page_setup_xml`、`get_page_margins_xml`、`get_print_options_xml`、`get_header_footer_xml`、`get_sheet_pr_xml`。いずれも setter 付き）を持ちます。

<ApiReferenceTable surface="python" family="ooxml" />

<ApiReferenceTable surface="python" family="ooxml" kind="types" />

### ハンドルクラス {#handle-classes}

テーブル、ピボットテーブル、ピボットキャッシュ、描画オブジェクトは、他のオブジェクトが追加・削除されても自分の対象に付いたままのハンドルです。親には `add_*`、`remove_*`、`list_*` と取得用のメソッドが残り、`add_*` はどれもハンドルを返します。以下の名前は、そのクラスを普通に代入する変数名で始まります。`Picture`、`Chart`、`Shape`、`Slicer` は `Drawing` のメンバーも持ち、メンバーは `Drawing` の下に 1 度だけ載せています。

#### Table {#table-handle}

<ApiReferenceTable surface="python" family="table" />

<ApiReferenceTable surface="python" family="table" kind="types" />

#### Pivot {#pivot-handle}

<ApiReferenceTable surface="python" family="pivot" />

<ApiReferenceTable surface="python" family="pivot" kind="types" />

#### PivotCache {#pivot-cache-handle}

<ApiReferenceTable surface="python" family="pivot-cache" />

<ApiReferenceTable surface="python" family="pivot-cache" kind="types" />

#### Drawing {#drawing-handle}

<ApiReferenceTable surface="python" family="drawing" />

<ApiReferenceTable surface="python" family="drawing" kind="types" />

#### Picture {#picture-handle}

`Picture` は `Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="python" family="picture" />

<ApiReferenceTable surface="python" family="picture" kind="types" />

#### Chart {#chart-handle}

`Chart` は `Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="python" family="chart" />

<ApiReferenceTable surface="python" family="chart" kind="types" />

#### Shape {#shape-handle}

`Shape` は `Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="python" family="shape" />

<ApiReferenceTable surface="python" family="shape" kind="types" />

#### Slicer {#slicer-handle}

`Slicer` は `Drawing` のメンバーも持ちます。

<ApiReferenceTable surface="python" family="slicer" />

<ApiReferenceTable surface="python" family="slicer" kind="types" />

### エラーの型 {#error-types}

ステータスコード、エラークラス、構文エラーの位置、セルエラーの序数です。各ステータスの意味は [エラーモデル](/ja/compatibility/errors) にあります。

<ApiReferenceTable surface="python" family="errors" kind="types" />

### 共通の型 {#common-types}

複数の節で使う型です。値、セルのアドレスと矩形、シートの参照などがあります。

<ApiReferenceTable surface="python" family="common-types" kind="types" />

## メソッドの補足

### 名前付きスタイルとテーマフォント

`CellStyle` は `wb.set_cell_style()` と `wb.get_cell_style()` が使う名前付きスタイルのレコードです。フィールドは `name`、`style_xf_index`、`builtin_id`、`outline_level`、`hidden`、`custom_builtin` で、`name` は必須、ほかはデータクラスの既定値を使います。カスタムスタイルでは `builtin_id` を既定値（`None`）のままにします。`style_xf_index` が指すのはセルごとの XF テーブルではなく、名前付きスタイル用の XF テーブルです。

行と列のスタイル、`ws.ooxml.reset_cell_xf_index()` と `ws.ooxml.set_cell_xf_index(..., 0)` の違い、`ws.ooxml.get_range_xf_bases()` / `ws.ooxml.get_range_xf_bases_excluding(range, excluded)` → `ws.ooxml.remap_range_xfs(range, mapping)` による編集と、`ws.ooxml.snapshot_range_xfs()` / `ws.ooxml.restore_range_xfs()` による元に戻す用の記録は [書式とワークブック設定](/ja/workbook/styles) に従います。

`wb.get_theme_fonts()` はテーマの 4 つの書体を返し、`wb.get_theme_script_font(scheme=..., script=...)` / `wb.set_theme_script_font()` は 1 つのスクリプトのエントリを読み書きします。スクリプト別フォントの規則は [表示とレイアウト](/ja/workbook/presentation) にあります。

### 読み取り専用の評価

`ws.evaluate_formula(row, col, formula)` は数式を読み取り専用で評価してネイティブ値を返します（1×1 の結果ならスカラー、それ以外なら行のリスト）。`ws.evaluate_formula_array(row, col, formula)` は常に結果を行のリストで返し、`ws.evaluate_typed_formula(...)` と `ws.evaluate_typed_formula_array(...)` はタグ付きの `Value` を返します。`ws.evaluate_cf_formula(row, col, anchor_row, anchor_col, formula)` は条件付き書式の述語を評価して `bool` を返します。どれも座標の代わりに A1 文字列を受け取ります。

### 計算設定

`wb.get_iterative()` は `IterativeSettings(enabled, max_iterations, max_change)` を返します。`max_iterations` は `1..32767` でなければならず、それ以外は `InvalidArgumentError` になります。`wb.update_iterative(enabled=..., max_iterations=..., max_change=...)` はキーワード引数を受け取り、省略した引数は保存済みの値を保ちます。

`wb.set_calc_mode(mode)` は `CalcMode` を受け取ります。これはファイルに保存される設定です。`AUTO` は読み取りや保存の前に再計算待ちのセルを計算し、`MANUAL` は `recalc()` を呼んだときだけ計算します。`AUTO_NO_TABLE` は `AUTO` と同じですが、`wb.recalc_data_tables()` を呼ぶまでデータテーブルの結果を飛ばします。循環参照を含むワークブックでは、`AUTO` か `AUTO_NO_TABLE` での編集は戻る前に計算し、どちらかのモードを選んだときも計算します。詳しくは [循環参照を含むワークブックの計算](/ja/workbook/calculation-settings#cycle-calculation) を参照してください。`get_full_precision()`、`get_calc_on_save()`、`get_ref_mode()`、`get_date1904()` は対応する `<calcPr>` と `<workbookPr>` の設定を読み、それぞれ `set_` で始まる対の関数があります。そのほかの `<calcPr>` 属性は再保存しても保たれます。

`wb.get_compatibility_version()` と `wb.set_compatibility_version(version)` は、Excel の互換性バージョンを読み取り、設定します。値は `CompatibilityVersion` で、ファイルに保存されます。`LEN`、`MID`、`FIND`、`SEARCH`、`REPLACE` が文字単位で数えるか（新しいワークブックの `VERSION_2`）、UTF-16 単位で数えるか（`VERSION_1`。バージョンを持たないファイルから読み込んだワークブックもこれです）がこれで決まります。詳しくは[互換性バージョン](/ja/workbook/calculation-settings#compatibility-version)を参照してください。

`ws.is_cell_stale(row, col)`（A1 形式のアドレスも可）は、`MANUAL` または `AUTO_NO_TABLE` のもとで、数式セルの値が入力の変更より古いままかどうかを、再計算せずに返します。`AUTO` では常に `False` です。`ws.list_circular_references()` は、解決されていない循環参照に含まれるシート上のセルを、行優先の順に `CellAddress` で返します。`AUTO` では先に計算し、反復計算が有効な間は何も返しません。読み込んだワークブックは、再計算の前から循環を返します。詳しくは[再計算](/ja/workbook/calculation-settings#circular-references)を参照してください。

### ワークブックの保存場所

`wb.get_location()` はワークブックの保存場所を `WorkbookLocation(directory, file_name)` で返します（名前だけが設定されているときは `directory` が `None`）。場所がなければ `None` で、バイト列から読み込んだ直後は未設定です。`wb.set_location(WorkbookLocationInput(file_name=..., directory=...))` で設定し、`None` で解除します。`directory` が空か絶対パスでなければ `InvalidArgumentError` です。フォルダーは POSIX（`/a/b`）、ドライブ（`C:/a`）、UNC（`//server/share/a`）のいずれかの正規形で保持します。

保存場所はメタデータで、ファイルシステムには一切触れません。次の値がこの値に従います。

- `CELL("filename")` と `CELL("address")`（[数式の言語](/ja/workbook/language#workbook-location)）
- ワークブック自身の名前を指す `Book.xlsx!Name` という書き方
- 保存ファイルに書くフォルダーのパスとハイパーリンクの相対パス

別の場所に保存する前には、Excel の「名前を付けて保存」と同じように保存先を設定してください。

### アクティブなシート、ビュー、選択範囲

`wb.active_sheet()` / `wb.set_active_sheet(sheet)` はアクティブなタブを読み書きし、`Sheet` ハンドルを返す／受け取ります。設定したシートはタブ選択状態がそのシートだけになり、非表示のシートは拒否されます。アクティブなシートを非表示にするか削除すると、右側で最初に見えるシートが、なければ左側で最も近い見えるシートがアクティブになります。

`ws.update_view(...)` は `SheetView` のフィールドをキーワードで書き込み、`ws.get_view()` はレコード全体を返します。フィールドは次のとおりです。

- スクロール起点の `top_left` と `pane_top_left`（どちらも `CellAddress` か A1 のセル）
- ツイップ単位の `split_x_twips` / `split_y_twips`
- `freeze_rows` / `freeze_cols`
- `show_*` フラグ
- `zoom_pct`、`view_mode`、`right_to_left`、`tab_selected`、`visibility`

新しいワークブックの最初のシートは `tab_selected=True` です。

固定と分割は排他で、両方を設定すると `TypeError` になります。分割は固定を置き換え、固定も分割を置き換え、`0` でどちらも解除します。引数はマージ後の状態に対して検査してから書き込みます。エンジンが途中で失敗を報告した場合は、すでに適用したフィールドが残ります。

`ws.get_selection()` / `ws.set_selection(SheetSelectionInput(active=..., ranges=...))` はアクティブなペインの選択範囲を扱います。`active` は `CellAddress` か A1 のセルで、`ranges` は空にできます。

### アウトラインとデータテーブル

`ws.set_row_collapsed()` と `ws.set_column_collapsed()` は、`list_row_overrides()` と `list_column_overrides()` が報告するアウトラインの `collapsed` フラグを設定します。アウトラインレベルが 7 を超えると `FormulonError` を送出します。

`ws.add_data_table(DataTableInput(range=rect, row_input=..., column_input=...))`、`ws.get_data_table(row, col)`、`ws.remove_data_table(row, col)` は What-If のデータテーブル（`<f t="dataTable">`）を管理します。

`recalc()` は、1 変数（列入力または行入力）と 2 変数のテーブルを、各値を入力セルに代入し、それを読むセルを再計算して、入力を元に戻す方法で埋めます。

結果セルへの書き込みは `FormulonError` を送出し、テーブルやそのヘッダー行・列を横切る行・列の挿入と削除も同様です（`StatusCode.PRECONDITION_FAILED`）。

結果セルは数式の getter から `=TABLE(row_input,column_input)` と報告され、`FORMULATEXT` は `{=TABLE(...)}` を返し、`ISFORMULA` は TRUE になります。

### 図形、スパークライン、スライサー

`ws.list_shapes()`、`ws.add_shape()`、`shape.update()`、`ws.remove_drawing()` は、シートの描画にある図形、テキストボックス、コネクタ、グループを扱います。更新は指定したフィールドだけを書き換え、図形の XML の残りは保ちます。レコードで表現できない図形は `fill` か `line` に `other=True` が付く、または空のフィールドで列挙され、保存してもそのまま通過します。

`ws.list_sparkline_groups()`、`ws.add_sparkline_group()`、`ws.update_sparkline_group()`、`ws.remove_sparkline_group()` は、シートの `x14:sparklineGroups` を管理します。グループは `SparklineGroupId`（`add_sparkline_group()` が返します）か位置で指定します。更新ではレコードの外側にある属性と子要素を保ちます。グループの `sparklines` は保存済みのものを置き換えます。

`ws.list_slicers()`、`ws.add_slicer(table, column, ...)`、`slicer.update()`、`ws.remove_drawing()` はテーブルのスライサーを管理します。`table` はインデックスまたは `display_name` で、テーブルは別のシートにあってもかまいません。追加するとスライサーのパーツ、キャッシュ、拡張エントリ、定義名、描画フレームが作られます。スライサーを削除すると、ほかのスライサーが使っていなければキャッシュも削除されます。テーブルやシートを削除すると、それに結び付いたスライサーも削除されます。ピボットキャッシュに対するスライサーはそのまま通過し、列挙されません。

### 保護

`wb.get_workbook_protection()` / `wb.set_workbook_protection()` は `<workbookProtection>` を読み書きし、`ws.list_protected_ranges()`、`ws.add_protected_range()`、`ws.update_protected_range()`、`ws.remove_protected_range()` はシートの `<protectedRange>` を管理します。パスワードのハッシュは、ホストが計算した値のまま保存します。どちらの保護もセルの編集では強制されません。

### テーブルの更新、テーブルスタイル、定義名

`table.rename(name)` はテーブル名を変更し、セル、定義名、条件付き書式、入力規則、集計列と集計行の数式、グラフ系列にある構造化参照も書き換えます。そのテーブルを元にしたピボットキャッシュも追従します。

`table.update_style_options(...)` はスタイル名と、先頭列・最終列・行縞・列縞の切り替えを設定します。

`table.update(columns=[TableColumnPatch(...)])` は、`i` 番目の要素で `i` 番目の列の集計関数、ラベル、数式と、計算列の数式を変更します。拒否された要素は、その番号とフィールドがメッセージに入ります（`Table.update columns[1].totals_row_function must be an integer`）。テーブルの列数より長い `columns` は `IndexOutOfRangeError` です。

`table.insert_rows(first=None, last=None)` と `insert_columns(...)` は次のように送出します。

| 条件 | 結果 |
| --- | --- |
| 負の `first` や数を超える `first` | `IndexOutOfRangeError` |
| `first` より小さい `last` やグリッドの外の `last` | `InvalidArgumentError` |
| `first` のない `last` | `TypeError` |

集計行をオンにすると、各列の集計セルが書き込まれます。

`wb.get_table_style()`、`wb.set_table_style()`、`wb.remove_table_style()`、`wb.get_table_style_defaults()`、`wb.update_table_style_defaults()` は、カスタムの `<tableStyles>` と、テーブル・ピボットテーブルの既定スタイル名を管理します。スタイルを削除すると、それを使っていたテーブルとピボットテーブルは、スタイルの `table` / `pivot` フラグが許す範囲で既定のテーブルスタイル・ピボットテーブルスタイルに切り替わります。`pivot.get_style_options()` / `pivot.update_style_options(...)` はピボットテーブルのスタイルを読み書きします。

`wb.set_defined_name(DefinedNameInput(...))` は、同じスコープに同名の定義名がなければ追加し、あればすべての属性を置き換えます。そのためコメントや非表示フラグを省略すると既定値に戻ります。

### コメントとふりがなのフラグ

`ws.get_comment_visible()` / `ws.set_comment_visible()` は、従来のメモを常時表示するかどうかを読み書きします。`ws.get_cell_show_phonetic()` / `ws.set_cell_show_phonetic()` はセルごとの「ふりがなの表示」フラグを読み書きします。保存ファイルに記録されるのは定数と空白セルだけで、数式セルには記録されません。

`ws.list_show_phonetic_cells(range=None)` は、フラグが立っている格納済みのセルを行優先の順に `CellAddress` で列挙します。フラグだけを持つ空白セルも含みます。

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_text("A1", "東京")
    ws.set_cell_show_phonetic("A1", True)
    ws.set_cell_show_phonetic("C3", True)
    print(ws.list_show_phonetic_cells())  # [CellAddress(row=0, col=0), CellAddress(row=2, col=2)]
    print(len(ws.list_cells()))  # 1
```

### シート名と構造の編集

`wb.add_sheet()` と `ws.rename()` は、次の名前に対して `StatusCode.INVALID_SHEET_NAME` の `FormulonError` を送出します。

- 空の名前
- UTF-16 で 31 文字を超える名前
- `: \ / ? * [ ]` を含む名前
- アポストロフィで始まるか終わる名前
- 大文字小文字を畳み込んだ結果がほかのシート名と一致する名前

既定を含む `win-*` プロファイルでは、大文字小文字を問わず `History` も拒否され、`mac-*` プロファイルは受け付けます。

次の操作も `FormulonError` を送出します。

- 表示中の唯一のシートを非表示にするか削除する
- データテーブル、従来の配列ブロック、ピボットテーブルを横切る行・列の挿入と削除
- それらやテーブルをグリッドの端の外へ押し出す挿入

### シートの表示状態とセル XF インデックス

`ws.set_visibility(...)` は `SheetVisibility.VISIBLE`、`HIDDEN`、`VERY_HIDDEN` を受け取り、`ws.get_visibility()` は解決済みの 3 状態の値を返します。表示中の唯一のシートを隠すと `FormulonError`（`StatusCode.PRECONDITION_FAILED`）を送出します。

`ws.ooxml.set_range_xf_index()` は、両端を含む 134,217,728 セルまでの矩形に 1 つのスタイル XF インデックスを適用します。それより大きく、行全体でも列全体でもない矩形は `SecurityError` を送出し、何も変わりません。セル XF の表を超える XF インデックスは先に検査され、`IndexOutOfRangeError` になります。行全体や列全体は行・列の書式として書き込み、セルを増やしません。そのため `get_cell_xf_index` はそこで `None` を返し、実際のスタイルは行や列の書式に従います。

`ws.ooxml.list_cell_xf_indices(range=None)` は、セルの XF が 0 以外の格納済みセルを行優先の順に `XfCell` で列挙します。`get_used_range()` と `list_cells()` が含めない、使用範囲の外にある書式だけのセルも見つかります。「ふりがなの表示」フラグだけを持つ空白セルは、`ws.list_show_phonetic_cells()` で列挙します。セル数の上限はないので、大きな矩形に書式を付けたシートは範囲ごとに読んでください。

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_number("A1", 1)
    ws.update_cell_format("C5", font={"bold": True})
    print(ws.get_used_range())  # CellRect(first_row=0, first_col=0, last_row=0, last_col=0)
    print(ws.ooxml.list_cell_xf_indices())  # [XfCell(row=4, col=2, xf_index=1)]
```

### テーブルの作成と AutoFilter

`ws.add_table(TableInput(range=..., name=..., columns=[...]))` は 1 回の呼び出しでテーブルを作ります。`columns` を省略すると列名はヘッダーセルから取り、指定した場合は範囲の列ごとに 1 つの名前を持ちます。空でないヘッダーセルはその名前をすでに持っている必要があり、空のセルにはその名前が書き込まれます。

`table.update()` は渡さなかったフィールドを保ち、既存のテーブル AutoFilter は範囲を付け替えても条件と拡張を保ちます。

`ws.ooxml.get_auto_filter_xml()` / `ws.ooxml.set_auto_filter_xml()` は、ワークシートの AutoFilter を完全な不透明の `<autoFilter>` 断片として読み書きします。`None` で削除し、空文字列は `InvalidArgumentError` になります。

行・列の挿入と削除では、AutoFilter の範囲と、モデル化された条件・並べ替えのオフセットがセルと一緒に移動します。不透明のままのワークシート XML はバイト単位で保たれます。

### ハイパーリンク

`ws.set_hyperlink(link)` は、`range` が必須の `HyperlinkInput` を受け取ります。`range` は `CellRect` か A1 の範囲で、1 セルなら `"B2"` です。範囲がちょうど一致するリンクはその場で置き換え、それ以外は末尾に追加します。重なり合うリンクは共存します。読み戻した `Hyperlink` は `range` を持ち、そのまま setter に渡せます。

`ws.get_hyperlink(cell)` はそのセルを含むリンクのうち最も早く追加されたものを読み、`ws.remove_hyperlink(range)` は範囲と交わるリンクをすべて、それぞれ丸ごと削除します（交わるリンクがなければ `NotFoundError`）。

設定すると、範囲のすべてのセルに Excel の「ハイパーリンク」セルスタイルが付きます。フォントは標準のフォントに下線とテーマ色 10 を付けたものに置き換わり、塗りつぶし、表示形式、罫線、配置、保護はそのまま残ります。左上のセルが空なら、`display`、なければ格納したリンク先、なければ `location` を文字列として書き込みます。

`remove_hyperlink` と `clear_hyperlinks` は、削除したリンクの範囲のすべてのセルを書式 0 に戻します。残っているリンクが覆うセルも戻ります。書式を付ける範囲が 134,217,728 セルを超え、列全体でも行全体でもない場合は `SecurityError` を送出し、何も変わりません。

リンク先は Excel と同じ形で格納します。http、https、ftp の URL はスキームとホストを小文字にし、空のパスを `/` にします。ローカルのパスは `file:///` の URL になり、相対パスは `wb.get_location()` のフォルダーを基準に解決します。

```python run [Python]
from formulon import Workbook, HyperlinkInput

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_hyperlink(HyperlinkInput(target="https://example.com/a", range="A1"))
    ws.set_hyperlink(HyperlinkInput(target="https://example.com/b", range="A1:B1"))
    ws.set_hyperlink(HyperlinkInput(target="https://example.com/c", range="A1"))
    print([h.target for h in ws.list_hyperlinks()])  # ['https://example.com/c', 'https://example.com/b']
    print(ws.get_hyperlink("B1").target)  # https://example.com/b
    print(ws["A1"])  # https://example.com/a
    ws.remove_hyperlink("B1")
    print([h.target for h in ws.list_hyperlinks()])  # ['https://example.com/c']
    print(ws.ooxml.get_cell_xf_index("A1"))  # 0
```

`ws.remove_hyperlink_at(hyperlink_index)` と `ws.insert_hyperlink_at(hyperlink_index, link)` は、`ws.list_hyperlinks()` での位置で 1 つのリンクを指定します。`hyperlink_index` がリストの長さと等しければ末尾に追加します。この 2 つはリストだけを編集します。セルの文字列も書式も書き込まず戻さず、挿入するリンク先はそのまま格納します。組み合わせると、リストの編集を失うものなく元に戻せます。

```python run [Python]
from formulon import Workbook, HyperlinkInput

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_hyperlink(HyperlinkInput(target="https://Example.COM", range="A1"))
    ws.insert_hyperlink_at(0, HyperlinkInput(target="https://Example.COM", range="C1"))
    print([h.target for h in ws.list_hyperlinks()])  # ['https://Example.COM', 'https://example.com/']
    print(ws["C1"], ws.ooxml.get_cell_xf_index("C1"))  # None None
    ws.remove_hyperlink_at(1)
    print(len(ws.list_hyperlinks()), ws.ooxml.get_cell_xf_index("A1"))  # 1 1
```

### 入力規則、条件付き書式、ピボットキャッシュ

`DataValidationInput` で `allow_blank` を省略すると `False` になります。空のセルを許可するには `allow_blank=True` を渡してください。

条件付き書式は、視覚的なペイロードを `ColorScale`、`DataBar`、`IconSet` として持ちます。`DataBar` は `x14` の制御項目 `gradient`、`axis_position`（`0` 自動、`1` 中央、`2` なし）、`negative_fill`、`border`、`negative_border`、`axis_color`、`direction`（`0` コンテキスト、`1` 左から右、`2` 右から左）を公開します。省略した値はモデルの既定値になり、保存と読み込みを経ても保たれます。

新しく作ったピボットキャッシュには、設定するまでワークシートソースがありません。たとえば `cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:C10", sheet="Data"))` で設定します。読み込んだキャッシュはソースのメタデータを保ち、ワークシート以外のソースや外部ソースを指す場合もあります。

`cache.add_field_shared_item(field_index, value)` はキャッシュフィールドに共有項目を追加し、`pivot.add_field_item(field_index, cache_index=...)` は、フィールドがまだ並べていない共有項目インデックスに手動フィルター項目を結び付けます。空白メンバーを特定できるのはこの形式だけで、`pivot.add_field_item()` に空のラベルを渡しても特定できません。

軸に置いたフィールドはその時点で項目を並べるので、並んでいる項目に `add_field_item` を呼ぶと `AlreadyExistsError` になります。並んでいる項目は `pivot.update_field_item(field_index, item_index, visible=False)` で隠します。並べ替えが `MANUAL` のフィールドは、`clear_field_items(field_index)` のあとに `add_field_item` を呼んだ順に並びます。

### セルの範囲とジオメトリ

`ws.get_cells_in_range(range=None, *, cursor=None, limit=None)` は、行優先の順序で `cells` と `next_cursor` を持つ `CellsInRange` を返します。各 `RangeCell` は `row`、`col`、`formula`、`value`（ネイティブ値）、`kind` を持ちます。`next_cursor` が `None` になるまで、返された値を次の呼び出しに渡します。`limit` を省略するか `0` にすると、上限の 65,536 セルになります。数式セル、空白でない値、スピル先のセルは含まれ、書式だけの空白セルは含まれません。`ws.get_invalid_cells()` も同じページングの規則です。

寸法のメソッドは、96 DPI の画面モデルに `GeometryMode.DISPLAY` を、ページ分割モデル（Windows のプロファイルでは DPI に依存しないモデル、Mac のプロファイルでは画面のモデル）に `GeometryMode.PRINT` を使います。`ws.get_display_text()` と `wb.format_value()` は、値が書式で表現できる範囲を超える場合に `########` とともに `DisplayStatus.OVERFLOW` を、書式コードが不正な場合に `DisplayStatus.INVALID_FORMAT` を返します。不正な書式は標準の表示にフォールバックします。

`formulon.get_image_info(data)` は、ワークブックを変更せずに PNG、JPEG、GIF、BMP の寸法を読み取ります。

`ws.list_drawings()` はアンカー付きオブジェクトを `Drawing` ハンドルとして文書順に返します。`picture.get_properties()` は画像のバイト列をコピーし、`ws.add_picture()` は既存の描画内容を保ち、`ws.remove_drawing()` は画像、グラフ、図形、スライサーのフレームを削除して、ほかのオブジェクトが参照していなければメディアも解放します。

スレッドコメントのメソッドは返信を含み、ユーザーのリストは `wb.list_people()` などで管理します。コメントやメンションが参照しているユーザーの削除は失敗します。

### AutoFilter とページ分割

AutoFilter の条件は、行の表示状態とは別に保存されます。一致するセルは `ws.evaluate_auto_filter()` で調べ、非表示の行は `ws.apply_auto_filter()` で更新します。`ws.clear_auto_filter_criteria()` は AutoFilter の範囲を残したまま条件を削除します。`ws.validate_value()` は提案された値を保存せずに検証し、`ws.get_invalid_cells()` は既存の違反を列挙します。

`ws.get_pagination()` は `Pagination` を返します。`page_count`、`print_area`、`row_breaks`、`column_breaks`、`paper`、`margins`、`printable`、`scale_pct`、`page_order`、`print_titles`（どちらの軸も未設定なら `None`）、`pages` を持ちます。`row_breaks` と `column_breaks` の各要素は `manual` を持ち、ユーザーが置いた改ページなら `True` です。`paper` はポイント単位の寸法、向き、保存された用紙コードが既知だったかどうかを報告します。`pages` は物理ページを印刷順に並べます。印刷範囲が宣言されていない場合、`print_area` は空のままで、ページ分割は使用範囲にフォールバックします（`ws.get_print_area()` は `None` を返します）。手動改ページのリストは、改ページのリストと並行します。

### 数式エラーとセルの一覧

`ws.set_formula()` は、不正な数式テキストを `FormulaSyntaxError`（[エラー処理](#error-handling) を参照）で拒否し、以前の数式とキャッシュ値を変更しません。XLSX や XLSB ファイルにすでに保存されている不正な数式は読み込みでき、`recalc()` の後のセルの値は `#NAME?` になります。ワンショットの `formulon.evaluate_formula()` も、解析できないテキストには同じエラーを送出します。

`ws.list_cells(range=None)` は、値を持つセルを行優先の順に `RangeCell` レコードで列挙します。対象は数式セル、空でない値、スピル先のセルで、書式だけの空白セルは含みません。書式を持つセルは `ws.ooxml.list_cell_xf_indices()`、「ふりがなの表示」フラグを持つセルは `ws.list_show_phonetic_cells()` で、空白セルも含めて列挙できます。`ws.get_cells_in_range()` と違い、カーソルと上限はありません。詳しくは [シート・セル・構造](/ja/workbook/operations#inspect-a-range) を参照してください。

## 保存時の診断

`wb.save_with_diagnostics(format=...)` は、保存した `bytes` と、ライターが観測した損失・保留機能のカウンターを持つ `SaveDiagnostics` を返します。`wb.get_diagnostics()` は、ワークブックの読み込み時に記録したカウンターを持つ `ReadDiagnostics` を返します。カウンターの対象範囲は限定的です。すべてゼロでも、文書化された損失が起きていないことを意味するだけで、パッケージをバイト単位で比較したことや、診断イベントがログに出ていないことまでは意味しません。

| 結果 | フィールド | 意味 |
| --- | --- | --- |
| `SaveDiagnostics` | `downgraded_formula_count` | キャッシュ値のリテラルとして出力した数式セル。XLSX では常にゼロ。 |
|  | `deferred_feature_count` | 書き出しで省いた機能、またはそのままの形でだけ保った機能。XLSB では、レコードに落とし込めなかったシート機能、ブックの設定、ユーザー設定のテーブルスタイル、省略したユーザー設定のビュー。XLSX では、XLSB 由来でリーダーが読み取れなかったピボットテーブル、XLSB 由来で XLSX の形を持たないユーザー設定のビュー（自動改ページを含むもの）、XLSB のシートの印刷レコードのうちモデルで正確に表せないもの（種類ごとに数え、XLSB への保存のためだけに保ちます）。両方の形式で、リッチエラーを通常のエラーとして保存するときか、メタデータパーツを破棄するときに 1 回数える、保存されていたとおりに保ったリッチ値。[XLSB](/ja/workbook/xlsb) を参照。 |
|  | `dropped_part_count` | どちらのライターでも破棄したパススルーパーツ。保存されていたとおりに保ったリッチ値のメタデータのうち、もう一方の形式に変換できないものも、それを指すセルがなくなった時点で数えます。保存でモデルから書き直すパーツと、設計上省くパーツは数えません。スタイルパーツ、ピボットテーブルのパーツ、ノートの VML 描画、`.xlsb` のシートのバイナリインデックス、計算チェーン、揮発性依存関係、外部リンクのパーツが該当します。 |
|  | `dropped_relationship_count` | `dropped_part_count` に数えたパーツとともに破棄したリレーションシップ（パッケージ、ブック、XLSB ではシートの範囲）。保存でもう一度書き出すパーツ、設計上省くパーツ、`deferred_feature_count` で報告するパーツへのリレーションシップは数えません。 |
|  | `renumbered_part_count` | ライターが割り当てたパーツ ID で出力したテーブル。XLSB では常にゼロ。 |
| `ReadDiagnostics` | `undecoded_formula_count` | デコードできなかった保存済み数式。XLSB のみ。 |
|  | `undecoded_defined_name_count` | デコードできずに読み飛ばした定義名。XLSB のみ。 |
|  | `undecoded_part_count` | コンテンツタイプを解決できなかった XLSB のパッケージパーツ。 |
|  | `skipped_feature_count` | 読み込み時に捨てた項目。参照が使えない結合、ハイパーリンク、データの入力規則、条件付き書式のブロック（XLSX）、Excel が開けない見出しの書式を持つテーブル列、ないウィンドウのシートビューや範囲外の既定の書式など Excel が開かない XLSB のレコード。 |
|  | `unknown_content_type_count` | コンテンツタイプを認識できなかった OOXML のワークブックパーツ。 |

```python run [Python]
from formulon import Workbook, WorkbookFormat

with Workbook.create_default() as wb:
    wb[0]["A1"] = "=SUM(1,2)"
    saved = wb.save_with_diagnostics(format=WorkbookFormat.XLSB)
    print(saved.bytes[:2], saved.downgraded_formula_count)  # b'PK' 0
    with Workbook.load(saved.bytes) as loaded:
        print(loaded[0]["A1"], loaded.get_diagnostics().undecoded_formula_count)  # 3.0 0
```

`dropped_part_count` と `dropped_relationship_count` は 1 つのパーツの破棄で両方が増えることがあります。失われたオブジェクトの総数として足し合わせないでください。

`wb.save(dest=None, *, format=None)` は、`dest` を省略するとアーカイブを `bytes` で返します。`dest` にパスまたはバイナリストリームを渡すとそこにバイト列を書き込み、戻り値は `None` です。形式は `format` と `dest` で決まります。

| 条件 | 結果 |
| --- | --- |
| `format` を省略し、拡張子が `.xlsx` または `.xlsb`（大文字小文字は区別しません）のパス | その形式 |
| `format` を省略し、ストリームまたは `dest` なし | XLSX |
| `format` を省略し、それ以外の拡張子のパス | `format=` を渡さない限り `ValueError` |
| `.xlsx` または `.xlsb` の拡張子と食い違う明示の `format` | `InvalidArgumentError` |

`wb.save_with_diagnostics(dest=None, *, format=None)` も同じ規則で、`dest` を渡した場合でも、書いたバイト列を `SaveDiagnostics.bytes` に常に返します。

## 時計の固定

ワークブックの時計を固定していないと、`NOW()`、`TODAY()`、ピボットの相対期間フィルターはホストの時計を読みます。Python パッケージはローカル時刻で読み、読み取りのたびにホストから UTC オフセットを取得するため、有効な `TZ` と夏時間の切り替えに従います。再計算の中で結果をそろえたいとき、またホストをまたいで再現したいときは、ワークブックを 1 つのローカル日時に固定します。

```python run [Python]
import datetime
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_formula("A1", '=TEXT(NOW(),"yyyy-mm-dd hh:mm")')
    wb.set_pinned_now(datetime.datetime(2026, 8, 19, 12, 0, 0))
    print(wb.get_pinned_now())  # 2026-08-19 12:00:00
    wb.recalc()
    print(ws["A1"])  # 2026-08-19 12:00
    wb.set_pinned_now(None)  # follow the host clock again
    print(wb.get_pinned_now())  # None
```

`get_pinned_now()` は、タイムゾーンなしの `datetime.datetime` を返し、ワークブックがホストの時計に従っているときは `None` を返します。

`set_pinned_now()` は `datetime.datetime` か `datetime.date`（0 時）を受け取ります。秒未満は切り捨てます。

| 入力 | 結果 |
| --- | --- |
| naive な `datetime` | ローカルの時刻表示として読みます |
| タイムゾーン付きの `datetime` | `ValueError` |
| それ以外の型 | `TypeError` |
| 1900〜9999 の範囲外の `year` | `InvalidArgumentError` |

値はタイムスタンプではなくローカルの時刻表示なので、タイムゾーンの解釈はありません。固定や解除をしてもキャッシュ済みの数式の値は再計算されないため、明示的に `recalc()` を呼んでください。固定はワークブックのモデル状態で、ファイルの状態ではありません。保存しても記録されず、読み込み直したワークブックは固定されていません。

## 値 {#values}

読み取りはネイティブ値を返します。空のセルは `None`、数値は `float`（Excel の数値はすべて倍精度なので、`6` ではなく `6.0`）、`bool`、`str`、Excel エラーなら `ExcelError`、配列の結果なら行のリストです。`ws[...]`、`ws.get_value`、`ws.get_values`、`ws.list_cells`、`ws.get_cells_in_range`、`ws.iter_rows`、`formulon.evaluate_formula`、`ws.evaluate_formula` が該当します。`evaluate_formula` は 1×1 の結果ならスカラー、それ以外なら行のリストを返し、`evaluate_formula_array` は常に行のリストを返します。

`ExcelError` は `code`（`ErrorCode`）を持ち、`str()` は `#DIV/0!` のような en-US の表記を返します。`ws.set_value` と `ws[...] =` は `ExcelError` をセルエラーとして書き戻します。

```python run [Python]
import formulon
from formulon import ExcelError

v = formulon.evaluate_formula("=1/0")
if isinstance(v, ExcelError):
    print(v.code.name, str(v))  # DIV0 #DIV/0!
```

タグ付きの読み取りは、ネイティブ値では失われる区別（テキストのセルと数値のセル、範囲内の空白とゼロ）を保ちます。`get_typed_value`、`get_typed_values`、`evaluate_typed_formula`、`evaluate_typed_formula_array` です。`Value` は `kind`（`ValueKind`）と、その種類が持つ 1 つのペイロードを持ちます（`ValueKind.PICTURE` は `picture_id`）。

```python run [Python]
import formulon
from formulon import ValueKind

value = formulon.evaluate_typed_formula("=SUM(1,2)")
if value.kind is ValueKind.NUMBER:
    print(value.number)  # 3.0
elif value.kind is ValueKind.ERROR:
    print(value.error_code.display_name)
```

`Value` は生成時にペイロードを検証します。`kind` は `ValueKind` に変換され、その種類が取らないペイロードや、必要なペイロードの欠落は `ValueError`、型の違うペイロードは `TypeError` になります。したがって `Value(ValueKind.NUMBER)` と `Value(ValueKind.BLANK, text="a")` は失敗し、`bool` は数値として受け付けません。`formulon.to_native(value)` は、手元にある `Value`（手で組み立てた値や型付き読み取りで保持した値）をネイティブ形式に変換します。ネイティブ値の読み取りに変換は要りません。表にない `ErrorCode` の値は `ValueError` になります。

## エラー処理 {#error-handling}

`FormulonError` はホスト側の失敗を表します。不正なバイト列、範囲外のインデックス、解析できない数式、`close()` 後の使用、エンジン内部の失敗が該当します。`code`（`StatusCode`）、`message`、`context`（`key=value` の組。なければ空）、`parse_error` を持ちます。専用のステータスを持つ失敗はサブクラスとして送出されるため、組み込みの例外でも捕捉できます。

| サブクラス | 兼ねる例外 | 送出される場面 |
| --- | --- | --- |
| `FormulaSyntaxError` | `InvalidArgumentError` | 解析できない数式や参照のテキスト（`StatusCode` の 1000〜1014） |
| `InvalidFileError` | | ワークブックのパッケージとして開けないバイト列。壊れた、または悪意のあるアーカイブ、解析できない XML、壊れたリレーションシップやコンテンツタイプ、壊れた XLSB レコードが該当します。ワークブックがなくても開ける破損したパーツと、未対応のバリアントは該当しません |
| `InvalidArgumentError` | `ValueError` | `StatusCode.INVALID_ARGUMENT`。空のワークブックのバイト列や不明なプロファイル ID など |
| `NotFoundError` | `KeyError` | 何にも一致しない名前やキー。削除したシートのハンドル、テーブル・ピボット・ルール・保護範囲の名前、`ws.chart()`・`ws.drawing()`・`ws.remove_drawing()` に渡した存在しない id を含む |
| `IndexOutOfRangeError` | `IndexError` | コレクションの末尾を超えたインデックス。シートのインデックスを含む |
| `AlreadyExistsError` | `ValueError` | すでに使われている名前。登録済みのホスト関数名や、評価器がすでに意味を与えている名前など |
| `RecalcError` | | 再計算の失敗（`StatusCode` 4000〜4999）。適用済みの編集に続く計算の失敗（`context` に `edit=applied` が入る）と、計算のコールバックの中からのワークブック呼び出し（`StatusCode.GRAPH_RECALC_REENTRANT`）を含む |
| `SecurityError` | | `StatusCode.SECURITY_RESOURCE_LIMIT`（6005）。エンジン独自の上限（Excel の制限ではないもの）を超える入力や範囲。予算を超えるファイル、134,217,728 セルを超える書式付きの範囲など。エラーのコンテキストは `part=<name> requested=<n> limit=<n>` の形 |
| `WorkbookClosedError` | `ValueError` | 閉じたワークブックや、その `Sheet` ハンドル、オブジェクトのハンドルに対する呼び出し |

`FormulaSyntaxError` は失敗した位置を持ちます。`parse_error` は `ParseError` で、エンジンが位置を記録しなかった場合は `None` です。

| フィールド | 意味 |
| --- | --- |
| `code` | `ParseErrorCode`。 |
| `start`、`end` | 渡したテキストの UTF-16 オフセット。`end` は含みません。 |
| `line`、`column` | 1 始まり。 |

数式をどこから入力しても同じエラーになります。

- セル
- `=` で始まる文字列
- アドホックな評価
- 定義名
- 条件付き書式や入力規則の数式
- テーブル列の数式
- ピボットの集計フィールド
- `parse_reference`

`#NAME?` は、構文が正しく未知の名前を含む数式にだけ使われます。

```python run [Python]
import formulon
from formulon import Workbook, FormulaSyntaxError

with Workbook.create_default() as wb:
    try:
        wb[0].set_formula("A1", "=1+")
    except FormulaSyntaxError as e:
        print(e.code, e.parse_error.column)  # 1000 4
        print(formulon.enum_name(formulon.ParseErrorCode, e.parse_error.code))  # UNEXPECTED_EOF
```

整数引数はエンジンを呼ぶ前に検査します。`float` と `bool` は `TypeError`、負のシートまたはコレクションの位置は `IndexOutOfRangeError`、負の座標（行・列）や数量（個数・長さ）は `InvalidArgumentError`、C ABI の引数の幅を超える整数は `ValueError` です。パックされる整数引数も同じ規則で検査します。Excel のセルエラーは例外ではなく値です。

```python run [Python]
from formulon import Workbook, ExcelError, FormulonError

with Workbook.create_default() as source:
    source[0].set_formula("A1", "=1/0")
    saved = source.save()

for blob in (saved, b""):
    try:
        with Workbook.load(blob) as wb:
            v = wb[0]["A1"]
            if isinstance(v, ExcelError):
                print("cell error", v)
    except FormulonError as e:
        print("host failure", e)
# cell error #DIV/0!
# host failure [INVALID_ARGUMENT] Workbook.load bytes must not be empty
```

## 次に読むもの

- [ワークブックの流れ](/ja/workbook/lifecycle) ─ 開く / 変更 / 再計算 / 保存
- [表示とレイアウト](/ja/workbook/presentation) ─ 表示文字列、テーマ、スタイル、寸法、ページ分割
- [テーブルと AutoFilter](/ja/workbook/tables-autofilter) ─ テーブルハンドル、列、スタイル、AutoFilter の範囲
- [フィルターと入力規則](/ja/workbook/filters-validation) ─ AutoFilter と候補値の検証
- [コメントとメモ](/ja/workbook/comments) ─ スレッドコメント、人物、メモ
- [画像と描画](/ja/workbook/images) ─ 描画オブジェクト、画像のアンカー、セル内の画像
- [図形](/ja/workbook/shapes) ─ 図形、テキストボックス、コネクタ
- [スライサー](/ja/workbook/slicers) ─ テーブルスライサー
- [スパークライン](/ja/workbook/sparklines) ─ スパークライングループ
- [Python バッチ再計算](/ja/scenarios/python-batch) ─ エンドツーエンドのパイプライン
