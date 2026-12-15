---
description: 1.0 より前の Formulon が破壊的な変更をどう扱うかと、JavaScript、Python、C、CLI のコードを 0.21、0.20、0.19 の各リリースへ移行するときに直す点をまとめます。
---

# アップグレード

## バージョン方針

Formulon は 1.0 より前の段階です。マイナーリリースでは API が非互換に変わることがあり、パッチリリースでは変わりません。

破壊的な変更を含むマイナーリリースには、リポジトリーの `docs/releases/upgrading-<major>.<minor>.md` にアップグレードガイドが付きます。パッチリリースにはありません。ガイドの一覧は [リリースノートの目次](https://github.com/libraz/formulon/blob/main/docs/releases/README.md) にあり、破壊的な変更は [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) で BREAKING と示されます。

正確なバージョンを指定してインストールし、移行の前に、今のバージョンから新しいバージョンまでのガイドを読んでください。

## 0.21 への移行 {#moving-to-0-21}

0.21 で削除や名前の変更はありません。C の構造体が 4 つ大きくなったため、C から使う場合は再コンパイルが必要です。ほかの破壊的な変更は、挿入した図形の見た目と名前、そして宣言した既定の行の高さの扱いにあります。図形を挿入せず、既定の行の高さも設定しないプログラムでは、C のコードがあればそれを再コンパイルするだけです。

[アップグレードガイド](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.21.md#overview) は、各変更をそれが適用される条件とともに説明しています。この節では、利用者が対応しなければならない点を挙げます。

### 全サーフェス共通の変更 {#changes-0-21}

- **塗りや線を描かない図形。** 挿入した図形は Excel のスタイルを持つため、塗りや線を省略するとスタイルのものが描かれ、テキストボックスは白い塗りと灰色の枠線を持ちます。挿入時に `fill: { none: true }` や `line: { none: true }`（Python は `ChartFill(none=True)`、`ChartLine(none=True)`、C は `none` メンバー）を指定してください（[挿入で書き込まれるもの](/ja/workbook/shapes#挿入で書き込まれるもの)）。
- **名前による図形の検索。** 挿入したテキストボックス、コネクタ、ギャラリーの図形には、ロケールでの呼び名とオブジェクト ID から 1 を引いた番号が付き、`Shape 2` だったものは `Rectangle 1` になります。挿入が返す名前や ID を使うか、独自の `name` を渡してください。指定した名前はそのまま使われます（[既定の名前](/ja/workbook/shapes#既定の名前)）。
- **図形が描くものの読み取り。** 塗りや線がスタイルから来る図形では、図形に固有の `fill` と `line` は `null` です。解決済みの塗り、線、フォントは `getEffectiveStyle()`（Python は `get_effective_style()`、C は `fm_sheet_get_shape_effective_style`）で読みます（[描画に使われるスタイル](/ja/workbook/shapes#描画に使われるスタイル)）。
- **既定の行の高さ。** `defaultRowHeightPt` を設定すると `customHeight` も設定され、削除するとフラグも解除されます。フラグを解除したままにするには、同じ呼び出しで `customHeight: false` を渡します。`mac-*` のプロファイルでは、`customHeight` のない既定値は画面上で Normal フォントの行の高さに置き換わるため、読み込んだ Mac プロファイルのブックから得た行の高さ、セルの矩形、描画の位置を保持しているプログラムは、読み直してください（[シートの既定値](/ja/workbook/presentation#sheet-defaults)）。

### JavaScript と Python {#js-python-0-21}

- TypeScript：`ShapeProperties` にメンバーが 8 つ（`textAnchor`、`textAlign`、`textInsetLeftPt`、`textInsetTopPt`、`textInsetRightPt`、`textInsetBottomPt`、`fontSizePt`、`fontColor`）、`SheetFormatDefaults` に `effectiveVisibleRowHeightPt` が加わりました。テストダブルなど、これらの型を付けたオブジェクトリテラルではこれらも指定します。
- Python：`ShapeProperties` に同じ 8 つのフィールド（`text_anchor` … `font_color`）が既定値なしで加わったため、自分で作るコードではこれらも渡します。`SheetFormatDefaults.effective_visible_row_height_pt` には既定値があります。
- JavaScript：`ShapeInput.textVert: null` は例外を投げず、省略と同じく方向を指定しないことを表します。

### C {#c-abi-0-21}

0.21 のヘッダーで再コンパイルしてください。0.20 でコンパイルしたバイナリは古い `struct_size` を渡すため、これらの構造体を受け取る呼び出しは `FM_STATUS_INVALID_ARGUMENT` を返します。

| 構造体 | 追加されたメンバー（すべて末尾） |
| --- | --- |
| `fm_sheet_format_defaults_t` | `effective_visible_row_height_pt` |
| `fm_shape_info_t` | 文字の位置、配置、4 つの余白、文字サイズ、文字色 |
| `fm_shape_spec_t` | 同じキーと、それぞれの `has_*` フラグ |
| `fm_shape_patch_t` | 同じキーと、それぞれの `*_op` |

ゼロで初期化した `fm_shape_spec_t` や `fm_shape_patch_t` は、新しいキーを何も指定しません。`fm_sheet_update_format_defaults` は、同じパッチで `custom_height` を指定しない限り、`default_row_height_pt` の設定とともに `custom_height` を設定し、削除とともに解除します。

### コマンドライン {#cli-0-21}

コマンドラインに変更はありません。

### 0.21 で追加されたもの {#added-0-21}

- 図形のテキストフレームのキー：文字の垂直方向の位置、配置、4 つの余白、文字サイズ、文字色を、読み取り、挿入時の指定、更新ができます。列挙型は `ShapeTextAnchor` と `ShapeTextAlign` です（[図形](/ja/workbook/shapes#図形の読み取り)）。
- `Shape.getEffectiveStyle()`：図形のスタイル参照をテーマで解決したあとの、描画に使われる塗り、線、フォントスキーム、文字色、文字サイズ。
- `SheetFormatDefaults.effectiveVisibleRowHeightPt`：高さを持たない行が表示されたときの高さ。
- 名前が既定のままの図形を貼り付けたり複製したりすると、コピーの番号が振り直されます。図形のテキストを置き換えても、最後の段落記号の書式は保たれます。
- Mac のプロファイルで行の高さと列幅を実測した Normal フォントが増えました。Arial、Courier New、MS PGothic のサイズの追加と、Microsoft JhengHei です。

## 0.20 への移行 {#moving-to-0-20}

0.20 で削除や名前の変更はなく、C から使う場合も再コンパイルは不要です。破壊的な変更は挙動にあります。循環参照を含むブックの計算のしかたと、既定の行の高さを宣言しないシートの既定の行の高さです。循環参照を含まないブックだけを扱うプログラムに関係するのは、行の高さの変更だけです。

[アップグレードガイド](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.20.md#overview) は、各変更をそれが適用される条件とともに説明しています。この節では、利用者が対応しなければならない点を挙げます。

### 全サーフェス共通の変更 {#changes-0-20}

- **反復計算を無効にした循環参照。** 循環のセルとそれを参照する数式は、`#REF!` になる代わりに以前の値（値がなければ 0）を保ちます（[反復計算を無効にした循環参照](/ja/workbook/calculation-settings#iteration-off)）。循環を見つけるためにセルが `#REF!` かどうかを調べていたコードは、代わりに循環の一覧を読みます。シートの `listCircularReferences()`（Python は `list_circular_references()`、C は `fm_sheet_get_circular_reference_count` と `_at`）です。読み込んだブックは、再計算の前から循環を一覧に返します。
- **計算を伴う編集。** 循環参照を含むブックでは、`Auto` または `AutoNoTable` での編集のたびに、戻る前に計算します（[循環のあるブックが計算するとき](/ja/workbook/calculation-settings#cycle-calculation)）。複数の編集を 1 回の計算にまとめるには、`Manual` に切り替えて編集し、元のモードに戻します。戻したときに 1 回だけ計算します。
- **編集から返るエラー。** 同じブックでは、編集がその後の計算のステータスで失敗することがあります。エラーのコンテキストには `edit=applied` が入ります。変更はブックに反映済みで、失敗したのは計算だけです。
- **明示的な再計算。** 反復計算が有効なとき、`recalc()`、`recalcFull()` と、その Python 版と C 版は、再計算待ちのセルがなくても、反復する循環をそれぞれ 1 回ずつ解き進めます。`recalc()` を何もしない更新として呼んでいたプログラムは、呼ぶたびに反復が進むようになります。反復する循環を含むファイルを読み込んだ直後は、1 回の再計算で循環が 2 回進みます。読み込み時に残った処理の分と、再計算の分です。
- **行の高さ。** 既定の行の高さを宣言しないシートは、画面上の行を 102/7 pt ではなく、プロファイルのホストでの標準フォントの行の高さ（Windows プロファイルの Calibri 11 なら 15 pt）で並べます。印刷は 102/7 pt のままです。`.xlsb` への保存は画面上の値を書き出すため、再読み込みしたシートはその値を宣言し、改ページ位置が変わることがあります。改ページを保つ必要があるときは、保存の前に既定の行の高さを宣言してください（[シートの既定値](/ja/workbook/presentation#sheet-defaults)）。

### JavaScript と Python {#js-python-0-20}

- 計算が失敗した編集は、計算のコード付きで `FormulonError`（Python では `RecalcError` などのサブクラス）を送出し、その `context` には `edit=applied` が入ります。シート、テーブル、ピボット、ピボットキャッシュのハンドル、シートの一覧、日付システムは、適用された変更をすでに反映しています。
- JavaScript では、編集に伴う計算の中で反復計算の進捗コールバックが投げた値を、そのまま投げ直します。
- 登録の後の計算が失敗しても、ホスト関数は登録されたままです。
- 進捗コールバックやホスト関数のコールバックから呼んだワークブックのメソッドは、以前から `StatusCode.GraphRecalcReentrant` で拒否されていました。この点は変わりません。

### C {#c-abi-0-20}

- `formulon_c.h` でカウント対象の編集（counted edit）と記された関数は、変更を適用した後の計算が失敗したとき、その計算のステータスを返します。このとき `fm_get_last_error_context` には `edit=applied` が入ります。0.20 より前は、各関数自身の検査のステータスだけを返していました。
- 再計算の中やホスト関数のコールバックから呼んだカウント対象の編集は、計算モードにかかわらず `FM_STATUS_GRAPH_RECALC_REENTRANT`（4005）を返し、何も適用しません。0.19 では進捗コールバックからの呼び出しが適用されていました。編集はコールバックの外へ移してください。
- カウント対象の編集は、戻る前に呼び出し元のスレッドで反復計算の進捗コールバックとホスト関数のコールバックを実行することがあります。
- `fm_workbook_set_calc_mode` もカウント対象の編集です。循環参照を含むブックで `FM_CALC_MODE_AUTO` または `FM_CALC_MODE_AUTO_NO_TABLE` を選ぶと計算し、計算のステータスを返すことがあります。反復計算の設定、プロファイル、固定時刻、日付システム、互換性バージョン、表示桁数での計算の各設定関数も、自動モードの間は同じように計算します。
- `fm_workbook_recalc_parallel` と `fm_workbook_recalc_full_parallel` は、残っていた編集を先に計算したとき、2 回の計算の分を合わせて `out_stats` に報告します。反復計算が無効なとき、循環参照を含む再計算は `thread_count` にかかわらず呼び出し元のスレッドで実行します。

### コマンドライン {#cli-0-20}

- 反復計算が無効なとき、`formulon recalc` は循環参照の箇所に `#REF!` ではなく以前の値を保存します。
- 循環が反復するファイルでは、`recalc` は読み込み時に残った処理の分と再計算の分で 1 回ずつ循環を進めます。`--iterative` を付けると、設定の変更の分でさらに 1 回進みます。
- `formulon eval` は、読み込んだブックを自動モードに切り替える計算が失敗したとき、汎用の失敗ではなくその計算のステータスで終了します。

### 0.20 で追加されたもの {#added-0-20}

- [ホスト関数](/ja/tasks/host-functions)：プログラムから JavaScript、Python、C のいずれかでワークブックに独自の関数を登録できます。応答は同期、非同期、ストリームのいずれでも返せ、結果を待つセルは再計算が結果を反映するまで `#BUSY!` になります。
- ホスト関数は、`_xll.NAME(...)` と書かれたアドイン関数の呼び出しや、リンク先ブックで修飾した呼び出しにも応答し（[数式エンジン](/ja/workbook/formula-engine#qualified-built-in-calls)）、どちらも Excel が保持する形で `.xlsx` と `.xlsb` に保存します。`.xlsb` への保存では、アドイン関数など組み込み ID を持たない関数の呼び出しを保ちます（[XLSB](/ja/workbook/xlsb)）。
- Formulon で作成したブックには、Excel 365 のファイルバージョン、計算 ID、計算機能の一覧が付くため、Excel はキャッシュ値のままファイルを開きます。定義名の本体は先頭の `=` を付けずに保存します（[ファイル形式](/ja/workbook/file-formats#calculation-state-in-a-saved-file)）。
- Windows のドライブや UNC パスへの外部リンクを、Windows 版 Excel が書くターゲットで保存します（[ファイル形式](/ja/workbook/file-formats#external-links-in-a-saved-file)）。

## 0.19 への移行

0.19 では、C ABI、2 つの JavaScript パッケージ、Python パッケージが、同じ名前、同じレコード、同じエラーモデルを持つ 1 つのインターフェースになりました。0.18 向けに書いたプログラムはほぼすべて修正が必要で、その大半は名前の変更です。

[アップグレードガイド](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#overview) はすべての変更を変更前後のコード付きで説明しています。この節では、利用者が対応しなければならない点を、まず全サーフェスに共通する変更、次に各サーフェス固有の変更の順に挙げます。新しい形の背景にある規則は [API の規約](/ja/api/conventions) にあります。

1. 新しいバージョンを指定してインストールします。C から使う場合は再コンパイルも必要です。
2. TypeScript ではコンパイラーを実行します。キーや型の名前の変更は、ほとんどがコンパイルエラーになります。
3. 型のない JavaScript と Python では、ガイドの [名前の対応表](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#name-migration) にある以前の名前をコード内で検索します。実行時にだけ失敗する変更もあります。未知のキーは `TypeError` になり、旧名のキーワード引数を渡した呼び出しも `TypeError` です。
4. テストを実行します。

ガイドには [バインディングごとの手順](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#steps-by-binding) もあります。

### 名前

C、JavaScript、Python のすべての公開関数、型、フィールドが 1 つの命名規則に従い、以前の名前は別名を残さずに削除されました。

- `Col` が残るのは `firstCol` のような座標の名前だけです。`PivotAxis.Col` は `PivotAxis.Column` で、`PivotCellKind.ColumnLabel` や `PivotShowValuesAs.PercentOfColumn` も同様です。
- 単位のあるフィールドは名前に単位を含みます。`zoomScale` は `zoomPct`、余白の `left` は `leftIn`、フォントの `size` は `sizePt` です。

呼び出しの形が変わらない改名はここでは繰り返しません。[名前の対応表](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#name-migration) で調べてください。

### シートハンドル

シート単位の呼び出しはワークブックから `Sheet` ハンドルに移り、シートの引数はなくなりました。

```diff
- wb.setNumber(sheet, row, col, 42)
+ wb.sheet(sheet).setNumber(row, col, 42)
```

```diff
- wb.set_number(sheet, row, col, 42.0)
+ wb[sheet].set_number(row, col, 42.0)  # or wb.sheet(sheet)
```

ワークブック全体を対象にする呼び出し（`save`、`recalc`、`addFont`、`setDefinedName`、`setProfileId` など、シートの引数を取らないもの）は `Workbook` に残ります。

`wb.sheet(key)` について:

- インデックス、名前、`Sheet` のどれでも受け取ります。
- 同じシートには同じオブジェクトを返します。
- ハンドルは追加、コピー、移動、名前の変更をしてもそのシートを指し続けます。
- シートを削除すると `StatusCode.NotFound` を投げます。

テーブル、ピボット、ピボットキャッシュ、グラフ、画像、図形、スライサーも同じようにハンドルです。親は `add*`、`remove*`、`list*` と検索（`ws.table(name)`、`ws.pivot(ref)`、`ws.chart(id)`）を持ちます。`add*` はどれもハンドルを返し、`list*` もハンドルを返すので、`JSON.stringify` の前に `getProperties()` でレコードにしてください。

失敗した呼び出しは、状態を返す代わりに `FormulonError`（Python は `FormulonError` かそのサブクラス）を投げます。一覧はガイドの [Sheet handles](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#sheet-handles) にあります。

### メソッドの形

位置引数の並びはレコードになり、動詞が操作を表します。

| 動詞 | 動作 |
| --- | --- |
| `set<X>(record)` | レコードを置き換える |
| `set<X>(null)` | レコードを削除する |
| `update<X>(patch)` | パッチに書いたキーだけを変える |
| `reset<X>` | 既定値に戻す |

そのため、`setIterative(enabled, maxIterations, maxChange)` は `updateIterative(patch)`、`clearPinnedNow()` は `setPinnedNow(null)`、`removeAutoFilter()` は `setAutoFilter(null)`、`clearRowHeight` は `resetRowHeight` になりました。

パッチや入力レコードの未知のキーは、どの深さでも `TypeError` になります。`null` を受け付けるのは消去できるキーだけです。

ハイパーリンクは覆う範囲をレコードに持ちます。`HyperlinkInput.range` が必須の `setHyperlink(link)` が `addHyperlink` と `addHyperlinkRange` に代わりました。

- 範囲がちょうど一致するリンクはその場で置き換え、それ以外は追加します。
- `removeHyperlink(range)` は範囲と交わるリンクをすべて削除します。
- `setHyperlink(cell, null)` はなくなりました。
- 設定すると範囲に Excel の「ハイパーリンク」セルスタイルが付き、削除すると既定の書式に戻ります。

行と列の範囲は、挿入と削除も含めて両端を含む `(first, last)` の組です。

```diff
- ws.insertRows(3, 2)  // two rows at index 3
+ ws.insertRows(3, 4)  // rows 3 to 4, inclusive
```

キーを持つオブジェクトはそのキーで指定します。

- `addCfRule` はルールの `CfRuleId` を返します。
- 入力規則とスパークライングループには ID があります。
- 保護範囲は名前で探します。
- 位置のある一覧では、位置での指定も使えます。

描画オブジェクトとテーブルについて:

- 描画オブジェクトの配置は入れ子の `anchor` 1 つにまとまり、どの種類の描画オブジェクトでも `drawing.update({ name, description, hidden, anchor })` が `rename` と `setAnchor` の代わりになります。
- テーブルの列の集計と計算列の数式は `table.update({ columns })`（Python は `update(columns=[TableColumnPatch(...)])`）で設定し、`setColumnTotals` と `TableColumnTotalsInput` はなくなりました。`i` 番目の要素が `i` 番目の列を変更します。

ピボットについて:

- キャッシュのインデックスに結び付けるピボットのアイテムは `pivot.addFieldItem(field, { cacheIndex }, { visible: false })` です。
- ピボットキャッシュのワークシートソースは `{ range, sheet, name }` です。削除するには `null` を渡します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const cache = wb.addPivotCache()
  cache.setWorksheetSource({ range: 'A1:C10', sheet: 'Sheet1' })
  console.log(JSON.stringify(cache.getWorksheetSource().range.rect)) // {"firstRow":0,"firstCol":0,"lastRow":9,"lastCol":2}
  cache.setWorksheetSource(null) // clears the source
  console.log(cache.getWorksheetSource()) // null
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import PivotWorksheetSourceInput, Workbook

with Workbook.create_default() as wb:
    cache = wb.add_pivot_cache()
    cache.set_worksheet_source(PivotWorksheetSourceInput(range="A1:C10", sheet="Sheet1"))
    print(cache.get_worksheet_source().range.rect)  # CellRect(first_row=0, first_col=0, last_row=9, last_col=2)
    cache.set_worksheet_source(None)  # clears the source
    print(cache.get_worksheet_source())  # None
```

:::

以前の呼び出しとの対応は、ガイドの [Method shape changes](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#method-shape-changes) にあります。

### 列挙型

「なし」を表していたメンバーは削除され、そのフィールドは `null`（Python は `None`）を返します。凡例のないグラフは `ChartLegendPosition.None` ではなく `legend: null` です。`ChartTitleKind.None` と `ChartAxisCrosses.Absent` も同じく削除されました。こうしたメンバーを削除すると、同じ列挙型の残りのメンバーの番号も変わります（`ChartLegendPosition`、`ChartAxisCrosses`）。保存した番号は、列挙型を通して読み直してください。

いくつかの列挙型は、ファイル形式の既定値が 0 になるように番号が振り直され、機能ごとに別だった表は 1 つにまとまりました。

- `AnchorKind` と `AnchorEditAs` は `Default` から、`PivotSortOrder` は `Manual` から始まります。
- `ComparisonOperator` は条件付き書式、入力規則、AutoFilter で共通です。
- `ChartBlanksAs` と `SparklineEmptyCells` は `BlanksAs` になりました。
- `PivotDateGrouping` は `PivotDatePeriod` になりました。`PivotDatePeriod` のメンバーは、秒から年までのビットフラグです。
- `PivotFilterType` は `PivotFilterKind` になりました。
- `WorkbookFormat` に `Unknown` はなくなり、`Xlsx` と `Xlsb` は 0 と 1 です。
- `ChartPlotType.Chartex` は `Extended` です。

メンバー名ではなく番号を保存しているコードは意味が変わるので、メンバーと比較してください。

閉じた集合を表していた文字列（`TableTotalsRowFunction`、`TableStyleElementType`、`ChartTickLabelPosition`、`ChartDomain`、カスタムアイコンの `iconSet`）は数値になり、文字列を渡すと `TypeError` です。`ChartInsertKind` は削除されました。

```diff
- ws.addChart({ kind: ChartInsertKind.Column, source: 'A1:B5' })
+ ws.addChart({ type: ChartPlotType.Bar, barDirection: ChartBarDirection.Column, range: 'A1:B5' })
```

ステータスコードの変更:

- `StatusCode.SheetIndexOutOfRange` と `InvalidSheetName` は 10 と 11 に移り、`IndexOutOfRange`（13）が新設されました。
- `SheetCountLimitExceeded` は廃止されました。シート数の上限を超えると `SecurityResourceLimit` になります。
- どの呼び出しも返さなかったコードは削除され、`ThreadedCommentInvalid` は廃止されました。
- `kIoFileTooLarge` と記されていたステータス 5002 も廃止です。予算を超える入力、大きすぎるアーカイブのエントリ、多すぎるアーカイブのパーツなど、Excel の制限ではないエンジン独自の上限はすべて `SecurityResourceLimit`（6005。Python は `SecurityError`）になります。`IoZipBomb` のままなのは圧縮率の検査だけです。

新しい番号はガイドの [Enums](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#enums) にあります。

### 結果のフィールド

値がないことは、どの読み取りでも `null`（Python は `None`）で表します。以前は `-1`、空文字列、または `has...` フラグと組の値でした。`field.axis === -1` のような判定は、今は常に偽になり、エラーにもなりません。

```diff
- if (field.axis === -1) placeOnRows(field)
+ if (field.axis === null) placeOnRows(field)
```

- 矩形を 1 つ持つフィールドは `range`、複数持つフィールドは `ranges` です。`rect` と `ref` は廃止されました。
- 1 つのセルは `cell` や `topLeft` のようなフィールドの `CellAddress` です。
- 定義名の `localSheetId` は `scope` になりました。
- 塗りつぶしの `fg`、`bg`、`fgArgb`、`bgArgb` は `foreground` と `background` になりました。
- 色は罫線の各辺も含めて、`ColorSpec` に代わる 1 つの `Color` レコード（`kind`、`argb`、`theme`、`tint`、`indexed`）です。
- グラフと図形の塗りと線の色は `DrawingColor` で、このレコードを `base` に持ち、DrawingML の `transforms` と、Excel が描く色 `resolved` を加えたものです（[グラフ](/ja/workbook/charts#paint)）。

変わったフィールドはガイドの [Result fields](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#result-fields) にあります。

### A1 アドレスとブロックアクセス

アドレス:

- セルの引数を取るメソッドは `(row, col)` と A1 形式の文字列のどちらも受け取ります。
- 矩形を取るメソッドは `CellRect` のほかに `'A1:B2'` も受け取ります。行や列の範囲には `'2:5'` や `'B:D'` も使えます。
- シート名の付いた文字列や、1 つのセルを取る場所に渡した範囲は `InvalidArgument` です。

ブロックの読み書き:

- `Sheet.get` と `Sheet.set` は削除され、Python では `ws["A1"]` と `ws[row, col]` でネイティブな値を読み書きします。
- `getValues(range)` と `setValues(a1, values)` はブロックを 1 回の呼び出しで読み書きし、件数とインデックスの組だった取得は 1 つの `list*` 呼び出しに置き換わりました。
- 読み取りはネイティブな値を返します（タグ付きの `Value` は `getTypedValue`）。
- `setValue` や `ws[...] =` で書いた `=` で始まる文字列は数式になります。利用者から受け取った文字列は `setText` で書いてください。

詳しくはガイドの [A1 addresses and block access](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#a1-addresses-and-block-access) にあります。

### 全サーフェス共通の変更 {#changes-on-every-surface}

ここは JavaScript、Python、C のすべてに当てはまります。名前は JavaScript のものを使い、Python と C の名前は[命名規則](/ja/api/conventions)に従います。

#### エラーにならずに変わった動作

0.18 で動いていたコードは、そのまま動き続けますが、結果が変わります。

##### シート、ビュー、保護 {#changed-sheets}

- シートの保護フラグは `allow*` になり、置き換えた 0.18 のフィールドと意味が逆です。0.18 の `formatCells: 1` は書式設定を保護しましたが、今は `allowFormatCells: false` が保護します。引き継ぐ値はすべて反転してください。`enabled` フィールドはなくなり、保護を解除するには `setSheetProtection(null)` を呼びます。
- `Sheet.move(insertBefore)`（Python は `move`、C は `fm_workbook_move_sheet(wb, from_index, insert_before)`）が `moveSheet(from, to)` に代わります。引数は、現在の並びで数えた、その手前に挿入するシートの位置で、末尾にするには `null` を渡します。3 枚のシートで 0.18 の `moveSheet(0, 2)` は先頭のシートを最後に移しましたが、`move(2)` は真ん中に移します。下の例を参照してください。
- 新しいワークブックの最初のシートが選択されたタブになります（`getView().tabSelected` が `true`）。0.18 では `false` でした。
- `<bookViews>` のないワークブックの `activeSheet()` は、最初の `tabSelected` のシートではなく最初のシートです。読み込みでは Excel の開くときの規則を当てはめます。非表示のアクティブシートは再表示し、完全非表示のアクティブシートは最初の表示シートにアクティブを渡し、選択されていないアクティブシートは唯一の選択されたタブになります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
wb.addSheet('B')
wb.addSheet('C')
// 0.18: wb.moveSheet(0, 2) moved Sheet1 to the end.
wb.sheet('Sheet1').move(null)
console.log(wb.listSheets().map((s) => s.name).join(',')) // B,C,Sheet1

const ws = wb.sheet('B')
// 0.18: { formatCells: 0, ... } allowed formatting.
ws.setSheetProtection({ allowFormatCells: true })
console.log(ws.getSheetProtection().allowFormatCells) // true
```

```python run [Python]
from formulon import SheetProtectionInput, Workbook

with Workbook.create_default() as wb:
    wb.add_sheet("B")
    wb.add_sheet("C")
    # 0.18: wb.move_sheet(0, 2) moved Sheet1 to the end.
    wb["Sheet1"].move(None)
    print(",".join(s.name for s in wb.list_sheets()))  # B,C,Sheet1

    ws = wb["B"]
    # 0.18: SheetProtection(format_cells=False, ...) allowed formatting.
    ws.set_sheet_protection(SheetProtectionInput(allow_format_cells=True))
    print(ws.get_sheet_protection().allow_format_cells)  # True
```

:::

##### セルと書式 {#changed-cells}

- 行、列、セルの挿入で、値、数式、ノート、塗りつぶし、罫線、結合がシートの外へ押し出される場合は、`PreconditionFailed` で失敗し、何も変更しません。0.18 は、はみ出したものを捨てていました。
- 独自の書式を持たないセルへの `setBlank` はセルを削除するので、一覧にも件数にも現れなくなり、そのセルの `getCellXfIndex` は `null` になります。0.18 は空白のセルを残していました。行全体や列全体に対する `setRangeXfIndex` は、セルごとに空白のセルを作る代わりに行や列の書式を書き込むので、そこでも `getCellXfIndex` は `null` です。`snapshotRangeXfs` はキャプチャーのバージョン 2 を書き出し、0.18 はこれを復元できません。
- 保存時に、セル書式のインデックスを Excel と同じ規則で振り直します。同じ書式は 1 つにまとめ、使われていない書式は除きます。
  - 保存して開き直したワークブックでは、同じセルの `getCellXfIndex` が以前と違う値を返すことがあります。インデックスが指す書式そのものは変わりません（[保存されるファイルのセル書式](/ja/workbook/file-formats#cell-formats-in-a-saved-file)）。
  - 差分書式は、ファイル内のどこかが参照しているときだけ、参照するものごとに 1 つのレコードとして書き出すので、読み直したファイルの `dxfIndex` も異なることがあります。開いているワークブックのインデックスは変わりません。
- Mac プロファイルでは、列の寸法が Mac 版 Excel に従います。`getWidthModel`、`convertColumnCharsToPt`、`getCellRectPt`、`CELL("width")`、描画のアンカーは Mac の幅モデルとプロファイルの Normal フォントを使います。0.18 は、どのプロファイルでも Windows のモデルを使っていました。
- 書式、アウトラインのレベル、非表示のいずれかがあり、独自の幅を持たない列は、シートの既定の幅で `customWidth` を付けずに保存するようになりました。既定の書式しか持たない列は書き出しません。0.18 はこうした列を幅なしで書いていたため、Excel で幅 0 の非表示の列として開くことがありました。0.19 で保存し直すと幅が書き込まれます。
- family、charset、scheme のいずれも持たないフォントは、ファイルの読み込み時と、`setDefaultFont`、`setFont`、`addFont` に渡したときに補われるため、`getFont` は補った値を返します（`family` のない `游ゴシック` は charset 128 になり、`ja` プロファイルでは family 3 になります）。0.18 では保存したファイルにだけ補った値を書き、`getFont` は値なしを返していました。
- テーマにリンクしたフォント（`scheme` が minor か major）は、読み込み時、設定・追加・部分更新したとき、テーマが変わったとき、プロファイルが変わったときに、プロファイルの文字体系に対するテーマのフォント名（`ja`、`ko`、`zh`、`th` 以外のプロファイルでは Latin のフォント）を受け取ります。0.18 では保存されていた名前を保ち、そのまま保存していました。
  - 読み込んだ直後の `getFont` はテーマのフォント名を返し、`scheme` と別の名前を持つレコードを設定するとテーマのフォント名で保存されます。
  - `profileId` を指定せずに読み込んだ日本語のブックは、テーマにリンクしたフォントを既定の `en_US` のプロファイルで読むため、ブックを作成したときのプロファイルを渡してください。
- Excel が保存できる値であるフィールドでは、`''` はそのまま値として扱います。`setComment` に空のテキストを渡すと空のテキストのメモになります（0.18 はメモを削除していました。削除するには `null` を渡します）。条件付き書式の `text` に `''` を渡すと空の比較値になり、エラー以外のすべてのセルが一致します。スライサーの `caption` に `''` を渡すと、省略したときと同じく列名になります。

##### 条件付き書式、入力規則、スパークライン {#changed-cf-validation}

- ファイルに `displayEmptyCellsAs` のないスパークライングループは、Excel と同じようにゼロとして読み取ります。0.18 は空白として読み取っていました。
- 行、列、セルを挿入すると、条件付き書式と入力規則は、挿入したセルの直前のセル（右方向の挿入では同じ行、それ以外は同じ列）を対象にしていた場合、Excel と同じく挿入したセルにも広がります。0.18 は挿入したセルを対象に含めませんでした。削除では何も広がらず、スパークライン、保護範囲、結合、テーブルは広がりません。
- ファイルを開くと、条件付き書式のルールを Excel と同じ方法で統合するので、`listCfRules()` はファイルに記載されたルールより少ない数を返すことがあります。また、各ブロックの範囲を Excel が開くときと同じ形に書き直すので、ルールの `ranges` がファイルと異なることがあります。評価結果は同じです。0.18 はすべてのルールと範囲を保存されたまま保持していました。
- 入力規則の `allowBlank`、`showInputMessage`、`showErrorMessage` の既定は `true` になり、新しいテーブルとピボットはワークブックのテーブルスタイルの既定値を使います。
- データバーまたはカラースケールのルールを 1 つだけ含む条件付き書式のブロックは、最初の範囲の片が 1 セルのとき、Excel と同じく開くたびに最初の 2 つの片を入れ替えるようになりました。`B2 B3` と保存されたブロックは `B3 B2` として読み込まれます。0.18 は保存された順を保っていました。このようなルールを複数含むブロック、アイコンセット、ピボットに属するブロック、拡張の内容を持つルールは保存された順を保ちます。
- 保護範囲のセキュリティ記述子は、渡したテキストではなく Excel が保存する表記（SID の別名は大文字、所有者、グループ、DACL の順、権限はトークン）で読み戻されるようになりました。Excel が捨てる記述子は `null`（Python は `None`）として読み戻されます。0.18 は渡したテキストをそのまま返していました。

##### テーブルとピボット {#changed-tables-pivots}

- テーブルの見出しセルにテキストを書くと、Excel と同じように列名が変わります。0.18 は列名を変えませんでした。
- 構造化参照は、Excel の数式バーが表示する形で読み戻されます。`=Tbl[[#This Row],[a]]` は `=Tbl[@a]` と読み戻されます。
- `removeTableStyle` は、そのスタイルを使っていたテーブルとピボットテーブルをすべて、それぞれの種類の既定のスタイルに移します。0.18 は、削除したスタイルの名前をそのまま残していました。
- `table.update({ totalsRow: true })` は最後のデータ行を上書きせず、テーブルを 1 行広げます。集計行をオンにすると、一度も表示していないテーブルには Excel と同じ既定値が入ります。`table.update({ headerRow: false })` は、以前はフラグを切り替えるだけでしたが、見出しのセルを削除し、範囲を縮めるようになりました。[見出し行をオフ・オンにする](/ja/tasks/tables#header-row)を参照してください。
- ピボットの編集、`cache.refresh()`、`pivot.project()` でレポートが使用中のセルやシートの端を越えて広がる場合、変更は適用され、レポートはブロックされます。起点のセルは `#SPILL!` を表示します。以前は失敗するか、上書きしていました。ピボットの軸に置いたフィールドはその時点で項目を並べ、並んでいる項目に `addFieldItem` を呼ぶと `AlreadyExists` を投げます（[レポートがブロックされたとき](/ja/workbook/pivots#blocked-report)）。
- `refreshOnLoad` の付いたピボットキャッシュは、読み込んだワークブックを最初に読む、編集する、計算する、保存する前にソースから更新されるので、ラベルや値がファイルのレコードと異なることがあります。キャッシュが読むシートを削除してもキャッシュとそのピボットは残り、そのあとの更新は `PreconditionFailed` で失敗します。0.18 はこれらを削除していました。
- 名前を `''` にして追加したデータフィールドは、Excel が保存するのと同じく空の見出しを保持します。0.18 ではソースのフィールドから名前を付けていました。自動で名前を付けるには、名前を省略します（`null`、`None`、`NULL`）。

##### グラフと画像 {#changed-charts-pictures}

- セル内の画像を持つセルは、独自の値の種類 `ValueKind.Picture`（`pictureId` を持ちます。ネイティブな値の読み取りは `ExcelPicture` を返し、Python は `ValueKind.PICTURE`、C は `FM_VALUE_KIND_PICTURE`）として読まれ、それを読む数式もその値を受け渡します（`=E2`、`TYPE` は 128、`COUNTA` は数えます）。
  - 0.18 はこうしたセルを `#VALUE!` と読んでいたので、すべての `kind` を分岐する `switch` には新しい場合が必要です。
  - 画像は `Workbook.getCellPicture(pictureId)`（Python は `get_cell_picture`、C は `fm_workbook_get_cell_picture`）で読み、`formatValue` はこの種類を `InvalidArgument` で拒否します（[Picture values](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#picture-values)）。
- グラフの線のシステム破線と長破線は、`ChartLineDash` の専用の値 `SysDot`、`SysDash`、`LgDash`、`LgDashDot`、`LgDashDotDot`、`SysDashDot`、`SysDashDotDot`（5〜11）として読みます。0.18 では `Other` と読んでいました。`Other` を基本以外の破線全般として扱っていたコードは、新しい値も判定してください。
- グラフと図形の塗りと線の `color` は、0.18 の ARGB の数値ではなく `DrawingColor` として読みます。Excel が描く色は `color.resolved.argb`、保存されている色は `color.base` と `color.transforms` で読みます。`tint` 付きで書いた `Theme` の色は、`lumMod` / `lumOff` の変換として読み戻されます。
- `getChart` / `get_chart` は別の呼び出しになりました。0.18 の `wb.getChart(sheet, objectId)`（Python は `get_chart(...)`）は `ws.chart(objectId).getProperties()`（Python は `.get_properties()`）です。`ws.getChart()`（Python は `ws.get_chart()`）は引数を取らず、グラフシートのグラフのハンドルを返し、ほかのシートでは `null`（`None`）を返します。

##### 数式のテキストと入力 {#changed-formula-text}

- 読み戻した数式のテキストは、Excel が `=` を表示する場所では先頭に `=` が付きます（`getFormulaR1C1`、条件付き書式と入力規則の数式、集計行と計算アイテムの数式、`getLambdaText`）。入力は `=` があってもなくても受け付けます。
- `.xlsx` ファイルから読み込んだセルの数式は、Excel がファイルを開くときと同じく表記が直されます。`sum(a1)` と保存されたセルは `=SUM(A1)` として読み戻され、保存もその表記になります。共有数式と配列数式も対象で、キャッシュされた値は保たれます。定義名、条件付き書式、データの入力規則、テーブルの列の数式は、保存されている文字列のままです。`getFormula` の結果をファイルの文字列と比べていたコードには、直された表記が返ります。
- 入力した数式も同じ表記になります。関数名、参照、`TRUE` / `FALSE`、エラーのリテラルは大文字になり、名前は保存されている綴りになるので、`setFormula('A1', '=sum(b1)')` は `=SUM(B1)` と読み戻されます。
  - どのシートも既存のリンクも指さないシートの修飾は、Excel と同じくその名前のブックへの外部リンクになります。`=Nope!A1` はリンクを 1 つ追加し、`=[Nope]Nope!A1` と読み戻され、評価結果は引き続き `#REF!` です。
  - 外部リンクを数えるコードや入力した文字列と比べるコードには、この違いが現れます（[Formula entry](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#formula-entry)）。
- `.xlsx` に保存された数式で、Excel 2007 より後に追加された関数が `XLOOKUP(...)` や `let(...)` のように `_xlfn.` 接頭辞なしで書かれている場合は、Excel 365 と同じくその名前のユーザー定義関数の呼び出しとして読み込みます。結果は `#NAME?` になり、`=@XLOOKUP(...)` と表示され、`_xludf.XLOOKUP(...)` として保存されます。0.18 は組み込み関数を呼び出していました。
  - セルの数式、定義名、条件付き書式、データの入力規則の数式が対象で、`ANCHORARRAY` は引き続き組み込み関数として読み込みます。
  - `.xlsx` ファイルを自前で書き出すコードでは、Excel と同じく、これらの関数を `_xlfn.` 接頭辞付きで保存し、Excel が使う箇所では `_xlfn._xlws.` や `_xlpm.` も付けてください。
- 後ろのシートから前のシートへ向けて入力した 3D 参照の範囲は、シート見出しの順で読み戻されるようになりました。`=SUM(Sheet3:Sheet1!A1)` は `=SUM(Sheet1:Sheet3!A1)` になります。0.18 は入力した順のままでした。値は変わりません。`getFormula` の結果を入力した文字列と比べるコードは、並べ直された範囲を前提にしてください。

##### 定義名 {#changed-defined-names}

- セルや範囲に束縛された定義名は、集計関数の引数ではその参照として読まれ、参照を直接書いた場合と同じく、その先の文字列や論理値のセルは無視されます。文字列のセルを `TextCell` と名付けた場合、`MAX(TextCell)` は `0`、`MIN(TextCell,3)` は `3` です。0.18 はこの名前を直接の引数として扱い、文字列では `#VALUE!` を返し、`TRUE` を `1` として数えていました。定数値に束縛された名前は引き続き直接の引数です。
- ファイルから読み込んだ定義名で、`Sheet1!$A$1,Sheet1!$B$1` のように括弧のないカンマ区切りの定義は、両方の範囲を指す 1 つの参照になりました。`A1` が `4`、`B1` が `6` のとき、そのような名前 `U` に対する `=SUM(U)` は `10`、`=INDEX(U,1,1,2)` は `6` です。0.18 は名前の文字列を保ったまま、`#NAME?` と `#REF!` を返し、`setDefinedName` はこの定義をステータス 1000 で拒否していました。現在は書いたとおりに保存します。
- `_xlnm.` 接頭辞なしで入力した組み込みの名前は、組み込みの名前として解決されます。`Sheet1` の印刷範囲が `A1:B3` のとき、`=ROWS(Print_Area)` は `3` で、`_xlnm.Print_Area` として保存されます。0.18 は `#NAME?` を返していました。数式のテキストでは組み込みの名前を接頭辞なしで表示するようになり、保存された `=ROWS(_xlnm.Print_Area)` は `=ROWS(Print_Area)` として読み戻されます。`getFormula` の出力を解析するコードは、接頭辞なしの形も受け付ける必要があります。`=AREAS(NoSuchName)` は `#NAME?` です。0.18 は `#VALUE!` を返していました。
- 定義名を含む数式のテキストが変わりました。値は変わりません。
  - シートで修飾した名前で、そのシートに定義がないもの（ブック全体の名前 `wbn` に対する `=Sheet3!wbn` など）は `[0]!wbn` として保存され、ブックに場所（`setLocation`）があれば `[0]` の部分をファイル名にして、なければ `=[0]!wbn` のまま読み戻されます。0.18 は `=Sheet3!wbn` のままでした。
  - 何も参照しない組み込みの名前は正規の綴りで読み戻されるため、`=ROWS(print_titles)` は `=ROWS(Print_Titles)` になります。
  - `localizeFormula` は組み込みの名前をロケールの綴りで書き出し、`mac-365-de_DE` で `=ROWS(_xlnm.Print_Area)` は `=ZEILEN(Druckbereich)` になります。0.18 は `=ZEILEN(_xlnm.Print_Area)` を返していました。
  - 数式のテキストを比較するコードは、これらの形を前提にしてください。
- ファイルから読んだセルの数式にある接頭辞なしの組み込みの名前は、その名前を英語で綴るプロファイル（en_US や ja_JP など）でブックを開いたとき、組み込みの名前を参照するようになりました。`Sheet1` の組み込みの名前 `Criteria` が `$A$1:$A$3` のとき、読み込んだ `=ROWS(Criteria)` は ja_JP で `3` になります。0.18 はどのプロファイルでも `#NAME?` を返していました。
  - de_DE のように別の綴りを使うプロファイルでは、同じ綴りのユーザー定義の名前がない限り `#NAME?` のままです。
  - `canonicalizeFormula` はローカルの組み込みの名前を `_xlnm.` の付いた形に変換するようになり、`mac-365-de_DE` で `=ZEILEN(Druckbereich)` は `=ROWS(_xlnm.Print_Area)` になります。0.18 は `=ROWS(Druckbereich)` を返していました。
- プロファイルのロケールで組み込みの名前を表す綴りを `setDefinedName` に渡すと、その組み込みの名前として保存されるようになりました。
  - アクティブなワークシートが `Sheet1` のとき、en_US や ja_JP の `Print_Area`、de_DE の `Druckbereich` に `Sheet2` を指す数式を渡すと、`Sheet1` のスコープに `_xlnm.Print_Area` として保存され、`Sheet1` の `getPrintArea()` で読めます。0.18 は入力した名前のままブック全体のスコープに保存し、どのシートの印刷範囲も空でした。
  - ブック全体のスコープで新しく設定した `Print_Area` と `Print_Titles` は、数式がどのシートを指していてもアクティブなワークシートのローカルな名前になり、アクティブなシートがグラフシートのときはブック全体のスコープのままです。
  - アクティブなシートがダイアログシートやマクロシートのとき、またはワークシートではないシートのスコープで設定したときは `InvalidArgument` で失敗します。
  - ほかの組み込みの名前は指定したスコープに組み込みの名前として保存されます。
  - `getDefinedName` と `removeDefinedName` は入力した綴りで保存された項目を見つけます。
  - 渡した名前で読み直すコードは、名前とスコープが変わることを前提にしてください。保存先のキーは `resolveDefinedNameKey(input)` で取得できます。
- `Workbook.load(bytes, { profileId })` は、`_xlnm.` なしで保存されていても、そのプロファイルのロケールで組み込みの名前を表す綴りの定義名を組み込みの名前として読み込み、その名前を指す数式もそれに従います。ただし、その組み込みの名前がすでにその名前のスコープから見えている場合は除きます。ブック全体のスコープの `Druckbereich` は de_DE で `_xlnm.Print_Area` として読み込まれ、`=ROWS(Druckbereich)` は `=ROWS(Print_Area)` と読み戻されます。en_US、ja_JP、既定のプロファイルでは通常の名前のままです。0.18 はどのプロファイルでも通常の名前のままでした。

##### 外部リンクと保存済みの値 {#changed-external-links}

- 読み込んだワークブックは、Excel と同じ場合に保存済みの値を保ちます。対象は、Manual モードで保存されたファイルと、現在の Excel の付ける `calcId` を持ち `fullCalcOnLoad` のない Auto モードのファイルです。
  - 再計算待ちで始まるのは、ファイルが再計算の印を付けた数式とキャッシュ値を持たない数式だけです。
  - 0.18 はどちらのモードでも読み込んだ数式をすべて再計算待ちにしていたため、最初の読み出し、保存、`recalc()` ですべて再計算していました。
  - 別の Excel のバージョンで保存されたファイル、`calcId` のないファイル、`fullCalcOnLoad` を持つファイルは、引き続きすべて再計算します。
- `[Book.xlsx]Sheet1!#REF!` のような、別のブックの削除されたセルへの参照は、同じブック内の `Sheet1!#REF!` と同じ `#REF!` の値として読まれます。`COUNTA` はこれを数え、`SUM` は `#REF!` を返します。0.18 は入力時に解析エラーで拒否し、読み込んだファイルの数式にあると `#NAME?` になっていました。
- ブック単位で保存された外部参照 `[1]!#REF!` の読み込みが変わりました。リンク先が `/data/ExtSource.xlsx` のような絶対パスのとき、`[1]!#REF!`、`=COUNTA([1]!#REF!)`、`=ISERROR([1]!#REF!)` はそれぞれ `#REF!`、`1`、`TRUE` です。0.18 はこれらのセルをすべて `#NAME?` にしていました。また、どのリンクでも数式のテキストは Excel が保存する形と同じく、ファイル名のシートを指すようになりました。`=COUNTA([ShortBook1.xlsx]ShortBook1!#REF!)` は 0.18 では `=COUNTA(ShortBook1.xlsx!#REF!)`、`=COUNTA('/data/[ExtSource.xlsx]ExtSource'!#REF!)` は 0.18 では `=COUNTA('/data/ExtSource.xlsx'!#REF!)` と読み戻されていました。
- 保存時に、Excel の保存と同じく、ブック内のどこかが参照している外部リンクだけを、位置にかかわらず書き出し、1 から振り直すようになりました。リンクのパートと、数式や定義名にある `[n]` は新しい番号に変わります。0.18 は読み込んだリンクをすべて書き出していました。
  - 定義名だけが参照しているリンクは残ります。
  - 保存されたまま書き戻す内容と OLE や DDE のリンクは、それらが指す最大の番号までのリンクを残し、バイナリのマクロシートやダイアログシート、または解析できない数式を含むブックはすべてのリンクを残します。
  - モデルはすべてのリンクを保持するので `listExternalLinks()` は変わらず、変わるのは書き出したファイルだけです。保存したファイルの `[n]` を読むコードは、番号が変わることを前提にしてください。
- 読み込んだブックは、Excel が開くときと同じく、外部リンクを最初に使われた順に番号付けするようになりました。定義名、アクティブシートのセルの数式、ほかのシートの数式をタブの順にたどります。0.18 はファイルに保存された順を保っていたので、数式テキストの `[n]` と `bookNumber` はファイルと異なることがあります。
- `.xlsb` で保存して読み直したブックで、更新に失敗し行を持たないとして保存された外部シートに対する範囲や 3-D 範囲は `#REF!` になります。そのシートの単一セル参照と `.xlsx` での保存・読み直しは以前から同じ結果でした。0.18 はこの範囲を空のキャッシュとして読んでいました。

##### 関数と検索の動作 {#changed-functions}

- `LEN`、`MID`、`FIND`、`SEARCH`、`REPLACE` は、絵文字のような基本多言語面の外の文字を、プロファイルではなくワークブックの[互換性バージョン](/ja/workbook/calculation-settings#compatibility-version)に従って数えます。新しいワークブックと、バージョン 2 を持つファイルでは 1 文字です。バージョンを持たないファイルと、バージョン 1 を持つファイルでは 2 文字です。以前は Windows のプロファイル（既定の `win-365-en_US` を含む）ではどこでも 2 文字、Mac のプロファイルではどこでも 1 文字と数えていました。
- `WORKDAY` 系の関数（`WORKDAY`、`WORKDAY.INTL`、`NETWORKDAYS`、`NETWORKDAYS.INTL`）は、開始日、日数、終了日の引数が `=WORKDAY(45292,{1,2})` や `=WORKDAY(45292,A1:A2*1)` のような配列のとき、要素ごとに結果を返します。0.18 はこれらに対して `#VALUE!` を 1 つだけ返していました。`.INTL` 形式の週末の引数は、配列でも参照でも要素ごとに計算します。開始日、日数、終了日の引数に `=WORKDAY(45292,A1:A2)` のように複数セルの参照を渡した場合は、引き続き `#VALUE!` を返します。
- `TAKE` と `DROP` の行数や列数に配列や複数セルの参照を渡すと、数ごとに 1 つの結果を返し、各結果はその数で取り出した部分の左上のセルになります。`=TAKE({1,2;3,4},{1;2})` は `{1;1}` を返し、何も残らない要素は `#CALC!` です。0.18 はこれらに対して `#VALUE!` を 1 つだけ返していました。
- 動的配列の印なしで保存された数式で、配列を受け付ける引数にある配列定数や配列定数に対する演算は、最初の要素だけに縮められなくなりました。そのため Excel と同じ結果を返し、`getFormula` もその位置に `@` を付けません。たとえば `SUM(COUNTIFS(A1:A5,{">","="}&0,B1:B5,{"<","<"}&5))` は条件の組をすべて数えます。0.18 は最初の組だけを数え、`@{">","="}&0` と表示していました。
- スピルしない数式に対するスピル演算子（`B1` が `=1+1` のときの `B1#` など）は、その数式の値を 1 セルの領域として読み、`ROWS` と `COLUMNS` は `1` を返します。0.18 はどちらも `#REF!` を返していました。定数が入った起点セルは引き続き `#REF!` です。
- `VLOOKUP`、`HLOOKUP`、`XLOOKUP` で `0` を検索しても、空白のキーには一致しなくなりました。0.18 では、`A1` が空白のとき `=VLOOKUP(0,A1:B3,2,FALSE)` と `=XLOOKUP(0,A1:A3,B1:B3)` が空白の行を返していました。`VLOOKUP`、`HLOOKUP`、`MATCH`、`LOOKUP` で空白または省略した検索値は数値の `0` として扱われ、`0` のキーを見つけます。0.18 では、空白の検索値を渡した `VLOOKUP` は空白のキーの行を返し、`MATCH(<空白>,A1:A3,0)` は `#N/A` を返していました。`XLOOKUP` と `XMATCH` は、引き続き空白の検索値で空白のキーを見つけます。
- Excel が保存した、省略可能な引数（`_xlop.b` として保存）を持つ `LAMBDA` は、`[b]` として読み込まれ、計算されるようになりました。0.18 は保存されたままの `_xlop.b` を表示し、再計算すると呼び出し方に応じて `#VALUE!` か `#NAME?` を返していました。
- `SHEET(Table1[])` や `SHEET(Table1[Feb])` のようにテーブルの構造化参照を渡した `SHEET` は、Excel と同じくテーブルがあるシートの番号を返します。0.18 は `#VALUE!` を返していました。テーブル参照に対する `SHEETS` は以前から `1` です。
- `=LOOKUP({100;5},A1:A3,B1:B3)` のように配列の検索値を渡した `LOOKUP` は、`VLOOKUP` と同じく各要素を個別に検索し、要素ごとに 1 つの結果をスピルします。0.18 は `#N/A` を 1 つだけ返していました。
- 関数の複数の引数が失敗する場合、Excel と同じく、関数が最初に検査した引数のエラーが結果になります。`=FLOOR("x",1/0)` は文字列による `#VALUE!` です。0.18 は位置にかかわらず、数値に変換できない文字列よりもエラーの引数を優先していたため、同じ数式が `#DIV/0!` を返していました。逆の向きの例として、`A1` が `#N/A` のとき、`=SORT(A1,"x")` はデータのセルの `#N/A` を返すようになりました。0.18 はオプションによる `#VALUE!` を返していました。`UNIQUE` と `EXPAND` も同じように変わりました。
- `GCD`、`LCM`、`MULTINOMIAL`、`IMSUM`、`IMPRODUCT`、`CONCAT` は、`(A1:A2,C1:C2)` のような括弧で囲んだ複数範囲の参照に対して `#VALUE!` を返します。0.18 はすべての範囲を読んでいたため、`A1:A2` が `4`、`6`、`C1:C2` が `8`、`10` のとき、`=GCD((A1:A2,C1:C2))` は `2`、`=CONCAT((A1:A2,C1:C2))` は `"46810"` を返していました。`SUM`、`COUNT`、`AND` は引き続きすべての範囲を読み、`LET` が返す複数範囲の参照も同じように読むようになりました。`A1` が `4`、`B1` が `6` のとき、`=SUM(LET(u,(A1,B1),u))` は `10` です。0.18 は `#VALUE!` を返していました。
- 0.18 では通っていた、行列の引数の中の論理値と、`TEXTSPLIT` の空または省略した区切り文字が `#VALUE!` になりました。`A1` が `TRUE`、`B1:B2` と `A2` が数値、`G1:H2` が単位行列のとき、`=MMULT(A1:B2,G1:H2)` は `#VALUE!` です。0.18 は `TRUE` を 1 として読み、入力をそのままスピルしていました。論理値を含む範囲に対する `MINVERSE`、`MDETERM`、`LINEST`、`LOGEST`、`TREND`、`GROWTH` も同じです。`=TEXTSPLIT("a,b","")` と `=TEXTSPLIT("a,b",)` は `#VALUE!` です。0.18 は `a,b` を分割せずに返していました。
- 空のセルに対する `CELL("contents")` は空として扱われるようになりました。`A1` が空のとき、`=ISBLANK(CELL("contents",A1))` は `TRUE`、`=LEN(CELL("contents",A1))` は `0`、`=CELL("contents",A1)&""` は `""` です。0.18 はそれぞれ `FALSE`、`1`、`"0"` を返していました。数式だけを入力したセルの表示は `0` のままです。
- 閉じたブックへの参照に対する `COUNTBLANK` は、リンクのキャッシュに値がないセルを数えるようになりました。`S!A1` だけがキャッシュされているとき、`=COUNTBLANK([1]S!A1:A5)` は `4` です。0.18 は外部の単一セル、範囲、列全体のいずれでも `#VALUE!` を返していました。`COUNTIF` などの `*IF` 関数は引き続き `#VALUE!` です。
- テーブルの構造化参照は、通常の範囲と同じくどこでも参照として扱われます。
  - `=@Table1[Qty]` は範囲に対する `@` と同じく数式の行と交差し、テーブルの横の行ではその行の値を、テーブルの外の行では `#VALUE!` を返します。0.18 はどの行でも列の先頭の値を返していました。`LET` で束縛したテーブル参照や `TAKE` を通したテーブル参照も同じです。
  - `OFFSET` はテーブル参照を基点に取り、`AREAS`、`CELL`、`ISFORMULA` は参照の範囲を読みます。`=AREAS(Table1[Qty])` は `1`、`=CELL("address",Table1[Qty])` は先頭セルのアドレスになり、`=SUM(OFFSET(Table1[Qty],1,0))` はずらした範囲を合計します。0.18 はこれらと `ISFORMULA` のいずれにも `#VALUE!` を返していました。
  - テーブル参照に対する `N`、`T`、`ISREF` は変わりません。
- `LET`、ラムダの呼び出し、`@` を `:` の端点に使えるようになりました。それぞれ返す参照として読まれ、そのような範囲だけの数式は範囲のセルにスピルします。0.18 は `=A9:LET(a,A2:A4,a)` を `ParserUnexpectedToken`（ステータス 1000）で拒否していました。

#### 拒否されるようになった呼び出し

次の呼び出しは 0.18 では成功していましたが、今はワークブックを変更せずに例外を投げます。

- 結合と重なる範囲への `addMerge`（`AlreadyExists`）、またはテーブル、ピボット、配列数式、データテーブルと重なる範囲への `addMerge`（`PreconditionFailed`）。
- タイトルが `''` の `addChart`。
- 別のテーブルやピボットテーブルに重なる範囲への `addTable`（`PreconditionFailed`）。
- `A1` のようにセル番地として読める名前を指定した `addTable`、および `table` / `pivot` フラグがその種類を除外しているユーザー定義スタイルを指定した `addTable` やスタイルの更新（`InvalidArgument`）。
- 既定の列幅が 255 を超える、既定の行の高さが 409.6 pt を超える、または基準の列幅が小数か 255 を超える `updateFormatDefaults`（`InvalidArgument`）。
- 名前が空か UTF-16 の 255 単位を超える、または矩形が 8,191 個を超える `addProtectedRange` / `updateProtectedRange`（`InvalidArgument`）。
- ソースや日付の範囲が、和集合のように 1 つの参照でも定義名でもない `addSparklineGroup` / `updateSparklineGroup`（`InvalidArgument`）。
- Excel の上限を超える値を渡したセッター。409 pt を超える行の高さ、255 文字を超える列幅、32,767 文字を超えるセルの文字列などです（`InvalidArgument`）。
- 名前を持つコレクションに追加、変更、コピーした名前が、Excel の文字列比較で既存の名前と等しい場合。この比較は大文字と小文字、全角と半角、ひらがなとカタカナを区別しないので、`Budget` と `BUDGET` も、`データ` と `ﾃﾞｰﾀ` も衝突します（`AlreadyExists`）。名前なしの `addSheet()` は `Sheet2`、`Tabelle2` のように未使用の最小の番号を使います。
- バイナリのレコードが保持できない機能を含む `.xlsb` の保存は、新しい `IoFeatureNotWritable`（5028。Python は `IoError`）で失敗し、何も書き出しません。0.18 はその機能を除いて保存していました。エラーのコンテキストの `kind=` が機能を示します。対象は次のとおりです。
  - レコードが保持できない記述子、名前、範囲を持つ保護範囲。
  - 1 つの参照でも名前でもないスパークラインのソース。
  - レコードで表せないピボットテーブルやピボットキャッシュ。
  - 変換できない保存されたままのリッチ値のメタデータ。`.xlsb` から読んだブックの `.xlsx` への保存も止めます。
  - リッチ値を保存されたまま保持するワークブックへの `setCellPicture` も同じように失敗します（[`.xlsb` saves that fail](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#xlsb-saves-that-fail)）。
- シートがすでに持つ ID（大文字と小文字は区別しません）を指定した `addCfRule`（`AlreadyExists`）。0.18 は両方のルールに重複した ID を残していました。`addCfRule` や `updateCfRule` で種類が `AutoMin` か `AutoMax` のカラースケールのしきい値（`InvalidArgument`）と、それを持つルールの `.xlsx` の保存。これらはデータバー用の種類です。
- `kind` のないグラフや図形の塗りと線の色（`TypeError`）。0.18 は色を捨てていました。
- 別の `builtinId` を持つレコードで組み込みのスタイルを指定した `setCellStyle`（`AlreadyExists`）。
- 値フィールドを指さない `sortByField` を渡した `Pivot.updateField`（`NotFound`。0.18 はラベルで並べ替えていました）と、値が日付ではなく数値のフィールドへの `setFieldDateGroup`（`PreconditionFailed`）。
- セル、定義名、条件付き書式、入力規則で、Excel が入力を拒否する数式は、パーサーのステータスと `parseError` で失敗します。
  - 引数が 2 個でない `LARGE`、`SMALL`、`PERCENTILE`、`PERCENTILE.INC`、`PERCENTILE.EXC`、`QUARTILE`、`QUARTILE.INC`、`QUARTILE.EXC`、`TRIMMEAN`、`FVSCHEDULE`。
  - Excel が拒否するそのほかの引数の数と参照だけを取る引数（`=ABS(1,2)`、`=COUNTIF(1,1)`）。
  - `_xlfn.` の有無にかかわらず入力した `ANCHORARRAY(...)` の呼び出し（綴りは `B1#` です）。
  - エラーのリテラル `#CALC!`、`#SPILL!`、`#CONNECT!`、`#BLOCKED!`、`#BUSY!`、`#FIELD!`、`#UNKNOWN!`。

  2 引数の関数のデータは 1 つの範囲か配列定数で渡します。`=LARGE(A1,A2,3)` は `=LARGE(A1:A2,3)` にします。ファイルに保存済みの数式は引き続き読み込め、`setError` は新しいエラーも書き込めます。
- 参照ではなく値を返す呼び出しを `:` の端点にした数式。`=A9:IFERROR(A2:A4,0)` や `=SORT(A2:A4):A9` は `ParserInvalidReference`（1004）で失敗します。そのような数式を保存しているファイルでは数式がそのまま保たれ、`#VALUE!` と評価されます。0.18 はどちらもステータス 0 で受け付け、セルはエラーと評価されていました。
- 別のブックへの参照で、シート名、または範囲のどちらかの端のシート名が UTF-16 で 31 単位を超えるものの入力（セル、定義名、条件付き書式、データの入力規則のどれでも `ParserInvalidReference`）。0.18 は入力したとおりに保存し、`#REF!` と評価していました。ファイルから読み込んだ数式では、そのような名前もそのまま保たれます。
- `=Chart1!A1` や `=SUM(Chart1!A1:B2)` のように、セルや範囲の参照でグラフシートを指す数式の入力（セル、定義名、条件付き書式、データの入力規則のどれでも `ParserInvalidReference`）。0.18 は受け付けて `0` と評価していました。
- ワークシート以外のシートに対する、シートの呼び出しの多くは失敗します（その種類を示す `InvalidArgument`。Python は `InvalidArgumentError`）。
  - 0.18 はこうしたシートでもすべての呼び出しに答えていました。グラフシートやダイアログシートでは、セルの読み取りは空の値を返し、セルへの書き込みは受け付けられて読み戻しも保存もでき、印刷範囲は空として返りました。
  - 0.19 では、セルの読み書きなどワークシート用の呼び出しは失敗します。
  - グラフシートは自身のパーツが保存しているもの（ビュー、見出しの色、ページ設定、余白、ヘッダーとフッター、保護、グラフ）に答え、ワークシートの内容の一覧は空で返します。どの setter が使えるかは[グラフ](/ja/workbook/charts)にあります。
  - `kind`、`getVisibility`、`setVisibility` はどのシートでも使えるので、すべてのシートをたどるコードでは先に `ws.kind` を確認してください。
  - CLI の `paginate` は、グラフシートに対してワークシートが必要だというメッセージで失敗します。0.18 は終了コード 0 でページ数 0 を出力していました。
- ワークシート以外のシートでのビューの変更（`InvalidArgument`）。例外はグラフシートのズームと選択中のタブです。取得したビューと同じ値を渡すパッチは受け付けられ、何も変更しません。
  - ダイアログシート、マクロシート、その他のシートでは、ビューの取得も拒否されます。
  - 0.18 はグラフシートやダイアログシートのビューをワークシートの既定値（ファイルの値ではなくズーム 100）として返し、`setSheetZoom` は成功を返して新しいズームを読み戻しましたが、グラフシートでは保存時に変更を捨てていました。
  - 0.19 はグラフシートのズームをファイルから読み、ズームの変更を保存して、ウィンドウに合わせる設定を解除します。
- ほかのデータフィールドの名前や、フィールドの元の名前またはユーザー設定の名前と重なる名前を指定した `addDataField` / `setDataField`（Python は `add_data_field` / `set_data_field`、C は `fm_sheet_add_pivot_data_field` / `fm_sheet_set_pivot_data_field`。`AlreadyExists`）。0.18 はそのまま保存していました。空や空白だけの見出しも名前として数え、データフィールドが自分の見出しを保つことはできます。
- 0.18 で「なし」と読んでいたフィールドへの `''`（`InvalidArgument`）。ハイパーリンクの `target`（0.18 でブック内のリンクを表す形。`location` と一緒に `null` を渡します）、入力規則の `formula1` / `formula2`、シート・ブック・保護範囲のハッシュ文字列、スレッド形式のコメントの親 ID、条件付き書式のルールの `formula1`（0.18 では `null` と同じくテキストのルールの数式を補っていました）です。フィールドを省略するか、`null`（Python は `None`）を渡します。
- シートの 6 つの XML 設定メソッド（AutoFilter、ページ設定、余白、印刷オプション、ヘッダー / フッター、`sheetPr`）への `''`（0.18 は要素を削除していました）と、グラフの系列のパッチの `name`、`categories`、`x` への `''`（0.18 は参照を削除していました）（`InvalidArgument`）。削除するには `null`（Python は `None`、C は `NULL`）を渡します。
- Excel が保存できる値でないそのほかのフィールドへの `''`（`InvalidArgument`）。対象は次のとおりです。
  - 定義名の `formula`（0.18 は名前を削除していました。`removeDefinedName` を呼びます）。
  - テーブル・ピボット・スライサーのスタイル名と既定のスタイル名、画像・グラフ・図形の名前、ピボットの名前、スパークライングループの `dateAxisRange`、集計行のラベルと数式、ピボットキャッシュのワークシートのソース。
  - Python 0.18 はほとんどのフィールドで `""` を `None` として送り、多くのフィールドの既定値を `""` にしていたので、その既定値に頼っていたコードも同じように失敗します。

  各フィールドの 0.18 と現在の意味は、ガイドの [Empty strings](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#empty-strings) の表にあります。
- 引数でもレコードのフィールドでも、孤立した UTF-16 サロゲートを含む文字列（`BindingUtf8EncodingError`、7002）。0.18 では U+FFFD に置き換えて保存していました。Python では、2 つのコードポイントとして書いたサロゲートペアも拒否されます。JavaScript では文字列の引数やフィールドは文字列だけを受け付けるので、`ArrayBuffer` や 1 バイトの型付き配列は `TypeError` です。どちらのバインディングでも、A1 文字列でも `CellRect` でもない範囲の引数は `TypeError` です。

逆に、`addTable` は空白や重複した見出しに `Column1`、`Column2` のような名前を付けます。0.18 は拒否していました。`setRangeXfIndex` は 134,217,728 セルまでの矩形を受け付けます。0.18 は 1,048,576 を超えると `PreconditionFailed` で失敗していました。それを超える矩形で、行全体でも列全体でもないものは `SecurityResourceLimit` です。

#### ステータスコード

- 使用済みの名前や ID は `AlreadyExists`、ワークブックの状態による拒否は `PreconditionFailed`、未知のオブジェクト ID は `NotFound` です。負の位置や末尾を越える位置は `IndexOutOfRange`（シートの位置は `SheetIndexOutOfRange`）です。
- 解析できない数式は、パーサーのステータス（1000 から 1014）と位置を示す `parseError` で失敗します。
- 条件付き書式のルール、色フィルター、並べ替え条件、ユーザー定義のテーブルスタイル要素の `dxfIndex` が差分書式テーブルを越えると `IndexOutOfRange` です。0.18 はテーブルスタイル要素に `InvalidArgument` を返し、AutoFilter のセッターはインデックスをそのまま受け付けて、存在しない id を書き込んでいました。
- Excel の 1 列に収まる数を超える点を持つグラフ系列は `InvalidArgument` です。0.18 は `SecurityResourceLimit` を返していました。
- 次のエンジンの上限は、`part=<name> requested=<n> limit=<n>` というコンテキスト付きの `SecurityResourceLimit`（6005。Python は `SecurityError`）を返します。
  - 2^24 ページを超えるページグリッド（0.18 はステータス 9005 で、今は廃止）。
  - セル数の上限を超えるピボットテーブルの結果（0.18 は `FunctionOverflow`）。
  - シート数の上限を超えるワークブック（0.18 はステータス 5053 で、今は廃止）。
  - 4,194,304 セルを超える `getValues` と `getTypedValues` と 8 を超えるスレッド数（0.18 は `InvalidArgument`）。
  - サイズの上限を超える印刷設定の生の XML 断片（0.18 は `PreconditionFailed`）。
  - リーダーのパーツ数やサイズの上限を超える図形の編集（0.18 は `InvalidArgument`）。
  - 65,536 要素を超える `.xlsb` の配列定数（0.18 は破損ファイルのステータス）。
  - 32 MiB を超える画像、65,536 個を超えるスパークラインを持つグループ、1 回の呼び出しで 16,384 を超える範囲、塗りつぶしにある 1,024 を超えるグラデーション分岐点。

  `part` の一覧は [エンジンの上限](/ja/compatibility/errors#engine-ceilings) にあります。1 つの軸に 1,026 個を超える手動改ページを置くと、Excel の上限なので `InvalidArgument` です。0.18 は `PreconditionFailed` を返していました。
- 唯一のシートの削除は `PreconditionFailed`（9）です。0.18 が返していたステータス 5052（`CannotRemoveLastSheet`）は廃止されました。
- ステータス 7004（`BindingWasmInitFailed`）と 7005 から 7007（`CliInvalidArgs`、`CliFileNotFound`、`CliOutputFailed`）は、どの呼び出しも返さなかったほかのコードと一緒に削除され、番号は未使用のままです。コマンドラインはこれらの状況を終了ステータスで伝えます。

#### 関数の結果

- 1 つのキー列に対して `total_depth` が 2 以上の `GROUPBY` と `PIVOTBY` は、Excel と同じく `#VALUE!` を返します。0.18 は結果を返していました。
- `SUM((Sheet1:Sheet2!A1,B1))` のように 3-D 参照を含む和集合は `#NAME?` を返します。0.18 は数値を返していました。

### JavaScript と TypeScript

#### エラーにならずに変わった動作

- `wb.activeSheet()` はインデックスではなく `Sheet` を返し、`wb.sheetCount` はプロパティーです。`wb.sheetCount()` と `activeSheet()` への算術演算は、型のない JavaScript ではコンパイル時ではなく実行時に失敗します。
- `ThreadedComment.created` は ISO 文字列ではなく `CivilTime` レコード（または `null`）を読み取り、`ThreadedCommentInput.created` は `Date` か `CivilTime` を受け取って UTC として扱います。

#### 削除と名前の変更

- `createFormulon()` は、どちらのパッケージでも `Formulon` オブジェクトで解決されます。`Workbook.loadBytes(bytes)` は `Workbook.load(bytes)`、`saveAs(format)` は `save(format)`、`excelProfileId()` / `setExcelProfileId()` は `getProfileId()` / `setProfileId()` になりました。
- 型宣言には TypeScript 5.7 以降が必要です。
- 旧名では代わりのないまま削除されたもの: `CfColor`、`*Argb` の色キー、`fillRgb` / `lineRgb`（色は 1 つの `Color` レコードになりました）、列挙型 `FilterOperator`、`ChartBlanksAs`、`SparklineEmptyCells`、`PivotFilterValueKind`、`evaluateCfRange` の `todaySerial` 引数（`{ today }` を渡します）、`EvalArrayResult`、`DrawingObject.mediaPath`。`DatePeriod`（条件付き書式の日付の期間。ピボットテーブルの `PivotDatePeriod` とは別です）、`BlanksAs`、`ComparisonOperator` は、それぞれ機能ごとの複数の列挙型に代わるもので、番号が振り直されています。
- エンジン全体を対象にする関数は、どちらのパッケージでも `Formulon` オブジェクトのメンバーになり、`@libraz/formulon-native` のモジュールレベルのエクスポートはなくなりました。`evalFormula(formula)` は `formulon.evaluateFormula(formula)`、`version()` と `versionString()` は `formulon.getVersion()`、`statusString(code)` は `enumName(StatusCode, code)`、`errorDisplayName(code)` は `ErrorDisplayName[code]` に代わり、`lastErrorMessage()` と `lastErrorContext()` は、捕捉した `FormulonError` の `message` と `context` です。`setLogMinLevel` と `setLogSink` は `Formulon` にあり、シンクには 0.18 のエンコード済みレコードのバイト列ではなく `LogEvent` オブジェクトが渡されます。
- `Workbook.delete()`（WebAssembly パッケージ）は `dispose()` に代わります。`dispose()` は両パッケージにあり、`using wb = ...` が呼び出します。`Workbook.isValid()` はプロパティ `disposed` に代わり、意味は逆です。`wb.isValid()` は `!wb.disposed` にします。

#### 形が変わったレコード

- グラフ系列は `seriesId` で識別し、ピボットのフィルターは `value` / `valueHigh` を持ち、AutoFilter のカスタムフィルターは `conditions` を列挙し、`CfMatch` は `kind` で区別するユニオン型です。
- テーマのスクリプトフォントは `major` の代わりに `scheme` を取り、テーブルとピボットのスタイルは `getStyleOptions()` / `updateStyleOptions(patch)` で読み書きします。
- `paginate(sheet)` は `ws.getPagination()` に、`PaginationResult` は `Pagination` になりました。`horizontalBreaks` と `verticalBreaks` は `rowBreaks` と `columnBreaks` で、`manual` を持つレコードなので、`horizontalBreakManual` と `verticalBreakManual` はなくなりました。`scale` は `scalePct`、`printTitles` は `PrintTitles | null`、`printArea` は `CellRect` のレコードで、失敗は例外になるので `status` はありません。`PaginationPage` は `firstRow`、`lastRow`、`firstCol`、`lastCol` の代わりに `range` を持ち、`RectPt.width` と `height` は `widthPt` と `heightPt` です。
- ページの余白はインチです。`PaginationMargins.leftIn` は、以前の `left`（ポイント）を 72 で割った値で、ほかの 5 辺も同じです。
- `TableEntry.headerRowCount` と `totalsRowCount`（数値）は `TableProperties.headerRow` と `totalsRow`（真偽値）に、`TableUpdateInput` は `TablePatch` になりました。`ChartDataSource.kind` は `'none'`、`'ref'`、`'literal'` ではなく数値の `ChartSourceKind` なので、`kind === 'ref'` はエラーにならずに常に偽になります。`ChartSourceKind.Ref` と比較してください。
- `getCellsInRange(range, { cursor, limit })` と `getInvalidCells({ cursor, limit })` は、位置引数の `cursor` と `limit` の代わりに `PageOptions` オブジェクトを取ります。

### Python

[全サーフェス共通の変更](#changes-on-every-surface)はすべて当てはまります。名前は snake_case です。

#### エラーにならずに変わった動作

- `NOW()`、`TODAY()`、固定されていないすべての時計の読み取りはローカル時刻を使います。0.18 は UTC を読んでいたので、オフセットを補正していたプログラムでは、補正が二重にかかります。
- ふりがなの区間とメンションの位置はコードポイントで数えます。0.18 は UTF-16 単位で数えていたので、絵文字より後ろの位置が動きます。
- `wb.active_sheet()` はインデックスではなく `Sheet` を返し、`sheet_count()` は `len(wb)` に代わります。

#### 削除と名前の変更

- Python 3.10 以降が必要です（0.18 は 3.9 で動きました）。
- `Value.to_python()` は削除されました（読み取りはネイティブな値を返します）。`ColorScale`、`DataBar`、`IconSet` は削除されました。ルールの書き込みには `CfColorScaleInput`、`CfDataBarInput`、`CfIconSetInput` を使い、読み出しでは `CfColorScale`、`CfDataBar`、`CfIconSet` が返ります。
- セルは位置で指定します。`(row, col)` か 1 つの A1 文字列で、`row=` や `col=` のキーワード引数は `TypeError` になります。
- 失敗は、ステータスの範囲ごとに 1 つの `FormulonError` のサブクラスを送出します。`FormulaSyntaxError` は `FormulonError` かつ `ValueError` で、`InvalidArgumentError` ではありません。`parse_reference` は `None` を返す代わりに例外を送出します。
- サブモジュール `formulon.workbook` と `formulon.metadata`、およびスタブファイル `formulon/__init__.pyi` は削除されました。パッケージはインライン注釈と `py.typed` を持ちます。名前はすべて `formulon` 自体からインポートします（`from formulon import Workbook, Sheet`）。
- `formulon.LIB` はパッケージから再エクスポートされなくなりました。これを使っていた 2 つのエンジン呼び出しは、モジュールレベルの関数 `formulon.get_version()` と `formulon.set_log_min_level(level)` です。
- `Workbook.save_as(fmt)` は `Workbook.save(format=fmt)` に代わります。`save()` は保存先も取ります。省略すると `bytes` を返し、パスやバイナリのファイルオブジェクトを渡すとそこへ書き込んで `None` を返します。拡張子が `.xlsx` か `.xlsb` のパスならコンテナーが決まり、ほかの拡張子では `format=` が必要です。
- `Workbook.is_valid` は `Workbook.closed` に代わります。プロパティで、意味は逆です。`if wb.is_valid:` は `if not wb.closed:` にします。
- `Workbook.iter_passthrough()` と `PassthroughPart` は削除されました。`wb.ooxml.list_passthroughs()` がパーツのパスを `str` のリストで返します。
- 次の関数とメソッドは削除されました。`eval_formula()` は `evaluate_formula()`、`library_version()` は `get_version()`、`get_theme()` と `Theme` は `get_theme_colors()` と `get_theme_fonts()` に代わります。`error_display_name()`、`StyleBatchIndices` を返す `Workbook.add_batch()`、`iter_cells()`、`iter_tables()` には、その名前での代わりがありません。セルには `Sheet.list_cells()` か `Sheet.iter_rows()`、テーブルには `Sheet.list_tables()`、スタイルには `add_font` や `add_cell_xf` を使います。
- `Sheet`、`Table`、`Pivot`、`PivotCache`、`Chart`、`Picture`、`Shape`、`Slicer`、`SheetOoxml`、`WorkbookOoxml` は直接生成できません。直接呼ぶと `TypeError` になり、ハンドルやワークブックに対する `copy.copy`、`copy.deepcopy`、標準ライブラリーによるシリアライズも `TypeError` です。ハンドルはワークブックから取得し、ワークブックをプロセス間で渡すには `Workbook.load(wb.save())` を使います。`Table`、`Shape`、`Slicer` は 0.18 ではレコードでしたが、今はハンドルです。フィールドは `get_properties()` で読みます。

#### 形が変わったレコード

- タプルだった結果は frozen dataclass になったので、タプルのアンパックは失敗します。`get_sheet_selection`、`get_print_titles`、テーブルスタイルの既定値、ピボットの総計などです。
- `ErrorName` は `LocaleErrorName`、`MarginsPt` は `PaginationMargins`、`PageLayout` は `PaginationPage`、`PaperInfo` は `PaginationPaper` になりました。`paginate(sheet)` は `ws.get_pagination()` に代わり、`PaginationResult` は `Pagination` になりました。`horizontal_breaks` と `vertical_breaks` は `row_breaks` と `column_breaks` で、`manual` フラグを持つ `RowBreak` と `ColumnBreak` のリストです（並行していた `*_break_manual` のリストはなくなりました）。`scale` は `scale_pct`、`print_titles` は `PrintTitles` か `None`、`RectPt.width` と `height` は `width_pt` と `height_pt` です。ページは 4 つの行・列フィールドの代わりに `CellRect` の `PaginationPage.range` を持ちます。
- ページの余白の単位はポイントからインチに変わりました。`PaginationMargins.left_in` は、以前の `MarginsPt.left` を 72 で割った値で、`right`、`top`、`bottom`、`header`、`footer` も同じです。ポイントとして読み続けるコードは、72 分の 1 の値を受け取ります。
- `TableProperties.header_row_count` と `totals_row_count`（整数）は `header_row` と `totals_row`（真偽値）に、`ChartDataSource.kind` は `"none"`、`"ref"`、`"literal"` ではなく `ChartSourceKind` の `IntEnum`（`NONE`、`REF`、`LITERAL`）になりました。旧来の文字列との比較は、エラーにならずに常に偽になります。
- 多くのメソッドで、省略できる引数はキーワード専用になりました。`Chart.update_legend`、`Pivot.add_field_item`、`Table.update`、`Workbook.update_iterative` などです。部分更新は既定値が `UNCHANGED` のキーワード専用引数を取り、消去できるキーには `None` を渡すと消去されます。レコードを取るメソッドは dataclass（`HyperlinkInput`、`TableInput`、`SheetSelection`）を取ります。

```diff
- wb.set_iterative(True, 100, 0.001)
+ wb.update_iterative(enabled=True, max_iterations=100, max_change=0.001)
```

メソッドごとの一覧はガイドの [キーワード専用引数の表](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#keyword-only-arguments-python) にあります。

### C {#c-abi}

C から使う場合は再コンパイルが必要です。すべてのレコードは `uint32_t struct_size` で始まり、`FM_STRUCT_INIT(T)`（C++ は `fm_struct_init<T>()`）で設定します。シートを扱う関数はすべて `size_t sheet_index` を取り、件数を返す関数は出力引数に書き込み、入力レコードは `const` ポインターで渡し、省略できる値の読み取りは `out_present` で有無を返します。レコードは役割で名前が決まり、`_spec_t` は入力、`_info_t` は出力、`_t` はその両方、`_patch_t` は部分更新で、そのフィールドは `fm_patch_op_t` を持ちます。機能ごとの範囲レコードは `fm_cell_rect_t` 1 つに置き換わり、列挙型の定数は型の名前で始まり、ポインターを返す関数は、それがいつまで有効かを明記しています。

```diff
- fm_workbook_insert_rows(wb, sheet, row, count);
+ fm_sheet_insert_rows(wb, sheet_index, first, last);
```

#### 名前が同じままの動作変更

- `fm_sheet_get_comment_at(wb, sheet_index, index, out)` は位置にあるノートを読みます。0.18 では行と列を取っていました。セルから探す関数は `fm_sheet_get_comment` です。
- `fm_workbook_load(bytes, len, spec, out)` は、出力引数の前に `const fm_load_options_spec_t*` を取ります。既定値で読み込むには `NULL` を渡します。
- `fm_workbook_set_defined_name` は `fm_defined_name_t` レコードを取り、空の数式は削除ではなく `FM_STATUS_INVALID_ARGUMENT` です。
- `fm_workbook_add_sheet` は `insert_before` の位置を取り、新しいインデックスを返します。`fm_workbook_move_sheet` の第 2 引数は、最終的なインデックスではなく `insert_before` です。
- `fm_sheet_set_row_outline` は `first`、`last` の範囲と `uint32_t level` を取り、`fm_sheet_set_column_outline` は `uint32_t level` を取ります。7 を超えるレベルは `FM_STATUS_INVALID_ARGUMENT` です。
- `fm_sheet_set_range_xf_index` と `fm_sheet_remap_range_xfs` は、0.18 が `FM_STATUS_PRECONDITION_FAILED` を返していた場合に `FM_STATUS_SECURITY_RESOURCE_LIMIT` を返します。`fm_sheet_get_cell_count` と `fm_sheet_get_cell_at` は、空白セルを自身の書式がある間だけ数えて列挙し、書式だけを持つ座標は数式が `NULL` の空白値として返します。
- 結果レコードで値がない文字列は、`""` ではなく `NULL` として読み取られます。

#### 削除と名前の変更

| 以前 | 現在 | 備考 |
| --- | --- | --- |
| `fm_workbook_save_as`、`FM_WORKBOOK_FORMAT_UNKNOWN` | `fm_workbook_save` | `fm_workbook_save` は形式を取ります。 |
| `fm_workbook_evaluate_formula` | なし | `fm_sheet_evaluate_formula_array` はスカラーを 1 × 1 の配列として返します。 |
| `fm_sheet_set_zoom` | `fm_sheet_update_view` | 10 から 400 の範囲外のズームは丸められずに `FM_STATUS_INVALID_ARGUMENT` です。 |
| `fm_sheet_get_image` | `fm_sheet_get_picture` | 画像がない場合は `FM_STATUS_OK` と `*out_present = 0` で報告します。 |
| `fm_formula_localize`、`fm_formula_canonicalize` | `fm_localize_formula`、`fm_canonicalize_formula` | `fm_reference_notation_spec_t` を受け取ります。 |
| `fm_sheet_add_hyperlink` | `fm_sheet_set_hyperlink(wb, sheet_index, hl)` | セルの引数も `NULL` の形もありません。`fm_sheet_remove_hyperlink(wb, sheet_index, range)` は矩形を受け取ります。 |
| `fm_text_compare`、`fm_collation_classes` | `fm_compare_text`、`fm_get_collation_classes` | 強さをプロファイル ID の前に取ります。 |
| `fm_workbook_pivot_field_set_date_group` | `fm_sheet_set_pivot_field_date_group` | 期間のマスクを取ります。 |
| `fm_sheet_set_chart_display` | `fm_sheet_update_chart_display` | パッチを取ります。 |
| `fm_workbook_set_cell_phonetic_runs` | `fm_sheet_set_cell_phonetic_runs` | ふりがなの区間の前に `fm_text_offset_unit_t` を取ります。`fm_sheet_add_threaded_comment` も同様です。 |
| `fm_status_string(status)` | `fm_get_status_name(status)` | どちらも静的な文字列を返します。 |
| `fm_sheet_set_freeze`、`_set_split`、`_set_top_left`、`_set_pane_top_left`、`_set_view_mode`、`_set_show_grid_lines`、`_set_show_formulas`、`_set_show_zeros`、`_set_show_outline_symbols`、`_set_show_row_col_headers`、`_set_right_to_left`、`_set_tab_selected` | `fm_sheet_update_view` | 1 つのプロパティだけを設定するビューのセッターは削除されました。`fm_sheet_view_patch_t` に（各フィールドの `_op` とともに）値を入れて `fm_sheet_update_view` を呼びます。 |
| `fm_sheet_set_tab_hidden` | `fm_sheet_set_visibility` | タブの状態全体（表示、非表示、完全非表示）を取ります。 |
| `fm_workbook_clear_pinned_now(wb)` | `fm_workbook_set_pinned_now(wb, NULL)` | |
| `fm_workbook_paginate` | `fm_sheet_paginate` | |
| `fm_pagination_horizontal_break_*`、`fm_pagination_vertical_break_*`（`_is_manual` の読み取りを含む） | `fm_pagination_get_row_break_count` / `_at`、`fm_pagination_get_column_break_count` / `_at` | `fm_row_break_t` か `fm_column_break_t` を埋めます。手動かどうかは `manual` フィールドにあります。 |

#### 形が変わったレコード

- `fm_color_t` が `fm_cf_color_t` とラベルのフォントのレコードの `*_argb` フィールドに代わり、グラフの塗りと線のレコード（`fm_chart_fill_t`、`fm_chart_line_t` とそのパッチ）は `color` として `fm_drawing_color_t` を持つので、これらを含むレコードはすべてレイアウトが変わります。図形のフィールド `fill_rgb` / `line_rgb` は `fill` / `line` です。
- `fm_sheet_get_print_area` は A1 形式のテキストではなく `fm_cell_rect_t` レコードを、`fm_sheet_get_print_titles` は `fm_print_titles_t` を埋めます。
- `fm_sheet_update_protected_range` は範囲を名前で指定してパッチを取ります。`ranges` を `NULL` のままにすると、保存されている範囲が保たれます。
- `fm_pagination_margins` はポイント単位の `fm_margins_pt` を埋めていましたが、`fm_pagination_get_margins` はインチ単位の `fm_margins_pt_info_t`（`left_in`、`right_in`、`top_in`、`bottom_in`、`header_in`、`footer_in`）を埋めます。以前の値と比べるときは 72 で割ってください。
- `fm_workbook_save` と `fm_workbook_save_with_diagnostics` は、const でない `fm_workbook_t *` を受け取ります。保存はワークブックを変更するためです。書き込みの前に、未計算の値を計算し、`calcOnSave` が設定された手動計算のブックを再計算し、古くなったピボットテーブルをセルに書き出します。書き込みに失敗してもこの変更は残り、再試行すると同じバイト列を書き込みます。C の呼び出し側はそのままコンパイルできます。`const fm_workbook_t *` しか持たない C++ の呼び出し側は、const でないポインタが必要です。

名前の衝突と状態による拒否は `FM_STATUS_ALREADY_EXISTS` と `FM_STATUS_PRECONDITION_FAILED` を返します。関数とレコードごとの変更はガイドの [C ABI changes](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#c-abi-changes) にあります。

### コマンドライン

- 終了ステータスは固定されました。`0` は成功、`1` はエンジンが要求を拒否した場合、`64` は使い方の誤り、`65` は `eval` で解析できない数式、`66` は読めない入力ファイル、`73` と `74` は出力やストリームのエラーです。0.18 は使い方の誤りを除いてすべて `1` で終了していたので、`1` を判定するスクリプトはこれらを見逃します。
- `--formulas`、`--values`、`--sheets`、`--metadata` は削除され、`64` で終了します。`dump` の表示を切り替えるフラグは 1 つの `--view` オプションになりました。

```diff
- formulon dump --values book.xlsx
+ formulon dump --view values book.xlsx
```

- `--json` の出力はすべて `"format": 1` を持つオブジェクトです。`paginate` のキーが変わり、`dump --view metadata` は `definedNames` と `passthroughParts` を camelCase で書き、`recalc --json` は警告を標準エラー出力ではなく標準出力に書きます。
- `formulon --version` は `formulon <version>` を出力し、`-` という名前の入力は標準入力から読み、`-o -` は標準出力へ書きます。`recalc -o` は拡張子 `.xlsx` か `.xlsb`（または `--format`）で形式を選びます。

変わった出力のキーはガイドの [Command line](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#command-line) にあります。

## 0.19 で追加されたもの {#what-was-added}

- `Workbook.load(bytes, { profileId })`（Python は `Workbook.load(source, profile_id=...)`、C は `fm_load_options_spec_t.profile_id`）は、数式を再計算待ちにせずにプロファイルを指定してワークブックを読み込みます。CLI はファイルの読み込み時に `--profile` を適用します（[ワークブックの流れ](/ja/workbook/lifecycle)）。
- JavaScript の `Date`、Python の `date`、`datetime`、`time` をセルに書き込めます。General のセルに書き込んだ `Date` は、ローカルの 0 時なら組み込みの短い日付（ID 14。en-US では `m/d/yy`）、それ以外は日付と時刻（ID 22）になります。Python の `date` は 14、`datetime` は 22、`time` は `h:mm:ss`（21）です。
- `Sheet.insertCells(range, shift)` と `deleteCells(range, shift)`（Python は `insert_cells`、`delete_cells`、C は `fm_sheet_insert_cells`、`fm_sheet_delete_cells`）は、`CellShift` で帯のセルを動かします。`Down` と `Right` は挿入、`Up` と `Left` は削除です。行全体や列全体の範囲は `insertRows` や `insertColumns` と同じに動きます。呼び出しに合わない方向や、テーブル、旧式の配列ブロック、データテーブル、ピボットテーブルに食い込む操作は `InvalidArgument` か `PreconditionFailed` になり、ワークブックは変わりません。
- `ws.listCircularReferences()` と `ws.isCellStale(row, col)`（Python は `list_circular_references`、`is_cell_stale`。C は `fm_sheet_get_circular_reference_count` / `_at`、`fm_sheet_is_cell_stale`）は、解決されていない循環のセルを列挙し、手動計算で数式セルの値が古いままかどうかを返します（[再計算](/ja/workbook/calculation-settings#circular-references)）。
- `wb.getCompatibilityVersion()` / `setCompatibilityVersion(version)`（Python は `get_compatibility_version`、`set_compatibility_version`。C は `fm_workbook_get_compatibility_version`、`fm_workbook_set_compatibility_version`）は、Excel の互換性バージョンを読み取り、設定します。値は `.xlsx` と `.xlsb` に保存されます。
- `.xlsb` の保存で、印刷設定、AutoFilter、ノートとスレッドコメント、ユーザー定義のテーブルスタイルをワークブックから書き出します（[XLSB](/ja/workbook/xlsb)）。
- `.xlsb` ファイルのピボットテーブルとそのキャッシュをモデルに読み込むので、参照、編集、更新ができます。`.xlsb` の保存ではモデルから書き出し、エンジンがまだ `.xlsb` に書き出さない機能を持つピボットテーブルはキャッシュとともに書き出さずに報告します（[ピボットテーブル](/ja/workbook/pivots)）。`wb.ooxml.listPassthroughs()` は、モデルが持たないパーツだけを列挙します。
- `getValues(range)` は、空のセルを `Blank` とした密な配列を返し、`setValues(a1, values)` はそれを書き込みます。`hasDirtyCells()`（Python は `has_dirty_cells()`）は、最後の完全な `recalc` のあとに行われた編集を報告します。
- テーブル、ピボット、条件付き書式のルール、入力規則、保護された範囲は、位置かキーで指定できます（`removeTable('Sales')`、`removePivot('Pivot1')`）。
- `Pivot.getSpill()`（Python は `get_spill`、C は `fm_sheet_get_pivot_spill`）は、ピボットのレポートが占める範囲を読みます。ブロックされているときは、レポートに必要な範囲です。`Sheet.getSpill` もレポートの起点で同じものを返します。
- `Spill.anchor`（C は `fm_spill_info_t.anchor`）は、動的配列数式のセル、またはピボットテーブルのレポートの起点のセルです。
- `Spill.cause`（C は `fm_spill_info_t.cause`）は、スピルやピボットのレポートを妨げているものを示します。値は `SpillCause.Occupied`、`Merged`、`BeyondEdge` のどれかで、妨げがなければ `null` です。シートの端を越えてブロックされたスピルやレポートも、範囲をシート内に切り詰めて報告するようになりました。
- 保存した XLSX と XLSB に、`#SPILL!`、`#CALC!`、理由付きの `#VALUE!` を Excel のリッチエラー値として書き出し、読み込むときに読み戻します。そのため、ブロックされたスピルやピボットのレポートは保存後もブロックされたままです（[ファイル形式](/ja/workbook/file-formats)）。
- `Pivot.getPageFieldOrder()` と `setPageFieldOrder(indices)`（Python は `get_page_field_order`、`set_page_field_order`、C は `fm_sheet_get_pivot_page_field_order`、`fm_sheet_set_pivot_page_field_order`）は、ページ軸の順序を読み書きします。Values レベルはここでは `InvalidArgument` です。
- `wb.getLocation()` / `setLocation(location)`（Python は `get_location`、`set_location`。C は `fm_workbook_get_location`、`fm_workbook_set_location`）は、ワークブックの保存場所を `directory` と `fileName` を持つ `WorkbookLocation` で保持します。`CELL("filename")`、別シートに対する `CELL("address")`、`Book.xlsx!Name` という書き方がこの値に従います（[数式の言語](/ja/workbook/language#workbook-location)）。
- `ReferenceNotationOptions` `{ r1c1, baseRow, baseCol }`（Python は `r1c1=`、`base_row=`、`base_col=`。C は `fm_reference_notation_spec_t`）が、`parseReference`、`localizeFormula`、`canonicalizeFormula` に共通のオプションの型です。
- `ws.ooxml.listCellXfIndices(range?)` と `ws.listShowPhoneticCells(range?)`（Python は `list_cell_xf_indices`、`list_show_phonetic_cells`）は、セル XF や「ふりがなの表示」フラグを持つ格納済みのセルを、空白セルも含めて列挙します。C の `fm_sheet_get_cell_xf_indices` と `fm_sheet_get_show_phonetic_cells` は `range` が必須なので、格納済みのセルをすべて列挙するにはグリッド全体を渡します。
- `FormulonOptions.wasm` は、モジュールのバイト列か `WebAssembly.Module` を受け取ります。Worker など、`formulon.wasm` の場所を指定できない環境向けです。
- `convertCivilToSerial` と `convertSerialToCivil`（Python は `convert_civil_to_serial` と `convert_serial_to_civil`）は、暦の日付時刻と Excel のシリアル値を、どちらの日付システムでも相互変換します。
- すべての描画に、名前、説明、非表示フラグ、アンカーを変更する `update(patch)` が加わりました。`Picture`、`Chart`、`Shape` には `setZOrder` と `snapshot` が、`Slicer` には `setZOrder` があります。
- `wb.sheetCount`、`wb.hasSheet(ref)`、`formulon.listProfileIds()`、`wb.listThemeScriptFonts(scheme)`、`ws.getVisibility()` / `setVisibility()`、`ws.updateValidation()` / `updateCfRule()`、`pivot.getField()` / `getDataField()` / `getFilter()`、`cache.getRecordValue()`、`ooxml.setFill()` / `setBorder()` / `setCellXf()` / `setDxf()`、C の `fm_sheet_set_value` が加わりました。
- `getCellRectPt` と `getWidthModel` は、省略可能な `mode` を取ります。既定は `GeometryMode.Display` です。
- JavaScript の `getTypedValue`、`getDate`、`getUsedRange`、`iterRows`、`getTabColor`、`setTabColor`、`enumName`、`ExcelError` クラスと、Python の対応するメンバー。`Workbook` はシートを反復でき、`getMemoryUsage` はネイティブ版と同じく WebAssembly パッケージにもあります。
- `eval -` は標準入力から数式を読み、`eval --in FILE` はワークブックに対して評価し、`dump --range A1:B2` はダンプを範囲で絞り、`--local` はローカライズされた数式テキストを受け付けます。
- dispose し忘れた WASM の `Workbook` は、ネイティブパッケージと同じく、ガベージコレクションで解放されることがあります。[API の規約](/ja/api/conventions#lifetime) を参照してください。
