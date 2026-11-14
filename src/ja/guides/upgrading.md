---
description: 1.0 より前の Formulon が破壊的な変更をどう扱うかと、JavaScript、Python、C、CLI のコードを 0.19 リリースへ移行するときに直す点をまとめます。
---

# アップグレード

## バージョン方針

Formulon は 1.0 より前の段階です。マイナーリリースでは API が非互換に変わることがあり、パッチリリースでは変わりません。破壊的な変更を含むマイナーリリースには、リポジトリーの `docs/releases/upgrading-<major>.<minor>.md` にアップグレードガイドが付きます。パッチリリースにはありません。ガイドの一覧は [リリースノートの目次](https://github.com/libraz/formulon/blob/main/docs/releases/README.md) にあり、破壊的な変更は [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) で BREAKING と示されます。正確なバージョンを指定してインストールし、移行の前に、今のバージョンから新しいバージョンまでのガイドを読んでください。

## 0.19 への移行

0.19 では、C ABI、2 つの JavaScript パッケージ、Python パッケージが、同じ名前、同じレコード、同じエラーモデルを持つ 1 つのインターフェースになりました。0.18 向けに書いたプログラムはほぼすべて修正が必要で、その大半は名前の変更です。[アップグレードガイド](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#overview) はすべての変更を変更前後のコード付きで説明しています。この節では、利用者が対応しなければならない点を、ガイドの順にまとめます。新しい形の背景にある規則は [API の規約](/ja/guides/api-conventions) にあります。

1. 新しいバージョンを指定してインストールします。C から使う場合は再コンパイルも必要です。
2. TypeScript ではコンパイラーを実行します。キーや型の名前の変更は、ほとんどがコンパイルエラーになります。
3. 型のない JavaScript と Python では、ガイドの [名前の対応表](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#name-migration) にある以前の名前をコード内で検索します。実行時にだけ失敗する変更もあります。未知のキーは `TypeError` になり、旧名のキーワード引数を渡した呼び出しも `TypeError` です。
4. テストを実行します。

ガイドには [バインディングごとの手順](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#steps-by-binding) もあります。

### 名前

C、JavaScript、Python のすべての公開関数、型、フィールドが 1 つの命名規則に従い、以前の名前は別名を残さずに削除されました。`Col` が残るのは `firstCol` のような座標の名前だけで（`PivotAxis.Col` は `PivotAxis.Column`）、単位のあるフィールドは名前に単位を含みます（`zoomScale` は `zoomPct`、余白の `left` は `leftIn`）。呼び出しの形が変わらない改名はここでは繰り返しません。[名前の対応表](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#name-migration) で調べてください。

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

ワークブック全体を対象にする呼び出し（`save`、`recalc`、`addFont`、`setDefinedName`、`setProfileId` など、シートの引数を取らないもの）は `Workbook` に残ります。`wb.sheet(key)` はインデックス、名前、`Sheet` のどれでも受け取り、同じシートには同じオブジェクトを返します。ハンドルは追加、コピー、移動、名前の変更をしてもそのシートを指し続け、シートを削除すると `StatusCode.NotFound` を投げます。テーブル、ピボット、ピボットキャッシュ、グラフ、画像、図形、スライサーも同じようにハンドルです。親は `add*`、`remove*`、`list*` と検索（`ws.table(name)`、`ws.pivot(ref)`、`ws.chart(id)`）を持ち、`add*` はどれもハンドルを返します。`list*` もハンドルを返すので、`JSON.stringify` の前に `getProperties()` でレコードにしてください。失敗した呼び出しは、状態を返す代わりに `FormulonError`（Python は `FormulonError` かそのサブクラス）を投げます。一覧はガイドの [Sheet handles](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#sheet-handles) にあります。

### メソッドの形

位置引数の並びはレコードになり、動詞が操作を表します。`set<X>(record)` はレコードを置き換え、`set<X>(null)` は削除します。`update<X>(patch)` はパッチに書いたキーだけを変え、`reset<X>` は既定値に戻します。そのため、`setIterative(enabled, maxIterations, maxChange)` は `updateIterative(patch)`、`clearPinnedNow()` は `setPinnedNow(null)`、`removeAutoFilter()` は `setAutoFilter(null)`、`clearRowHeight` は `resetRowHeight` になりました。パッチや入力レコードの未知のキーは、どの深さでも `TypeError` になります。`null` を受け付けるのは消去できるキーだけです。

ハイパーリンクは覆う範囲をレコードに持ちます。`HyperlinkInput.range` が必須の `setHyperlink(link)` が `addHyperlink` と `addHyperlinkRange` に代わりました。範囲がちょうど一致するリンクはその場で置き換え、それ以外は追加します。`removeHyperlink(range)` は範囲と交わるリンクをすべて削除し、`setHyperlink(cell, null)` はなくなりました。設定すると範囲に Excel の「ハイパーリンク」セルスタイルが付き、削除すると既定の書式に戻ります。

行と列の範囲は、挿入と削除も含めて両端を含む `(first, last)` の組です。

```diff
- ws.insertRows(3, 2)  // two rows at index 3
+ ws.insertRows(3, 4)  // rows 3 to 4, inclusive
```

キーを持つオブジェクトはそのキーで指定します。`addCfRule` はルールの `CfRuleId` を返し、入力規則とスパークライングループには ID があり、保護範囲は名前で探します。位置のある一覧では、位置での指定も使えます。描画オブジェクトの配置は入れ子の `anchor` 1 つにまとまり、どの種類の描画オブジェクトでも `drawing.update({ name, description, hidden, anchor })` が `rename` と `setAnchor` の代わりになります。テーブルの列の集計と計算列の数式は `table.update({ columns })`（Python は `update(columns=[TableColumnPatch(...)])`）で設定し、`setColumnTotals` と `TableColumnTotalsInput` はなくなりました。i 番目の要素が i 番目の列を変更します。キャッシュのインデックスに結び付けるピボットのアイテムは `pivot.addFieldItem(field, { cacheIndex }, { visible: false })` で、ピボットキャッシュのワークシートソースは `{ range, sheet, name }` です。削除するには `null` を渡します。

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

「なし」を表していたメンバーは削除され、そのフィールドは `null`（Python は `None`）を返します。凡例のないグラフは `ChartLegendPosition.None` ではなく `legend: null` です。いくつかの列挙型は、ファイル形式の既定値が 0 になるように番号が振り直され、機能ごとに別だった表は 1 つにまとまりました。`AnchorKind` と `AnchorEditAs` は `Default` から、`PivotSortOrder` は `Manual` から始まり、`ComparisonOperator` は条件付き書式、入力規則、AutoFilter で共通です。メンバー名ではなく番号を保存しているコードは意味が変わるので、メンバーと比較してください。閉じた集合を表していた文字列（`TableTotalsRowFunction`、`TableStyleElementType`、`ChartTickLabelPosition`、`ChartDomain`、カスタムアイコンの `iconSet`）は数値になり、文字列を渡すと `TypeError` です。`ChartInsertKind` は削除されました。

```diff
- ws.addChart({ kind: ChartInsertKind.Column, source: 'A1:B5' })
+ ws.addChart({ type: ChartPlotType.Bar, barDirection: ChartBarDirection.Column, range: 'A1:B5' })
```

`StatusCode.SheetIndexOutOfRange` と `InvalidSheetName` は 10 と 11 に移り、`IndexOutOfRange`（13）が新設され、`SheetCountLimitExceeded` は廃止されました（シート数の上限を超えると `SecurityResourceLimit` になります）。どの呼び出しも返さなかった 52 個のコードは削除され、`ThreadedCommentInvalid` は廃止されました。`kIoFileTooLarge` と記されていたステータス 5002 も廃止です。予算を超える入力、大きすぎるアーカイブのエントリ、多すぎるアーカイブのパーツなど、Excel の制限ではないエンジン独自の上限はすべて `SecurityResourceLimit`（6005。Python は `SecurityError`）になり、`IoZipBomb` のままなのは圧縮率の検査だけです。新しい番号はガイドの [Enums](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#enums) にあります。

### 結果のフィールド

値がないことは、どの読み取りでも `null`（Python は `None`）で表します。以前は `-1`、空文字列、または `has...` フラグと組の値でした。`field.axis === -1` のような判定は、今は常に偽になり、エラーにもなりません。

```diff
- if (field.axis === -1) placeOnRows(field)
+ if (field.axis === null) placeOnRows(field)
```

矩形を 1 つ持つフィールドは `range`、複数持つフィールドは `ranges` で（`rect` と `ref` は廃止）、1 つのセルは `cell` や `topLeft` のようなフィールドの `CellAddress` です。定義名の `localSheetId` は `scope` になりました。変わったフィールドはガイドの [Result fields](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#result-fields) にあります。

### キーワード専用の引数（Python）

多くの Python メソッドで、省略できる引数を位置で渡せなくなりました。`Chart.update_legend`、`Pivot.add_field_item`、`Table.update`、`Workbook.update_iterative` などです。部分更新は既定値が `UNCHANGED` のキーワード専用引数を取り、消去できるキーには `None` を渡すと消去されます。レコードを取るメソッドは dataclass（`HyperlinkInput`、`TableInput`、`SheetSelection`）を取ります。

```diff
- wb.set_iterative(True, 100, 0.001)
+ wb.update_iterative(enabled=True, max_iterations=100, max_change=0.001)
```

メソッドごとの一覧はガイドの [キーワード専用引数の表](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#keyword-only-arguments-python) にあります。

### A1 アドレスとブロックアクセス

セルの引数を取るメソッドは `(row, col)` と A1 形式の文字列のどちらも受け取り、矩形を取るメソッドは `CellRect` のほかに `'A1:B2'` も受け取ります。行や列の範囲には `'2:5'` や `'B:D'` も使えます。シート名の付いた文字列や、1 つのセルを取る場所に渡した範囲は `InvalidArgument` です。`Sheet.get` と `Sheet.set` は削除され、Python では `ws["A1"]` と `ws[row, col]` でネイティブな値を読み書きします。`getValues(range)` と `setValues(a1, values)` はブロックを 1 回の呼び出しで読み書きし、件数とインデックスの組だった取得は 1 つの `list*` 呼び出しに置き換わりました。読み取りはネイティブな値を返し（タグ付きの `Value` は `getTypedValue`）、`setValue` や `ws[...] =` で書いた `=` で始まる文字列は数式になります。利用者から受け取った文字列は `setText` で書いてください。詳しくはガイドの [A1 addresses and block access](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#a1-addresses-and-block-access) にあります。

### 名前が同じままの動作変更

名前はそのままで、動作が変わった呼び出しもあります。多くのプログラムが影響を受けるのは次の点です。

- 読み戻した数式のテキストは、Excel が `=` を表示する場所では先頭に `=` が付きます（`getFormulaR1C1`、条件付き書式と入力規則の数式、集計行と計算アイテムの数式、`getLambdaText`）。入力は `=` があってもなくても受け付けます。
- 解析できない数式は、パーサーのステータスと位置を示す `parseError` で失敗します。Python は `FormulaSyntaxError` を送出します。これは `FormulonError` かつ `ValueError` で、`InvalidArgumentError` ではありません。`parse_reference` も `None` を返す代わりに例外を送出します。
- 使用済みの名前や ID は `StatusCode.AlreadyExists`、ワークブックの状態による拒否は `StatusCode.PreconditionFailed`、未知のオブジェクト ID は `NotFound` です。負の位置や末尾を越える位置は `IndexOutOfRange`（シートの位置は `SheetIndexOutOfRange`）です。
- 名前を持つコレクションに名前を追加、変更、コピーすると、Excel の文字列比較で既存の名前と衝突するかを判定します。この比較は大文字と小文字、全角と半角、ひらがなとカタカナを区別しないので、`Budget` と `BUDGET` も、`データ` と `ﾃﾞｰﾀ` も衝突します。名前なしの `addSheet()` は `Sheet2`、`Tabelle2` のように未使用の最小の番号を使います。
- 入力規則の `allowBlank`、`showInputMessage`、`showErrorMessage` の既定は `true` になり、シートの保護は Excel の `allow*` の既定値から始まり、新しいテーブルとピボットはワークブックのテーブルスタイルの既定値を使います。
- Excel が拒否する値は、セッターも `InvalidArgument` で拒否します。409 pt を超える行の高さ、255 文字を超える列幅、32,767 文字を超えるセルの文字列などです。`table.update({ totalsRow: true })` は最後のデータ行を上書きせず、テーブルを 1 行広げます。
- `table.update({ headerRow: false })` は、以前はフラグを切り替えるだけでしたが、見出しのセルを削除し、範囲から先頭の行を外し、AutoFilter を取り除くようになりました。`headerRow: true` は列名を書き戻します。`range` とトグルを同じパッチで指定すると、以前は `range` がそのまま最終的な範囲でしたが、先にトグルを適用し、切り替え後の形に照らして `range` を検証します。切り替え後の形の範囲を渡すか、`range` を省いてください。[見出し行をオフ・オンにする](/ja/tasks/tables#header-row)を参照してください。
- 集計行をオンにすると、一度も表示していないテーブルと行の削除で集計行を失ったテーブルには Excel と同じ既定値が入り、それ以外では保存された設定が戻ります。見出し行を含みテーブル全体は含まない行の削除は `PreconditionFailed` を送出し、集計行を含む削除は集計行をオフにして列の設定を消します。見出し行だけの範囲を `addTable` に渡すと、空のデータ行が 1 行加わります。
- ピボットの編集、`cache.refresh()`、`pivot.project()` でレポートが使用中のセルやシートの端を越えて広がる場合、失敗も上書きもしなくなりました。変更は適用され、レポートはブロックされます。範囲が空くまで起点のセルは `#SPILL!` を表示します。フィールドのないピボットは 3 列 × 18 行のプレースホルダーを描画するので、その範囲が使用中なら `addPivot` は `PreconditionFailed` で失敗します。`setAnchor` は切り取りと貼り付けと同じように移動先を上書きします。詳しくは [レポートがブロックされたとき](/ja/workbook/pivots#blocked-report) を参照してください。
- ピボットの軸に置いたフィールドはその時点で項目を並べ、並んでいる項目に `addFieldItem` を呼ぶと `AlreadyExists` を投げます。項目を隠すには `updateFieldItem(field, item, { visible: false })` を使います。独自の順序にするには、`clearFieldItems(field)` のあと、その順に `addFieldItem` を呼びます。
- General のセルに書き込んだ JavaScript の `Date` は、ローカルの 0 時なら組み込みの短い日付（ID 14。ja-JP では `yyyy/m/d`）、それ以外は日付と時刻（ID 22）になります。Python の `date` は 14、`datetime` は 22、`time` は `h:mm:ss`（21）です。
- `.xlsb` から読み込んだ描画は `.xlsx` のものと同じように編集できます。テーブルの作成や名前の変更では、Excel が拒否する名前と範囲を拒否します。
- `LEN`、`MID`、`FIND`、`SEARCH`、`REPLACE` は、絵文字のような基本多言語面の外の文字を、プロファイルではなくワークブックの[互換性バージョン](/ja/workbook/recalculation#compatibility-version)に従って数えます。新しいワークブックと、バージョン 2 を持つファイルでは 1 文字です。バージョンを持たないファイル（ほかのツールが書いたものや、Excel がバージョン 1 で保存したもの）と、バージョン 1 を持つファイルでは 2 文字です。以前は Windows のプロファイル（既定の `win-365-en_US` を含む）ではどこでも 2 文字、Mac のプロファイルではどこでも 1 文字と数えていました。
- 保存時に、セル書式のインデックスを Excel と同じ規則で振り直します。同じ書式は 1 つにまとめ、使われていない書式は除くので、保存して開き直したワークブックでは、同じセルの `getCellXfIndex` が以前と違う値を返すことがあります。インデックスが指す書式そのものは変わりません（[保存されるファイルのセル書式](/ja/workbook/file-formats#cell-formats-in-a-saved-file)）。

すべての変更はガイドの [Behaviour changes under an unchanged name](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#behaviour-changes-under-an-unchanged-name) にあります。

### コマンドライン

終了ステータスは次のとおりです。`0` は成功、`1` はエンジンが要求を拒否した場合、`64` は使い方の誤り、`65` は `eval` で解析できない数式、`66` は読めない入力ファイル、`73` と `74` は出力やストリームのエラーです。`--json` の出力はすべて `"format": 1` を持つオブジェクトです。`formulon --version` は `formulon <version>` を出力し、`-` という名前の入力は標準入力から読み、`-o -` は標準出力へ書きます。`recalc -o` は拡張子 `.xlsx` か `.xlsb`（または `--format`）で形式を選びます。`dump` の表示を切り替えるフラグは 1 つのオプションになりました。

```diff
- formulon dump --values book.xlsx
+ formulon dump --view values book.xlsx
```

変わった出力のキーはガイドの [Command line](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#command-line) にあります。

### C ABI

C から使う場合は再コンパイルが必要です。すべてのレコードは `uint32_t struct_size` で始まり、`FM_STRUCT_INIT(T)`（C++ は `fm_struct_init<T>()`）で設定します。シートを扱う関数はすべて `size_t sheet_index` を取り、件数を返す関数は出力引数に書き込み、入力レコードは `const` ポインターで渡し、省略できる値の読み取りは `out_present` で有無を返します。レコードは役割で名前が決まり、`_spec_t` は入力、`_info_t` は出力、`_t` はその両方、`_patch_t` は部分更新で、そのフィールドは `fm_patch_op_t` を持ちます。機能ごとの範囲レコードは `fm_cell_rect_t` 1 つに置き換わり、名前の衝突と状態による拒否は `FM_STATUS_ALREADY_EXISTS` と `FM_STATUS_PRECONDITION_FAILED` を返します。ポインターを返す関数は、それがいつまで有効かを明記しています。

```diff
- fm_workbook_insert_rows(wb, sheet, row, count);
+ fm_sheet_insert_rows(wb, sheet_index, first, last);
```

`fm_sheet_set_hyperlink(wb, sheet_index, hl)` にはセルの引数も `NULL` の形もなく、`fm_sheet_remove_hyperlink(wb, sheet_index, range)` は矩形を受け取り、`fm_localize_formula` / `fm_canonicalize_formula` は `fm_reference_notation_spec_t` を受け取ります。関数とレコードごとの変更はガイドの [C ABI changes](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md#c-abi-changes) にあります。

## 追加されたもの

- `Sheet.insertCells(range, shift)` と `deleteCells(range, shift)`（Python は `insert_cells`、`delete_cells`、C は `fm_sheet_insert_cells`、`fm_sheet_delete_cells`）は、`CellShift` で帯のセルを動かします。`Down` と `Right` は挿入、`Up` と `Left` は削除です。行全体や列全体の範囲は `insertRows` や `insertColumns` と同じに動きます。呼び出しに合わない方向や、テーブル、旧式の配列ブロック、データテーブル、ピボットテーブルに食い込む操作は `InvalidArgument` か `PreconditionFailed` になり、ワークブックは変わりません。
- `ws.listCircularReferences()` と `ws.isCellStale(row, col)`（Python は `list_circular_references`、`is_cell_stale`。C は `fm_sheet_get_circular_reference_count` / `_at`、`fm_sheet_is_cell_stale`）は、解決されていない循環のセルを列挙し、手動計算で数式セルの値が古いままかどうかを返します（[再計算](/ja/workbook/recalculation#circular-references)）。
- `wb.getCompatibilityVersion()` / `setCompatibilityVersion(version)`（Python は `get_compatibility_version`、`set_compatibility_version`。C は `fm_workbook_get_compatibility_version`、`fm_workbook_set_compatibility_version`）は、Excel の互換性バージョンを読み取り、設定します。値は `.xlsx` と `.xlsb` に保存されます。
- `.xlsb` の保存で、印刷設定、AutoFilter、ノートとスレッドコメント、ユーザー定義のテーブルスタイルをワークブックから書き出します（[ファイル形式](/ja/workbook/file-formats#xlsb)）。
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
- dispose し忘れた WASM の `Workbook` は、ネイティブパッケージと同じく、ガベージコレクションで解放されることがあります。[API の規約](/ja/guides/api-conventions#lifetime) を参照してください。
- JavaScript の `getTypedValue`、`getDate`、`getUsedRange`、`iterRows`、`getTabColor`、`setTabColor`、`enumName`、`ExcelError` クラスと、Python の対応するメンバー。`Workbook` はシートを反復でき、`getMemoryUsage` はネイティブ版と同じく WebAssembly パッケージにもあります。
- `eval -` は標準入力から数式を読み、`eval --in FILE` はワークブックに対して評価し、`dump --range A1:B2` はダンプを範囲で絞り、`--local` はローカライズされた数式テキストを受け付けます。
