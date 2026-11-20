---
description: 'セルの書式とその土台となるスタイルテーブル、名前付きセルスタイル、属性だけを変更する範囲スタイル、ワークブックの設定と保護を JavaScript と Python から扱います。'
---

# 書式とワークブック設定

セルの書式、その土台となるスタイルテーブル、名前付きセルスタイル、そしてワークブック自体に保存される設定と保護を説明します。

`Workbook.createDefault()`（および `fm_workbook_create_default`）は、Excel の最小スタイル表から始まります。フォント、罫線、セルスタイルのインデックス `0` と、塗りつぶしのインデックス `0`（`none`）、`1`（`gray125`）が最初から存在します。そのため、重複しない最初の `wb.ooxml.addFont()` / `wb.ooxml.addBorder()` は `1`、新しい最初の `wb.ooxml.addFill()` は `2` を返します。CJK ロケールの `createForProfile()` ではインデックス `1` にふりがなフォントがすでに存在する場合があるため、スタイル表が空だと仮定せず、返り値のインデックスを使ってください。

パーツ単位のメンバー（フォント、塗り、罫線、数値書式、XF の各テーブル、差分書式、パススルーパーツ）は `wb.ooxml` に、セル・行・列の XF インデックスやワークシート要素の XML 断片は `ws.ooxml` にあります（Python は `wb.ooxml.get_font(...)`、`ws.ooxml.get_auto_filter_xml()`）。`wb.setDefaultFont()` はフォントスロット `0` を置き換えます。`wb.ooxml.setFont()` は既存の任意のフォントスロットをその場で置き換えます。テーマにリンクしたフォント（`scheme` が `Minor` か `Major`）は、Excel が名前を変えるときにテーマから名前を受け取ります。ワークブックの読み込み時、そのようなフォントを設定・追加したときや `scheme` を指定して部分更新したとき、テーマのフォントを変更・適用・リセットしたとき、プロファイルを変えたときです。名前は、`ja`、`ko`、`zh`、`th` のプロファイルではその文字体系に対するテーマのフォント、それ以外ではテーマの Latin のフォントです。その文字体系のフォントがテーマになければ名前を保ち、サイズ、ファミリー、文字セットは変えません。保存時は、フォントが持つ名前をそのまま書きます（[ファイル形式](/ja/workbook/file-formats#fonts-and-styles-in-a-saved-file)）。フォント名を指定し、`scheme` を指定しないフォントの部分更新（`updateCellFormat` の `font.name`）は、名前が同じでも、Excel がフォント名を設定したときと同じく `scheme` を `None` にします。テーマにリンクしたフォントは、保存している名前にかかわらずテーマのフォントで描かれるためです。サイズだけの更新はリンクを保ち、`scheme` を指定すればそれが優先されます。書体が変わる名前は Excel がその書体に持つ `family` と `charset` を受け取り、書体が変わらない名前はそれらを保ち、`family` や `charset` を指定すればそれが優先されます。`font: {}` のように何も指定しないグループは何も変えません。`family`、`charset`、`scheme` のいずれも持たないフォントは、ファイルの読み込み時と、`setDefaultFont`、`wb.ooxml.setFont`、`addFont` に渡したときに同じ書体の表から補われるため、`getFont` は補った値を返します。`family` のない `游ゴシック` は `family` 3、`charset` 128 になります。セルの実効書式には行や列の設定も使われますが、セルに明示したスタイル `0` はそれらに優先し、書式未設定とは区別されます。

`ws.updateCellFormat(range, patch)` は、セルの書式を設定する高レベルの方法です。1 回の呼び出しで、数値書式、フォント、塗り、罫線、配置、保護のパッチを範囲内のすべてのセルにマージし、`ws.getCellFormat(cell)` は結果の `CellFormat` を読み取ります。省略したキーは値を保ち、`null`（Python は `None`）は消去できるキーを消去します。列全体（`"D:D"`）、行全体（`"3:3"`）、シート全体の範囲は、その軸に書式を設定するので、あとからそこに入力したセルにも書式が付きます。同じ書式は 1 つのスタイルレコードを共有するため、`wb.ooxml` と `ws.ooxml` にある以下のインデックスを使う呼び出しは、`cellXfs` を自分で管理するコード向けです。列や行の書式は `ws.updateCellFormat('B:B', patch)`、`ws.updateCellFormat('3:3', patch)` で設定します。パッチ内の色は `'#RRGGBB'` 文字列か `Color` です。Python では `ws.update_cell_format(range, number_format=..., font={...})` と書きます。[値を読み書きする](/ja/tasks/cells#format-cells)も参照してください。

`ws.ooxml.setColumnXfIndex()` / `set_column_xf_index()` と `ws.ooxml.setRowXfIndex()` / `set_row_xf_index()` は、両端を含む列または行の範囲 `(first, last, xfIndex)`、または A1 形式の範囲（`'B:D'`、`'3:5'`）とインデックスでスタイル XF を設定します。`ws.ooxml.getColumnXfIndex(col)` と `getRowXfIndex(row)` はインデックスを読み戻し、なければ `null` です。`resetColumnXfIndex()` / `resetRowXfIndex()` はそのスタイル設定だけを削除し、範囲の幅または高さ、非表示、アウトラインの属性を保持します。後から書き込む未設定セルは列または行のスタイルを受け取り、両方が範囲を覆う場合は行のスタイルが優先されます。

`ws.ooxml.setCellXfIndex(row, col, 0)` は明示的な標準スタイルであり、行や列のスタイルに優先します。空白セルが存在するのは、そのセル自身の書式がある間だけです。自身の書式とは、既定以外の書式か、行または列の書式を上書きする明示的な既定の書式を指します。そのため、行や列の書式がない空白セルに `0` を設定しても何も保存されず、自身の書式を持たない空白セルに `setBlank` を使うとセルは削除されます。`ws.ooxml.resetCellXfIndex()` / `reset_cell_xf_index()` はセルの直接指定を削除し、空白セルが再び行または列のスタイルを継承できるようにします。その書式しか持たない空白セルは削除されます。行または列の書式が後で取り除かれた明示的な既定の書式は、メモリには残りますが保存されず、その削除の後に `restoreRangeXfs` を実行しても元には戻りません。値、数式、コメントは保持され、存在しないセルは作成されません。空白でないセルは既定 XF の所有を維持します。`ws.ooxml.getCellXfIndex(cell)`（Python は `get_cell_xf_index`）は、セル自身の XF インデックスを返します。内容があって自身の書式を持たないセルは `0` で、内容も自身の書式もない位置は `null`（`None`）です。行や列の書式を継承しているだけの空白セルも `null` になります。`ws.ooxml.listCellXfIndices(range?)`（Python は `list_cell_xf_indices`）は、自身の書式が `0` 以外のセルを書式付きの空白セルも含めて列挙します。`listCells` はこれらの空白セルを含みません。`ws.ooxml.getEffectiveStyle(row, col).source` / `get_effective_style(row, col).source` で、継承したスタイルとセルの直接指定を区別できます。

JavaScript の `wb.setCellStyle(record)` は `CellStyleInput` を受け取ります。必須は `name` だけで、`styleXfIndex`、`builtinId`、`outlineLevel`、`hidden`、`customBuiltin` は省略できます。`getCellStyle` が返す `CellStyle` はそのまま渡せます。Python は snake_case のフィールドを持つ `wb.set_cell_style(CellStyle(...))` を使います。XF はセル XF ではなく、名前付きスタイルの基底を指定します。`wb.removeCellStyle(name)` / `remove_cell_style(name)` で名前付きスタイルを削除できます。この 3 つは組み込みスタイルを、保存されている名前でも、ワークブックのプロファイルの言語での名前でも見つけます。たとえば `getCellStyle('Comma')` と、`ja_JP` での `getCellStyle('桁区切り [0.00]')` は同じレコードを読みます。組み込みスタイルに対する `setCellStyle` は `builtinId` と `outlineLevel` を保ち、レコードの `builtinId` が異なる場合は `StatusCode.AlreadyExists` で失敗します。`wb.ooxml.setCellStyleXf()` は、変更したスロットを使う組み込みスタイルすべてに `customBuiltin` を付けます。Excel が組み込みスタイルの書式を編集したときと同じで、これにより保存時にもそのスタイルが残ります。保存時のスタイルの書き方は[ファイル形式](/ja/workbook/file-formats#fonts-and-styles-in-a-saved-file)を参照してください。テーマ、解決済みの色、実効書式、表示文字列は [表示とレイアウト](/ja/workbook/presentation) を参照してください。

ふりがなは `ws.getCellPhoneticRuns(row, col)` / `ws.setCellPhoneticRuns(row, col, runs)`（Python は `get_cell_phonetic_runs()` / `set_cell_phonetic_runs()`）で UTF-16 のテキスト範囲として順序付きで取得・設定できます。`ws.getCellPhoneticProperties()` / `ws.setCellPhoneticProperties()` は、ルビのフォント、かなの形式、配置を、読みとは別に制御します。セルの値を書き換えると、読みとプロパティの両方が消えます。

## 名前付きセルスタイル {#named-cell-styles}

名前付きセルスタイルは、Excel の「セルのスタイル」ギャラリーの項目です。書式を持つ `<cellStyleXfs>` 表のスタイル XF と、その XF に名前を付ける `CellStyle` レコードの 2 つで成り立ちます。スタイルを使うセルは、自分の XF の `styleXfIndex` でスタイルを指します。スタイル XF の表は `wb.ooxml` に、名前付きスタイルは `wb` にあります。

::: code-group

```js run [JavaScript]
import createFormulon, { HorizontalAlign, VerticalAlign } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)

const plain = {
  fillIndex: 0, borderIndex: 0, numFmtId: 0,
  horizontal: HorizontalAlign.General, vertical: VerticalAlign.Bottom, wrapText: false,
}
const fontIndex = wb.ooxml.addFont({ ...wb.ooxml.getFont(0), bold: true })
const styleXf = wb.ooxml.addCellStyleXf({ ...plain, fontIndex })
wb.setCellStyle({ name: 'Emphasis', styleXfIndex: styleXf })

// A cell XF that inherits from the style, applied to A1.
const cellXf = wb.ooxml.addCellXf({ ...plain, fontIndex, styleXfIndex: styleXf })
ws.setValue('A1', 'Total')
ws.ooxml.setCellXfIndex('A1', cellXf)
console.log(ws.getCellFormat('A1').font.bold) // true
```

```python run [Python]
import dataclasses

from formulon import CellStyle, CellXfInput, HorizontalAlign, VerticalAlign, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    plain = CellXfInput(
        font_index=0, fill_index=0, border_index=0, num_fmt_id=0,
        horizontal=HorizontalAlign.GENERAL, vertical=VerticalAlign.BOTTOM,
        wrap_text=False,
    )
    font_index = wb.ooxml.add_font(dataclasses.replace(wb.ooxml.get_font(0), bold=True))
    style_xf = wb.ooxml.add_cell_style_xf(dataclasses.replace(plain, font_index=font_index))
    wb.set_cell_style(CellStyle(name='Emphasis', style_xf_index=style_xf))

    # A cell XF that inherits from the style, applied to A1.
    cell_xf = wb.ooxml.add_cell_xf(dataclasses.replace(plain, font_index=font_index, style_xf_index=style_xf))
    ws['A1'] = 'Total'
    ws.ooxml.set_cell_xf_index('A1', cell_xf)
    print(ws.get_cell_format('A1').font.bold)  # True
```

:::

`wb.getCellStyle(name)` は名前に対応するレコードを返し、なければ `null`（Python は `None`）を返します。`listCellStyles()` は名前付きスタイルをファイルの順に列挙します。`wb.ooxml.listCellStyleXfs()` と `getCellStyleXf(index)` はスタイル XF の表を読み、既存の名前で `setCellStyle` を呼ぶとその項目を置き換えます。Python では `get_cell_style`、`list_cell_styles`、`list_cell_style_xfs`、`get_cell_style_xf` です。

`ws.setRowAutoHeight(first, last, heightPt)`（Python は `set_row_auto_height`）は、`first` 行から `last` 行までの自動高さのキャッシュとして、ポイント単位の `heightPt` を保存します。手動の高さを固定する `setRowHeight` と違い、行は内容とフォントに追従し続けます。2 つのインデックスの代わりに `'3:5'` のような範囲文字列も使えます。

## ワークブックの設定と保護 {#workbook-settings-and-protection}

`<calcPr>` の設定には `wb` の型付きアクセサがあります。`getFullPrecision()` / `setFullPrecision()`（false は「表示桁数で計算」）、`getCalcOnSave()` / `setCalcOnSave()`、`getRefMode()` / `setRefMode()`（`RefMode.A1` または `RefMode.R1C1`）です。これらはワークブックの状態を記録するだけで、評価は変わりません。その他の `<calcPr>` 属性は再保存でも保持されます。`getLocation()` / `setLocation({ directory, fileName })`（Python は `get_location()` / `set_location(WorkbookLocationInput(file_name=..., directory=...))`）は、ワークブックの保存場所を `WorkbookLocation` として保持します。`fileName` は拡張子付きのファイル名、`directory` はフォルダーで、フォルダーのない名前だけなら `null` です。場所を設定するまで `getLocation()` は `null` で、バイト列から読み込んだ場合も未設定のままです。コマンドラインツールは入力パスを絶対パスにして設定し、`recalc -o` は保存の前に出力パスを設定します。場所はメタデータで、ファイルシステムには触れません。フォルダーは絶対パスで、POSIX（`/a/b`）、ドライブ（`C:\a\` は `C:/a` と読み戻されます）、UNC（`//server/share/a`）のいずれかの正規形で保存されます。相対フォルダーや、ブックの拡張子がないファイル名は `StatusCode.InvalidArgument` です。ファイル名を設定している間は、ワークブック自身の定義名への参照が `[0]!Name` ではなく `Book.xlsx!Name` と読まれ、数式に入力した `[Book.xlsx]Sheet1!A1` はこのワークブックを指し、外部リンクは作られません。フォルダーは `CELL("filename")`（フォルダーを設定するまでは `""`）、保存するファイルに書くフォルダーのパス、保存時のローカルのリンク先の相対形式に使われます。`wb.formatReference(range, { sheetName, absolute })`（Python は `format_reference(range, *, sheet_name=None, absolute=False)`）は、A1 文字列、`CellRect`、`ParsedReference` のいずれかの `range` を A1 形式のテキストにします。`sheetName` は修飾子を指定し（`ParsedReference` のシート名より優先されます）、`absolute` は `$` 付きで書きます。`getDate1904()` / `setDate1904()` は日付システムを読み取り、切り替えます。切り替えても保存済みのシリアル値は変換されないため、すべての日付が 1462 日ずれます。Python では `get_full_precision()`、`get_calc_on_save()`、`get_ref_mode()`、`get_date1904()` と、対応する `set_` メソッドを使います。

`getWorkbookProtection()` / `setWorkbookProtection(protection)` は `<workbookProtection>` を読み取り、置き換えます。引数は `WorkbookProtectionInput` で、どのキーも省略できます（省略したフラグは `false`、スピン回数は `0`、文字列は省略か `null` で未設定）。読み取りが返す `WorkbookProtection` はそのまま渡せます。キーは `lockStructure`、`lockWindows`、`lockRevision`、従来形式のパスワードハッシュ、`workbook*` と `revisions*` のアルゴリズム・ハッシュ・ソルト・スピン回数です。ハッシュはホストが計算した値のまま保存され、エンジンはロックを強制せず、レコードがモデル化していない属性は保持されます。すべて空のレコードを渡すと要素を削除します。Python では `get_workbook_protection()` / `set_workbook_protection()` で、`WorkbookProtectionInput` か `WorkbookProtection` を渡します。

シートの `<protectedRange>` は `ws.listProtectedRanges()` で列挙し、`ws.addProtectedRange(input)`、`ws.updateProtectedRange(protectedRange, patch)`、`ws.removeProtectedRange(protectedRange)` で管理します。`protectedRange` はエントリの番号か名前です。各エントリは `name`（空でなく、シート内で一意）、1 つ以上の `CellRect` か A1 形式の範囲（または A1 文字列 1 つ）を並べた `ranges`、パスワードハッシュ、アルゴリズム、ソルト、スピン回数、セキュリティ記述子のフィールドを持ちます。範囲は行・列の編集に追随して移動します。更新ではパッチに書いたキーだけが変わります。`ranges` を省略すると、エンジンが解析できなかった範囲も含めて保存済みの範囲が残り、空の `ranges` は `StatusCode.InvalidArgument` で失敗します。追加では `name` と `ranges` が必須で、ほかのキーは省略すると未設定です（`ProtectedRangeInput`）。1 から 255 の UTF-16 単位に収まらない `name` や 8,191 を超える矩形は、Excel と同じ上限で `StatusCode.InvalidArgument` になります。この上限を超える範囲をファイルから読み込んだ場合は、保存されているとおりに読み戻します。`.xlsx` の保護範囲にある `<securityDescriptor>` 子要素はセキュリティ記述子として読み込み、Excel と同じく属性として書き戻します。セキュリティ記述子は、渡したテキストではなく Excel が保存する表記で読み戻されます。SID の別名は大文字になり、所有者、グループ、DACL の各セクションはこの順に並び、権限はトークンで表されます。Excel が捨てる記述子、つまり固定値を持たない SID（`DA` のようなドメイン相対の別名）を含むもの、未知の別名を含むもの、大文字を含まないテキストは保存されず、`null` として読み戻されます。範囲そのものは残ります。`listProtectedRanges()` で読んだ `ProtectedRange` はそのまま入力にもパッチにも渡せ、`null` で 5 つのパスワードフィールドのどれでも（`legacyPasswordHash` を含めて）消去できます。Python では `list_protected_ranges()`、`add_protected_range()`、`update_protected_range()`（キーワード専用で既定値は `UNCHANGED`）、`remove_protected_range()` です。

## 属性だけを変更する範囲スタイル {#attribute-only-range-styles}

`ws.ooxml.getRangeXfBases(range)` / `get_range_xf_bases(range)` は、選択範囲のいずれかのセルが実際に解決するセル XF を昇順で返します。独自の XF を持つセルはその XF、それ以外のセルは行・列のスタイルまたは既定（`0`）のスタイルに解決します。選択範囲がすべて書式付きセルで覆われていれば `0` は含まれず、全域で行スタイルに隠れる列スタイルも含まれません。属性だけを変更する場合は、まずこの一覧を読み、`wb.ooxml.addFont()` / `wb.ooxml.addCellXf()`（Python は `add_font()` / `add_cell_xf()`）で変更後の XF を作り、変更前の XF から変更後の XF への `Map` を `ws.ooxml.remapRangeXfs(range, mapping)` に渡します（プレーンなオブジェクトは `TypeError` です）。Python の `remap_range_xfs(range, mapping)` は `{from_xf: to_xf}` の辞書を受け取ります。取り消しが必要な操作では先に `snapshotRangeXfs()` / `snapshot_range_xfs()` を取得し、そのバイト列を `restoreRangeXfs()` / `restore_range_xfs()` に渡して書式状態を戻します。`ws.ooxml.getRangeXfBasesExcluding(range, excluded)`（Python は `get_range_xf_bases_excluding()`）は、`excluded` のセル（`CellAddress` か A1 形式のセル）を除いた基底の一覧を返します。そのセルをホスト側で解決する場合に使います。

再マッピングは対象となる行・列のスタイルと既存セルの XF を書き換えますが、値と数式は変更しません。通常の有限範囲では空白セルもすべて自身の書式を持ちます。行・列またはワークシート全体の選択は行や列の書式として書き込み、空白セルが自身の書式を持つのは、行が列より優先される関係で解決結果が変わる位置だけです。`0` に変換された空白セルは、行または列の書式を上書きする位置にだけ残ります。変換先がセル XF 表の範囲外なら `StatusCode.IndexOutOfRange`（最初に検査します）、範囲が 134,217,728 セルを超え、行全体または列全体の選択でもなければ `StatusCode.SecurityResourceLimit` で、どちらも状態を変更せずに失敗します。`snapshotRangeXfs`、`restoreRangeXfs`、`listCellXfIndices` にはセル数の上限がありません。大きな矩形の面積に比例する結果は、範囲を分けて読みます。`snapshotRangeXfs` が書くのはバージョン 2 の取得データで、書式付き空白セルの連続区間を記録します。`restoreRangeXfs` はバージョン 1 も受け付け、取得データとして正しくないバイト列は `StatusCode.InvalidArgument` です。

`ws.ooxml.setRangeXfIndex(range, xfIndex)`（Python は `ws.ooxml.set_range_xf_index(range, xf_index)`）は、セルスタイルの XF インデックスを両端を含む矩形へ 1 回で適用します。空白セルはそれを自身の書式として持つため、空の帳票領域にも罫線を設定できます。書式付きの空白セルは行ごとに列の連続区間として保持するので、矩形が使うメモリは行数に比例します。行全体または列全体は行や列の書式として書き込み、セルは増えません。そのため、そこでの `getCellXfIndex` は `null` を返し、有効なスタイルにはその書式が出ます。`0` を設定すると、空白セルが残るのは行または列の書式を上書きする位置だけです。セル XF 表の範囲を超えるインデックスは `StatusCode.IndexOutOfRange` で、これが最初に検査されます。134,217,728 セルまでの矩形はどれも受け付け、それを超える矩形は、行全体または列全体の選択でなければ `StatusCode.SecurityResourceLimit`（Python は `SecurityError`）で失敗し、何も変更しません。

## 条件付き書式 {#conditional-formats}

`ws.addCfRule()` / `add_cf_rule()` でルールを追加し、`ws.evaluateCfRange()` / `evaluate_cf_range()` で一致するセルを調べます。ルールの種類、差分書式、データバー、カラースケール、アイコンセット、`today` オプションについては [条件付き書式](/ja/workbook/conditional-formats) を参照してください。
