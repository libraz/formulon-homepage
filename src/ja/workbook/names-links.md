---
description: 'WASM・Native Node・Python の API で扱う、名前、セルの結合、ハイパーリンク、行と列の非表示とアウトライン、シート保護です。'
---

# 名前・結合・ハイパーリンク・アウトライン {#names-merges-hyperlinks-and-outlines}

定義名、セルの結合、ハイパーリンク、行と列のアウトライン、シート保護は、[シート・セル・構造](/ja/workbook/operations)で説明している `Workbook` と `Sheet` のハンドルで設定します。

<CellFeatureDemo feature="names" />

## できること

- `wb.setDefinedName` で、ブックまたはシートをスコープとする名前を定義し、数式で使う。
- `ws.addMerge` で範囲を結合し、結合を一覧表示または解除する。
- URL またはブック内の場所へのハイパーリンクを設定する: [ハイパーリンクの範囲](#hyperlink-ranges)
- 行と列を非表示にし、0 から 7 のアウトラインレベルを設定する。
- アウトライングループを要約する行または列に、折りたたみのフラグを設定する。
- シート保護を読み取り、置き換え、更新する。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[10], [20], [30]])
wb.setDefinedName({ name: 'Sales', formula: 'Sheet1!$A$1:$A$3' }) // workbook scope
wb.setDefinedName({ name: 'Rate', formula: '0.1', scope: 0 }) // local to sheet 0
ws.setFormula('B1', '=SUM(Sales)*(1+Rate)')
ws.addMerge('A5:C5')
ws.setHyperlink({ target: 'https://formulon.libraz.net', display: 'Docs', range: 'A6' })
ws.setHyperlink({ target: null, display: 'Back to top', location: 'Sheet1!A1', range: 'A7' })
ws.setRowHidden(2, 2, true) // first row, last row
ws.setColumnOutline(3, 5, 1) // first column, last column, level
console.log(ws.getValue('B1')) // 66
```

```python run [Python]
from formulon import DefinedNameInput, HyperlinkInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A3"] = [[10], [20], [30]]
    wb.set_defined_name(DefinedNameInput("Sales", "Sheet1!$A$1:$A$3"))  # workbook scope
    wb.set_defined_name(DefinedNameInput("Rate", "0.1", scope=0))  # local to sheet 0
    ws["B1"] = "=SUM(Sales)*(1+Rate)"
    ws.add_merge("A5:C5")
    ws.set_hyperlink(HyperlinkInput(range="A6", target="https://formulon.libraz.net", display="Docs"))
    ws.set_hyperlink(HyperlinkInput(range="A7", target=None, display="Back to top", location="Sheet1!A1"))
    ws.set_row_hidden(2, 2, True)
    ws.set_column_outline(3, 5, 1)
    print(ws["B1"])  # 66.0
```

:::

Python では各メソッドの snake_case 名を使います。

## 定義名 {#defined-names}

### 名前の設定と読み取り {#defined-names-api}

`wb.setDefinedName({ name, formula, scope, comment, hidden })` は名前を 1 つ書き込みます。`scope` にシート（`SheetRef`: 番号、名前、`Sheet`）を渡すとそのシートに限定した名前になり、省略するか `null` にするとワークブックスコープです。

名前の数式は先頭の `=` の有無を問わず受け付け、読み戻しでは `=` が付きます。次の 2 つの入力は拒否されます。

- `==` で始まる数式は `StatusCode.ParserUnexpectedToken` で失敗します。
- 空の数式は `StatusCode.InvalidArgument` で失敗します。

名前の削除は `wb.removeDefinedName(name, scope?)` を使います。`wb.listDefinedNames()` は名前を `scope`（ワークブックスコープなら `null`、それ以外は名前を限定したシートの番号）付きで列挙し、`wb.getDefinedName(name, scope?)` は 1 件を返します（なければ `null`）。`scope` は `setDefinedName` と同じ値を受け取ります。Python では `set_defined_name(DefinedNameInput(...))`、`list_defined_names()`、`get_defined_name(name, scope=None)` を使います。

### 名前の置き換え {#replacing-a-name}

`comment` と `hidden` は同じレコードの一部です。同じスコープに既にある名前を書き込むと名前全体が置き換えられるため、省略した `comment` や `hidden` は既定値（コメントなし・表示）に戻ります。数式だけを変える場合も属性を渡し直してください。

`wb.resolveDefinedNameKey(input)`（Python は `resolve_defined_name_key`）は、同じ引数の `setDefinedName` が保存する先のキー `{ name, scope }` を、ブックを変更せずに返します。設定が失敗する入力では、設定と同じ例外を投げます。設定は数式、コメント、非表示フラグをまとめて置き換えるので、コメントと非表示フラグを残して編集するときは、キーを解決し、そのキーにある項目を読んでから設定します。

```ts no-run
const key = wb.resolveDefinedNameKey(input);
const prev = wb.getDefinedName(key.name, key.scope);
wb.setDefinedName({ ...input, comment: prev?.comment ?? null, hidden: prev?.hidden ?? false });
```

### 名前の衝突と検索 {#name-collisions}

追加、名前の変更、コピーで付ける名前は、Excel の文字列比較で既存の名前と等しいときに衝突します。この比較では大文字と小文字、全角と半角、ひらがなとカタカナを区別しないため、`Budget` と `BUDGET` も、`データ` と `ﾃﾞｰﾀ` も衝突します。

名前による検索は、次の順で最初に一致したものを選びます。

1. 完全に一致するもの。
2. 大文字と小文字だけが違うもの（Unicode の単純ケースフォールディング）が 1 つ。
3. この比較で等しいものが 1 つだけ。

より近い一致がなく、該当するものが 2 つ以上あるときは何も選びません。数式の `=ä` は名前 `Ä` に解決されます。

シート、テーブル、テーブルの列、テーブルスタイルとセルスタイル、保護範囲、ピボットを含め、名前を持つすべてのコレクションが同じ規則に従います。人物の ID は大文字と小文字の違いだけを無視して比較します。

### 複数範囲の名前 {#multi-area-names}

名前の定義が `Sheet1!$A$1,Sheet1!$B$1` のように括弧のないカンマ区切りの場合は、ファイルから読み込んだときも `setDefinedName` で設定したときも、Excel の保存形式どおり、両方の範囲を指す 1 つの参照として扱い、保存時もその書き方を保ちます。末尾や連続したカンマは、引き続き解析エラーで拒否されます。

`A1` が `4`、`B1` が `6` のとき、そのような名前 `U` に対する `=SUM(U)` は `10`、`=INDEX(U,1,1,2)` は 2 つ目の範囲を読んで `6` を返します。範囲が別々のシートにある名前に対する `INDEX` は `#VALUE!` です。複数範囲の印刷範囲と印刷タイトルは、`.xlsx` と `.xlsb` のどちらに保存しても保たれます。

### 接頭辞なしの組み込みの名前 {#built-in-names}

組み込みの名前を `Print_Area` のように `_xlnm.` 接頭辞なしで（大文字小文字を問わず）入力すると、数式を入力したシートから見える組み込みの名前を参照し、接頭辞付きで保存されます。`Sheet1` の印刷範囲が `A1:B3` なら、そのシートの `=ROWS(Print_Area)` は `3` です。

- 入力したとおりの綴りの定義名がある場合はそちらが優先され、シートのローカルな名前はブックの名前より優先されます。
- シートで修飾した名前は、組み込みの名前かどうかにかかわらず、まずそのシートの名前を探します。そのシートに定義があれば修飾子はそのまま残り、なければブック全体の名前を参照して `[0]!Name` として保存されます。数式のテキストでは `[0]` の部分がブックのファイル名で表示されます。修飾した名前に、入力したシート自身の組み込みの名前は使いません。
- 何も参照しない組み込みの名前は正規の綴りのまま保存され（`print_titles` は `Print_Titles`）、`#NAME?` になります。
- 読み戻す数式のテキストでは接頭辞を外して表示するため、保存された `=ROWS(_xlnm.Print_Area)` は `=ROWS(Print_Area)` と読めます。
- 存在しない名前に対する `AREAS` は `#NAME?` です。

### 組み込みの名前とプロファイルのロケール {#built-in-names-locales}

ファイルから読んだセルの数式にある接頭辞なしの組み込みの名前は、その名前を英語で綴るロケールのプロファイル（en_US や ja_JP など）でブックを開いたときだけ組み込みの名前を参照します。`Criteria` を `Suchkriterien` と綴る de_DE では、保存された `=ROWS(Criteria)` は同じ綴りのユーザー定義の名前だけを参照し、その名前がなければ `#NAME?` になります。英語で入力した数式では、どのプロファイルでも接頭辞なしの組み込みの名前を参照します。

`setDefinedName` は、プロファイルのロケールで組み込みの名前を表す綴りを、その組み込みの名前として保存します。en_US や ja_JP では `Print_Area` が `_xlnm.Print_Area` として保存され、de_DE では `Druckbereich` が同じように保存されます。de_DE の英語の `Print_Area` は通常の名前のままです。en_US は入力した大文字小文字を保ち（`PRINT_AREA` は `_xlnm.PRINT_AREA`）、ほかのロケールは正規の大文字小文字で保存します。

ブック全体のスコープ（`scope` を省略するか `null`）で新しく `Print_Area` や `Print_Titles` を設定すると（ロケールの綴りでも `_xlnm.` 付きでも）、アクティブなシートによって扱いが変わります。

| アクティブなシート | 結果 |
| --- | --- |
| ワークシート | 入力した本体のまま、数式がどのシートを指していてもアクティブなワークシートのローカルな名前になるので、そのワークシートの `ws.getPrintArea()` で読めます。 |
| グラフシート | ブック全体のスコープのままです。グラフシートに印刷範囲や印刷タイトルを付ける方法はこれだけで、`setPrintArea` と `setPrintTitles` はグラフシートを拒否します。 |
| ダイアログシートまたはマクロシート | `StatusCode.InvalidArgument` になります。 |

ワークシートではないシートのスコープで新しく設定したときも `StatusCode.InvalidArgument` です。シートのスコープで設定した名前はそのシートに残り、既存の項目はその場所で更新され、ほかの組み込みの名前は指定したスコープのままです。`getDefinedName` と `removeDefinedName` も入力した綴りを同じ規則で解決し、スコープは引き続きキーの一部です。

`Workbook.load(bytes, { profileId })` はファイルを同じ規則で読みます。`_xlnm.` なしで保存されていても、そのプロファイルのロケールで組み込みの名前を表す綴りの定義名は組み込みの名前として読み込まれ、その名前を指す数式もそれに従います。ただし、その組み込みの名前がすでにその名前のスコープから見えている場合は除きます。

ブック全体のスコープの `Druckbereich` は de_DE で `_xlnm.Print_Area` として読み込まれ、`=ROWS(Druckbereich)` は `=ROWS(Print_Area)` と読み戻されます。en_US、ja_JP、既定のプロファイルでは通常の名前のままで、すでに自身の `_xlnm.Print_Area` を持つシートのスコープの `Druckbereich` も同様です。

## 結合 {#merges}

`ws.listMerges()` はシート上の結合をすべて返します。`ws.removeMerge(range)`（`'A1:B2'` も可）は範囲と重なる結合をすべて削除し、重なるものがなければ `StatusCode.NotFound` を投げます。`ws.clearMerges()` はすべてを削除します。

## ハイパーリンク {#hyperlinks}

`ws.setHyperlink(link)`（Python は `set_hyperlink`）は、`link.range` とまったく同じ範囲を対象とするハイパーリンクを設定します。`range` は必須です。同じ範囲のリンクがあればその位置で置き換え、なければ末尾に追加するので、Excel と同じく範囲の重なるリンクが共存します。ハイパーリンクは、外部リンクなら `target` に URL を渡し、ブック内のリンクなら `target` を `null` にして `location` に A1 形式の移動先を渡します。

- `ws.listHyperlinks()` は追加した順（読み込み直後はファイルの順）にリンクを返し、各リンクに `range` があり、ブック内のリンクの `target` は `null` です。
- `ws.getHyperlink(cell)` はそのセルを含むリンクのうち最も早く追加されたものを返します。
- `ws.removeHyperlink(range)` は範囲と交わるリンクをすべて、それぞれ丸ごと削除し、交わるリンクがなければ `StatusCode.NotFound` を投げます。
- `ws.clearHyperlinks()` はすべてを削除します（`clear*` は消すものがなければ何もしません）。
- `ws.removeHyperlinkAt(index)` はリンクを 1 つ削除し、`ws.insertHyperlinkAt(index, link)` は指定した位置にリンクを 1 つ挿入します（Python は `remove_hyperlink`、`remove_hyperlink_at`、`insert_hyperlink_at`）。`index` は `listHyperlinks()` が返す順序での位置です。

セルのスタイルと保存されるリンク先は [ハイパーリンクの範囲](#hyperlink-ranges) で説明します。

## 非表示の行と列、アウトライン {#hidden-rows-and-outlines}

`ws.setRowHidden()` / `setColumnHidden()` と `setRowOutline()` / `setColumnOutline()` は両端を含む範囲 `(first, last, ...)` を受け取り、変えるのはレイアウトだけです。アウトラインレベルは Excel が保存できる最大の 7 までの 0〜7 で、それより大きい値は `StatusCode.InvalidArgument` で失敗します。通常の数式は上の `SUM` のように非表示行も読みます。非表示行を除くのは `SUBTOTAL` の 101〜111 です。

`ws.setRowCollapsed()` / `setColumnCollapsed()`（Python は `set_row_collapsed()` / `set_column_collapsed()`）は、アウトライングループを要約する行または列に `collapsed` フラグを設定し、`ws.listRowOverrides()` / `ws.listColumnOverrides()` もこの値を報告します。`<sheetFormatPr outlineLevelRow outlineLevelCol>` は保存のたびに（XLSX も XLSB も）最も深い行・列のレベルから導出されるため、Excel ではアウトラインの記号が表示されます。

## シート保護 {#sheet-protection}

`ws.getSheetProtection()` は `<sheetProtection>` のレコードを返し、シートが保護されていなければ `null` を返します。

- `ws.setSheetProtection(input)` はレコード全体を置き換えます。
- `ws.setSheetProtection(null)` は保護を外します。
- `ws.updateSheetProtection(patch)` は書いたキーだけを変更します。

`allow*` フラグの初期値は Excel の既定値で、ロックされたセルとロックされていないセルの選択は許可、それ以外は不許可です。そのため `ws.setSheetProtection({ allowFormatCells: true })` はシートを保護したうえで、書式設定も許可します。エンジンはフラグを保持するだけで、ロックは強制しません。

## ハイパーリンクの範囲 {#hyperlink-ranges}

ハイパーリンクは `link.range` に指定した両端を含む矩形を対象とします。`range` は `CellRect` か A1 形式の範囲（1 セルなら `'B2'`）で、省略すると `TypeError` です。`ws.setHyperlink({ target, range: 'A1:C1' })`（Python は `ws.set_hyperlink(HyperlinkInput(range='A1:C1', target=...))`）は、まったく同じ範囲のリンクを置き換え、それ以外は末尾に追加するので、範囲が違っていて重なるリンクは共存します。読み出した `Hyperlink` は `range` を持ち、そのまま setter に渡せます。OOXML と XLSB のどちらでも範囲全体を保持します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const links = () => ws.listHyperlinks().map((link) => `${link.target} ${wb.formatReference(link.range)}`)

ws.setHyperlink({ target: 'https://example.com/a', range: 'A1' })
ws.setHyperlink({ target: 'https://example.com/b', range: 'A1' }) // same range: replaced
ws.setHyperlink({ target: 'https://example.com/c', range: 'A1:C1' }) // another range: appended
console.log(links()) // [ 'https://example.com/b A1', 'https://example.com/c A1:C1' ]
console.log(ws.getHyperlink('A1').target) // https://example.com/b
ws.removeHyperlink('A1') // removes both
console.log(ws.listHyperlinks().length) // 0
```

```python run [Python]
from formulon import HyperlinkInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]

    def links():
        return [f"{link.target} {wb.format_reference(link.range)}" for link in ws.list_hyperlinks()]

    ws.set_hyperlink(HyperlinkInput(range="A1", target="https://example.com/a"))
    ws.set_hyperlink(HyperlinkInput(range="A1", target="https://example.com/b"))  # same range: replaced
    ws.set_hyperlink(HyperlinkInput(range="A1:C1", target="https://example.com/c"))  # another range: appended
    print(links())  # ['https://example.com/b A1', 'https://example.com/c A1:C1']
    print(ws.get_hyperlink("A1").target)  # https://example.com/b
    ws.remove_hyperlink("A1")  # removes both
    print(len(ws.list_hyperlinks()))  # 0
```

:::

`setHyperlink` は範囲内のすべてのセルに Excel のハイパーリンクのセルスタイルを適用します。フォントは標準のフォントに下線とテーマの色 10 を付けたものに置き換わり、塗りつぶし、表示形式、罫線、配置、保護は保たれます。空白セルと結合で隠れたセルにも書式が付き、列全体の範囲なら列に書式が付きます。

左上のセルが空なら、`display`、なければ保存したリンク先、それもなければ `location` がテキストとして入ります。値のあるセルはその値を保ちます。`display` を指定せず、左上のセルに別のテキストがある場合は、保存したリンク先がリンクの `display` になり、`location` だけのリンクではその `location` が `display` になります。

`removeHyperlink` と `clearHyperlinks` は、削除したリンクの範囲のすべてのセルを既定の書式（セル書式 0）に戻します。残っている別のリンクが覆うセルも戻り、値はそのままです。

134,217,728 セルを超え、列全体でも行全体でもない範囲では、この 3 つは `StatusCode.SecurityResourceLimit`（Python は `SecurityError`）で失敗し、何も変更しません。2,600,000 セルの `A1:Z100000` には書式が付きます。

`setHyperlink` はリンク先を Excel と同じ形で保存します。

- ユーザー情報を含まない http、https、ftp の URL は、スキームとホストを小文字にし、空のパスを `/` にし、予約されていない文字のパーセントエスケープを戻し、`#fragment` を `location` に移します（`HTTPS://Example.COM#Top` は `https://example.com/` と、`location` の `Top` として保存されます）。
- `mailto:` のリンク先は、スキームだけを小文字にします。
- POSIX のパスは `file:///...`、ドライブのパスは `file:///C:/...`、UNC のパスは `file:////server/...` になり、どれも `#fragment` を `location` に分けます。`%` を含む POSIX のパスは通常のパスのまま残し、`%20` だけを空白に戻します。
- 相対パスは、`wb.getLocation()` のフォルダーが設定されていればそれを基準に解決します。フォルダーを初めて設定したときは、保存済みの相対パスのリンク先もその時点で解決します。
- それ以外のリンク先は書いたとおりに保存し、ファイルを読み込んでもリンク先は変わりません。

保存時には、場所のフォルダーとフォルダーを共有するローカルのリンク先を相対形式で書きます。[保存したファイルのハイパーリンク](/ja/workbook/file-formats#hyperlinks-in-a-saved-file) を参照してください。

重なる複数のリンクから 1 つだけを削除するには、`listHyperlinks()` でその位置を調べて `removeHyperlinkAt` に渡します。

`insertHyperlinkAt(index, link)` は何も置き換えず、`link.range` を必須とし、件数と同じ `index` を渡すと末尾に追加するので、削除したリンクを元の位置にそのまま戻せます。元に戻す操作に使えます。

どちらもリストを編集するだけです。`insertHyperlinkAt` はリンク先を書いたとおりに保存してセルのテキストも書式も書かず、`removeHyperlinkAt` は書式を戻しません。そのため、`removeHyperlink` を元に戻す側でセルの書式を復元します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setHyperlink({ target: 'https://example.com/b', range: 'A1' })
ws.setHyperlink({ target: 'https://example.com/c', range: 'A1:C1' })

const index = ws.listHyperlinks().findIndex((link) => link.target === 'https://example.com/c')
const removed = ws.listHyperlinks()[index]
ws.removeHyperlinkAt(index)
console.log(ws.listHyperlinks().map((link) => link.target)) // [ 'https://example.com/b' ]
ws.insertHyperlinkAt(index, removed)
console.log(ws.listHyperlinks().map((link) => link.target)) // [ 'https://example.com/b', 'https://example.com/c' ]
```

```python run [Python]
from formulon import HyperlinkInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_hyperlink(HyperlinkInput(range="A1", target="https://example.com/b"))
    ws.set_hyperlink(HyperlinkInput(range="A1:C1", target="https://example.com/c"))

    index = [link.target for link in ws.list_hyperlinks()].index("https://example.com/c")
    removed = ws.list_hyperlinks()[index]
    ws.remove_hyperlink_at(index)
    print([link.target for link in ws.list_hyperlinks()])  # ['https://example.com/b']
    ws.insert_hyperlink_at(index, removed)
    print([link.target for link in ws.list_hyperlinks()])  # ['https://example.com/b', 'https://example.com/c']
```

:::
