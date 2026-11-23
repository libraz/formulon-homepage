---
title: 数式の言語
description: ローカライズされた数式を保存用の英語表記へ変換し、ロケール情報と Excel プロファイルを使い分けます。
---

# 数式の言語

表計算アプリでは、画面のラベル、利用者が読む・入力する数式、計算に使うプロファイルを連携させます。Formulon のエンジンは数式の変換と Excel プロファイルを扱います。

<CellFeatureDemo feature="language" />

[formulon-cell](/ja/cell/language-switching) は UI の翻訳も提供し、画面の言語とワークブックの設定を連動させます。

## できること

- ローカライズされた数式を保存用の英語表記へ変換し、戻す: [数式全体を変換する](#数式全体を変換する)
- 関数名を 1 つ変換する: [関数名を変換する](#関数名を変換する)
- 区切り文字と表示規則を調べる: [区切り文字と表示規則を調べる](#区切り文字と表示規則を調べる)
- 計算の挙動を表示とは別に選ぶ: [計算の挙動を選ぶ](#計算の挙動を選ぶ)
- 数式テキストでシート名を正しく引用符で囲む: [シート名の引用符とシート修飾付きの数式テキスト](#sheet-name-quoting-and-formula-text)
- 動作中のシートの言語を切り替え、表示される数式と保存される数式を比べる: [動的な言語切り替えを試す](#動的な言語切り替えを試す)

## 保存される数式と表示される数式

エンジンは英語の関数名、小数点、保存用の区切り文字で数式を保持します。入力時と表示時に変換し、ファイルやアプリの状態には保存用の表記を使います。

<DiagramFlow :steps="[
  { label: '各言語での入力', note: '=SUMME(1;2,5)' },
  { label: 'canonicalizeFormula', note: 'プロファイル: mac-365-de_DE' },
  { label: '保存用の数式', note: '=SUM(1,2.5)' },
  { label: 'localizeFormula', note: '選んだ言語で表示' }
]" label="各言語での入力を保存用の英語形式に変換し、表示するときに選んだ言語へ戻す" caption="ファイルとアプリケーションの状態には保存用の英語形式を保ち、変換は入力と表示の境界でだけ行います。" />

## 数式全体を変換する

両方向の変換にプロファイル ID を指定します。JavaScript では `formulon.localizeFormula(formula, profileId)` と `formulon.canonicalizeFormula(formula, profileId)`、Python ではモジュール関数 `formulon.localize_formula()` と `formulon.canonicalize_formula()` を使います。どちらもワークブックは不要です。これらの呼び出しは文字列を変換し、ワークブックの Excel プロファイルは変更しません。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const profile = 'mac-365-de_DE'
const displayed = formulon.localizeFormula('=SUM(1,2.5)', profile)
console.log(displayed) // =SUMME(1;2,5)

const stored = formulon.canonicalizeFormula(displayed, profile)
ws.setFormula('A1', stored)
console.log(ws.getValue('A1')) // 3.5
```

```python run [Python]
import formulon
from formulon import Workbook

profile = "mac-365-de_DE"
displayed = formulon.localize_formula("=SUM(1,2.5)", profile)
print(displayed)  # =SUMME(1;2,5)

with Workbook.create_default() as wb:
    ws = wb[0]
    stored = formulon.canonicalize_formula(displayed, profile)
    ws.set_formula("A1", stored)
    print(ws["A1"])  # 3.5
```

:::

CLI は保存用の英語表記で数式を受け取ります。数式全体の翻訳コマンドはなく、`--profile` は計算の挙動を選びます。C ABI には `fm_localize_formula` と `fm_canonicalize_formula` があります。[C リファレンス](/ja/api/c)を参照してください。

### 変換の対象

変換の対象は次のとおりです。

- 関数名
- 小数点
- 引数と配列の区切り文字
- 真偽値リテラル
- エラー名
- 組み込みの定義名

組み込みの定義名では、`_xlnm.Print_Area` は de_DE では `Druckbereich`、fr_FR では `Zone_d_impression` になり、`Print_Titles`、`_FilterDatabase`、`Criteria`、`Extract`、`Database` も同様です。`canonicalizeFormula` は、大文字小文字を問わずローカルの綴りを `_xlnm.` の付いた形に戻します。`localizeFormula` が書き換えるのはこの形だけなので、de_DE でも接頭辞なしの `Print_Area` はそのまま残ります。

`Consolidate_Area`、`Sheet_Title`、`Auto_Open`、`Auto_Close`、`Auto_Activate`、`Auto_Deactivate`、`Data_Form`、`Recorder` も変換され、de_DE ではたとえば `Konsolidierungsbereich`、`Aufzeichnung` に、fr_FR では `Data_Form` が `Grille` になります。en_US や ja_JP のようにローカルの綴りがないロケールでは英語の名前のままです。

### 定義名そのものの変換

Excel の名前の管理に表示される定義名そのものは、`formulon.localizeDefinedName(name, profileId)` と `formulon.canonicalizeDefinedName(name, profileId)`（Python はモジュールレベルの `localize_defined_name()` と `canonicalize_defined_name()`）で変換します。

- de_DE では `_xlnm.Print_Area` と `Druckbereich` を相互に変換します。
- en_US は保存されている大文字小文字を保ちます（`_xlnm.print_area` は `print_area`）。
- ほかの名前はそのまま返ります。
- シートの修飾子は結果に含まれません。

### 引用符と変換されないテキスト

引用符内の文字列、外部ワークブックの修飾子、構造化参照の角括弧内はそのまま残ります。

シート名の修飾子は、変換先に合わせて引用符を付け直します。`localizeFormula` はプロファイルの表示の規則で引用符を付けるので、`Z1S1` という名前のシートは、`Z1S1` がセル参照になる de_DE では `'Z1S1'!A1` になります。`canonicalizeFormula` は保存用の英語の規則で引用符を付けます。

### 不正な数式

変換は何も登録しない文字列の書き換えですが、どちらの方向でも先に構文を検査します。解析できない数式は例外になり（Python は `FormulaSyntaxError`）、位置は渡したテキスト（`canonicalizeFormula` ではローカライズ後のテキスト）に対する UTF-16 のオフセットで示されます。[エラーモデル](/ja/compatibility/errors)を参照してください。

### R1C1 形式の参照 {#r1c1}

3 番目の引数に `{ r1c1: true }`（Python は `r1c1=True`）を渡すと、プロファイル側の参照をすべて R1C1 形式で書きます。行と列の文字や括弧はプロファイルのものを使います。

| プロファイルの言語 | 相対参照の表記 |
| --- | --- |
| de_DE | `Z(-1)S(1)` |
| fr_FR | `L(-1)C(1)` |
| es_ES | `F[-1]C[1]` |
| 英語と日本語 | `R[-1]C[1]` |

相対参照は `baseRow` と `baseCol`（Python は `base_row`、`base_col`）のセルからの差で表します。どちらも 0 始まりで、2 つ一緒に指定します。絶対参照には基準のセルは要りません。基準のセルがないと、相対参照は `StatusCode.ParserInvalidReference`（Python は `FormulaSyntaxError`）で失敗します。

同じオプションを付けた `canonicalizeFormula` は、R1C1 形式のテキストを A1 形式に戻します。オプションは 1 つのレコード型 `ReferenceNotationOptions`（C は `fm_reference_notation_spec_t`）で、`wb.parseReference` も同じものを受け取ります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'
const at = { r1c1: true, baseRow: 4, baseCol: 4 } // relative to E5
const shown = formulon.localizeFormula('=SUM(C3,$B$2)', profile, at)
console.log(shown) // =SUMME(Z(-2)S(-2);Z2S2)
console.log(formulon.canonicalizeFormula(shown, profile, at)) // =SUM(C3,$B$2)
console.log(formulon.localizeFormula('=SUM(C3,$B$2)', 'win-365-es_ES', at)) // =SUMA(F[-2]C[-2];F2C2)
console.log(formulon.localizeFormula("=Z1S1!A1", profile)) // ='Z1S1'!A1
```

```python run [Python]
import formulon

profile = "mac-365-de_DE"
at = dict(r1c1=True, base_row=4, base_col=4)  # relative to E5
shown = formulon.localize_formula("=SUM(C3,$B$2)", profile, **at)
print(shown)  # =SUMME(Z(-2)S(-2);Z2S2)
print(formulon.canonicalize_formula(shown, profile, **at))  # =SUM(C3,$B$2)
print(formulon.localize_formula("=SUM(C3,$B$2)", "win-365-es_ES", **at))  # =SUMA(F[-2]C[-2];F2C2)
print(formulon.localize_formula("=Z1S1!A1", profile))  # ='Z1S1'!A1
```

:::

ワークブックのプロファイルの R1C1 の文字で書いた参照で始まる名前は、新しい定義名やテーブル名として `StatusCode.InvalidArgument` で拒否されます。de_DE の `Z1S1x` がその例です。そう名付けられた既存のテーブルへの構造化参照を入力した場合も同じです。

すでにある名前やテーブルはそのまま動き、テーブル名の大文字小文字だけを変える名前の変更もできます。

## 関数名を変換する

関数選択 UI には `formulon.localizeFunctionName(canonicalName, profileId)` と `formulon.canonicalizeFunctionName(localizedName, profileId)` を使います。Python ではモジュール関数 `formulon.localize_function_name()` と `formulon.canonicalize_function_name()` です。未知のプロファイルや関数を指定すると、`FormulonError`（`StatusCode.InvalidArgument`。Python は `InvalidArgumentError`）が投げられます。

関数名はプロファイルの言語によって次のように異なります。

| プロファイルの言語 | 関数名 |
| --- | --- |
| ドイツ語、フランス語、スペイン語（スペイン・メキシコ）、ブラジルのポルトガル語、ロシア語、イタリア語、オランダ語 | その言語の関数名 |
| 日本語 | 名前が変わるのは `DBCS`、`DOLLAR`、`USDOLLAR` だけ |
| 繁体字中国語 | 名前が変わるのは `DBCS` だけ |
| 簡体字中国語、韓国語、タイ語、米国英語 | 英語の関数名のまま |

関数名が同じでも、区切り文字、通貨、文字列の比較方法が同じとは限りません。

`formulon.getFunctionMetadata(name)`（Python は `formulon.get_function_metadata(name)`）は保存用の関数名に対する引数の数や実装状況を返し、未知の名前には `null`（`None`）を返します。結果はロケールに依存せず、翻訳済みの説明や引数ヘルプは含みません。UI に必要な場合はホスト側のカタログから提供します。

## 区切り文字と表示規則を調べる

ブラウザのロケールから推測せず、`formulon.getLocaleFacts(profileId)` を使います。戻り値は情報のオブジェクトそのもので、未知のプロファイルでは `FormulonError` が投げられます。Python のモジュール関数 `formulon.get_locale_facts(profile_id)` も同じ情報を返します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const facts = formulon.getLocaleFacts('mac-365-de_DE')
console.log(facts.decimalSeparator, facts.listSeparator) // , ;
console.log(facts.trueName, facts.falseName) // WAHR FALSCH
```

```python run [Python]
import formulon

facts = formulon.get_locale_facts("mac-365-de_DE")
print(facts.decimal_separator, facts.list_separator)  # , ;
print(facts.true_name, facts.false_name)  # WAHR FALSCH
```

:::

桁区切りと配列の区切り文字、日付の並び順、真偽値名、通貨の位置と既定の小数桁数、翻訳済みエラー名も含まれます。

`measured` は、プロファイルの基本情報を Excel で実測したかどうかを示します。`collationMeasured`（Python は `collation_measured`）は別の項目で、すべての `mac-*` プロファイルでは `true`、すべての `win-*` プロファイルでは `false` です。`win-365-ja_JP` は基本情報の `measured` が `true` でも、照合の `collationMeasured` は `false` です。

エラー名には項目ごとの `measured` があるため、実測済みプロファイルでもすべてのエラー表記が実測済みとは限りません。

## 計算の挙動を選ぶ

新しく作成するワークブックでは `Workbook.createDefault()` / `create_default()` が `win-365-en_US` を使います。別のプロファイルを選び、そのプロファイルの新規作成用テンプレート既定値も適用する場合は `Workbook.createForProfile(profileId)` / `create_for_profile(profile_id)` を使います。[28 種類のプロファイル ID](/ja/compatibility/locale-profiles)があります。

プロファイルは数値・日付文字列の解析、通貨書式、コードページ、文字列の照合と並び順、ピボットテーブルのラベルに影響します。保存数式が同じでも、結果が変わる場合があります。

`wb.getProfileId()` / `wb.setProfileId(profileId)`（Python は `get_profile_id()` / `set_profile_id()`）はプロファイルを読み取り、変更します。ID の型は `ProfileId` です。変更すると数式が再計算待ちになり、次の読み出しで再計算されます。別のプロファイルを指定して数式を翻訳するだけなら、戻り値の文字列だけが変わります。

プロファイルは XLSX・XLSB に保存されません。ファイルと一緒に保存し、読み込み後に適用し直してください。

UI ライブラリの `SpreadsheetProfileId` は `mac-de_DE`・`windows-de_DE` のような名前を使い、エンジンの `ProfileId` は `mac-365-de_DE`・`win-365-de_DE` を使います。それぞれの API に対応する ID を渡してください。

## シート名の引用符とシート修飾付きの数式テキスト {#sheet-name-quoting-and-formula-text}

<DiagramLayers :layers="[
  { title: '入力', nodes: [{ label: 'シート名', note: '参照に現れる名前' }] },
  { title: '規則', nodes: [
      { label: '保存される数式', note: '英語の規則：先頭が数字か .、TRUE / FALSE、A1 や R1C1 の形' },
      { label: 'ADDRESS', note: '有効なプロファイルの規則：その R1C1 の文字と論理値の名前', tone: 'alt' }
    ] },
  { title: '出力', nodes: [{ label: '\'Name\'!A1', note: '規則が求めるときに引用符で囲む' }] }
]" label="シート名は、保存される数式では英語の規則で、ADDRESS の出力では有効なプロファイルの規則で引用符で囲まれます" caption="同じシート名でも、プロファイルによっては ADDRESS の出力でだけ引用符が必要になります。" />

### 引用符の規則

保存される数式は、英語の規則でシート名を引用符で囲みます。引用符が必要な名前は次のとおりです。

- 数字や `.` で始まる名前
- `TRUE` / `FALSE`
- セルアドレスや R1C1 参照の形をした名前
- 英数字・`.`・`_`・非 ASCII 文字（U+3000 を除く）以外を含む名前

`ADDRESS` は表示用のテキストを作るため、有効なプロファイルの規則で判断します。プロファイル固有の R1C1 の文字（de_DE の `Z` と `S`）と論理値名が対象になり、U+3000 で引用符が必要になるのは全角（ダブルバイト）ロケールだけです。

別シートのセルに対する `CELL("address")` は `Sheet2!$A$1` を返し、数式自身のシートへの参照は、修飾の有無にかかわらず `$A$1` を返します。ワークブックに保存場所があると、別シートにはファイル名が前に付きます（[ワークブックの保存場所](#workbook-location)）。

### 3D 参照の範囲

3D 参照の範囲は、最初のシートから最後のシートまでのすべてのシートを指します。Excel が認める形はどれも範囲になります。

| 形式 | 解釈 |
| --- | --- |
| `Data:Mid!A1`、`'Data':Mid!A1`、`'Data:My Sheet'!A1` | 範囲 |
| `Data:'My Sheet'!A1`、`'Data':'My Sheet'!A1`（2 番目のシートだけを別に引用符で囲んだ形） | 範囲ではなく、`Data` という名前とそのシートのセルを範囲演算子でつないだものとして扱われ、`#NAME?` になる |

数式テキストは、どちらかのシートに引用符が必要なら範囲全体を 1 つにまとめて囲み（`'Data:My Sheet'!A1`、R1C1 では `'Data:My Sheet'!R[-4]C[-2]`）、引用符のない名前の後ろの修飾子は引用符を付けたまま残します（`Data:'Mid'!A1`）。シート名を変更した後も同じです。

シートを移動して片方の端がもう片方を追い越すと、その端は範囲の内側で隣のシートに移り、シートが 1 つだけ残れば範囲はそのシートにまとまります。`Data` を `Mid` の後ろへ移すと、`SUM(Data:Mid!A1)` は `SUM(Mid!A1)` になります。

後ろのシートから前のシートへ向けて入力した範囲は、シート見出しの順に並べ直して保存され、値は変わりません。`=SUM(Sheet3:Sheet1!A1)` は `=SUM(Sheet1:Sheet3!A1)` として読み戻されます。セル、定義名、条件付き書式、データの入力規則のどれでも同じです。外部ブックの範囲はリンク先ブックのシート一覧の順に並び、ブックが知らないシートやブックを指す範囲は入力したとおりに保存されます。

`IF` と `CHOOSE` は選んだ 3D 参照の範囲をその範囲のまま返すので、`=SUM(IF(TRUE,Data:Mid!A1))` は `=SUM(Data:Mid!A1)` と同じくシートをまたいでセルを合計します。`IFS` と `SWITCH` では、選んだ範囲は `#VALUE!` になります。

### 入力した数式の表記

API で入力した数式は、セルの数式でも、条件付き書式の数式としきい値、データの入力規則の数式、定義名の数式でも、Excel と同じ表記で保存されます。組み込み関数の名前、A1 参照、`TRUE` / `FALSE`、エラーのリテラルは大文字になり、`=sum(a1)` は `=SUM(A1)` として読み戻されます。

シート修飾、定義名、テーブル名は保存されている表記に、`LET` / `LAMBDA` の引数は定義したときの表記になり、エンジンが知らない関数はワークブックで最初に現れた表記になります。文字列と外部参照の修飾は入力したとおりで、引用符が必要なシート名は引用符付きのままです。

`.xlsx` ファイルから読み込んだセルの数式は、共有数式と配列数式も含めて、Excel がファイルを開くときと同じく、入力時と同じ規則で表記が直され、キャッシュされた値は保たれます。`.xlsb` ファイルの数式は、もともと Excel の表記です。読み込んだ定義名、条件付き書式、データの入力規則、テーブルの列の数式と、読み込んだセルの数式に含まれる未知の関数名は、ファイルに保存されている文字列のままです。

## ワークブックの保存場所 {#workbook-location}

`CELL("filename")` はワークブックの保存場所を読みます。保存場所は `wb.setLocation({ directory, fileName })`（Python は `set_location(WorkbookLocationInput(...))`）で設定し、`wb.getLocation()` で読み戻します。返す値は参照先のシート（参照がなければアクティブなシート）についての `<folder>/[<file>]<sheet>` で、フォルダーがない間は `""` です。

保存場所があると、別シートに対する `CELL("address")` にファイル名が前に付き（`[Book.xlsx]Sheet2!$A$1`）、ブック名かシート名のどちらかに引用符が必要なら `[book]sheet` 全体を囲みます（`'[Book 1.xlsx]Sheet2'!$A$1`）。

保存場所はメタデータで、ファイルシステムには一切触れません。`setLocation` は何も再計算待ちにしないので、これらの値は次の再計算で変わります。Excel で「名前を付けて保存」した後と同じ動きです。`win-*` プロファイルでは `CELL("filename")` は `\` 区切りの Windows の形を返しますが、これは推定値で、Excel では実測していません。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createForProfile('mac-365-en_US')
const ws = wb.sheet(0)
wb.addSheet('Sheet2')
ws.setFormula('A1', 'CELL("filename")')
ws.setFormula('A2', 'CELL("address",Sheet2!A1)')
console.log(ws.getValues('A1:A2')) // [ [ '' ], [ 'Sheet2!$A$1' ] ]
wb.setLocation({ directory: '/Users/me/Documents', fileName: 'Book.xlsx' })
wb.recalc()
console.log(ws.getValue('A1')) // /Users/me/Documents/[Book.xlsx]Sheet1
console.log(ws.getValue('A2')) // [Book.xlsx]Sheet2!$A$1
```

```python run [Python]
from formulon import Workbook, WorkbookLocationInput

with Workbook.create_for_profile("mac-365-en_US") as wb:
    ws = wb[0]
    wb.add_sheet("Sheet2")
    ws.set_formula("A1", 'CELL("filename")')
    ws.set_formula("A2", 'CELL("address",Sheet2!A1)')
    print(ws.get_values("A1:A2"))  # [[''], ['Sheet2!$A$1']]
    wb.set_location(WorkbookLocationInput(file_name="Book.xlsx", directory="/Users/me/Documents"))
    wb.recalc()
    print(ws["A1"])  # /Users/me/Documents/[Book.xlsx]Sheet1
    print(ws["A2"])  # [Book.xlsx]Sheet2!$A$1
```

:::

ファイル名が設定されている間、数式テキストはワークブック自身の定義名への参照を数式バーと同じように書き（`=Book.xlsx!Rate`）、その書き方や `[Book.xlsx]Sheet1!A1` を入力しても外部リンクを作らず、このワークブックを指します。

`SINGLE` / `ANCHORARRAY` を `@` / `#` で表示する数式や、暗黙の `@` を補う数式は、日本語のシート名や文字列リテラルのような非 ASCII テキストを含んでいても正しく書き出されます。スピルの起点ではないセルに対する `ANCHORARRAY` は、解析できない `x#` にならず、呼び出しの表記のまま保たれます。

## 動的な言語切り替えを試す

実際の Cell UI とエンジンを使うデモです。マウント済みのシートで言語を変え、現在のプロファイル、表示数式、保存数式を比べてください。編集内容は同じワークブックに残ります。ホスト側の操作、設定の保存、切り替え失敗時の扱いは[言語切り替えガイド](/ja/cell/language-switching)で説明します。

<LocaleSwitchDemo />

## 次に読むもの

- [ロケールプロファイル](/ja/compatibility/locale-profiles) — 対応するプラットフォームと言語。
- [文字列の比較と並べ替え](/ja/compatibility/text-collation) — 照合と並び順がプロファイルに依存する理由。
- [国際化](/ja/cell/i18n) — UI 辞書とアプリ固有のラベル。
