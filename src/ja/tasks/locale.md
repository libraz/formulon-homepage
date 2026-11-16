---
description: Excel のプロファイルとロケールを扱う手順です。プロファイルの選択、数式と関数名の翻訳、ロケールの規則、ロケールに合わせた表示文字列、テキストの比較を説明します。
---

# プロファイルとロケールを扱う

特定の言語とプラットフォームの Excel と同じようにワークブックを動かしたいときの手順です。たとえばドイツ語で数式を入力する、小数点にカンマを使って数値を表示する、日本語版 Excel と同じ順序でテキストを並べ替える、といった場合です。プロファイルが何を決めるかは [ロケールプロファイル](/ja/compatibility/locale-profiles) に、比較と並べ替えの詳細は [テキスト照合](/ja/compatibility/text-collation) にあります。呼び出しは WASM API の [プロファイルと数式テキスト](/ja/api/wasm#profiles-and-formula-text) と、Python API の [プロファイル、ロケール、テキスト](/ja/api/python#profiles) にあります。

## プロファイルを選ぶ

プロファイル id は `mac-365-de_DE` や `win-365-ja_JP` のように Excel のビルドとロケールを表し、`listProfileIds()` で 28 個すべてを取得できます。`Workbook.createForProfile(id)` はプロファイルを指定してワークブックを作り、`wb.setProfileId(id)` は開いているワークブックのプロファイルを切り替えます。それ以外の方法で作ったワークブックは `win-365-en_US` を使います。プロファイルは実行時の状態でファイルには保存されないので、`Workbook.load` のあとで設定し直してください。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
console.log(formulon.listProfileIds().length) // 28

const wb = formulon.Workbook.createForProfile('mac-365-de_DE')
try {
  console.log(wb.getProfileId()) // mac-365-de_DE

  const back = formulon.Workbook.load(wb.save())
  try {
    console.log(back.getProfileId()) // win-365-en_US
    back.setProfileId('mac-365-de_DE')
    console.log(back.getProfileId()) // mac-365-de_DE
  } finally {
    back.dispose()
  }
} finally {
  wb.dispose()
}
```

```python run [Python]
import formulon
from formulon import Workbook

print(len(formulon.list_profile_ids()))  # 28

with Workbook.create_for_profile("mac-365-de_DE") as wb:
    print(wb.get_profile_id())  # mac-365-de_DE
    wb.save("profile.xlsx")

with Workbook.load("profile.xlsx") as back:
    print(back.get_profile_id())  # win-365-en_US
    back.set_profile_id("mac-365-de_DE")
    print(back.get_profile_id())  # mac-365-de_DE
```

```bash [CLI]
formulon profiles
formulon eval --profile mac-365-de_DE '=TEXT(1234.5,"#.##0,00")'
```

:::

プロファイルは、ロケールによって変わる結果を決めます。表示文字列、数式テキストの小数点と引数の区切り記号、関数名とエラー名、テキストからの日付の認識、照合順序、ピボットの見出しです。`TEXT` の第 2 引数のように数式の中に書く表示形式は、そのプロファイルの表記で読みます。そのため `de_DE` では桁区切りが `.`、小数点が `,` になります。

## 数式と関数名を翻訳する

ワークブックに保存される数式テキストは常に英語の正規形で、`setFormula` が受け取り `getFormula` が返すのもこの形です。`localizeFormula(formula, profileId)` は、そのロケールの利用者が入力し、目にする形に変換します。関数名、引数と配列の区切り記号、小数点、真偽値、エラー名が変わり、文字列は変わりません。シート名には、そのロケールの表示の規則で引用符を付け直します。`r1c1` オプションを付けると、参照をそのロケールの R1C1 形式で書きます（[R1C1 形式の参照](/ja/workbook/language#r1c1)）。`canonicalizeFormula` は逆の変換を行うので、利用者が入力したテキストを変換してから `setFormula` に渡せます。`localizeFunctionName` と `canonicalizeFunctionName` は関数名を 1 つだけ変換します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const profile = 'mac-365-de_DE'

console.log(formulon.localizeFormula('=SUM(A1:A3,1.5)&TRUE', profile)) // =SUMME(A1:A3;1,5)&WAHR
console.log(formulon.localizeFunctionName('VLOOKUP', profile)) // SVERWEIS
console.log(formulon.canonicalizeFunctionName('SVERWEIS', profile)) // VLOOKUP

const wb = formulon.Workbook.createForProfile(profile)
try {
  const ws = wb.sheet(0)
  const typed = '=SUMME(1;2,5)'
  ws.setFormula('A1', formulon.canonicalizeFormula(typed, profile))
  console.log(ws.getFormula('A1'), ws.getValue('A1')) // =SUM(1,2.5) 3.5
  console.log(formulon.localizeFormula(ws.getFormula('A1'), profile)) // =SUMME(1;2,5)
} finally {
  wb.dispose()
}
```

```python run [Python]
import formulon
from formulon import Workbook

profile = "mac-365-de_DE"

print(formulon.localize_formula("=SUM(A1:A3,1.5)&TRUE", profile))  # =SUMME(A1:A3;1,5)&WAHR
print(formulon.localize_function_name("VLOOKUP", profile))  # SVERWEIS
print(formulon.canonicalize_function_name("SVERWEIS", profile))  # VLOOKUP

with Workbook.create_for_profile(profile) as wb:
    ws = wb[0]
    typed = "=SUMME(1;2,5)"
    ws.set_formula("A1", formulon.canonicalize_formula(typed, profile))
    print(ws.get_formula("A1"), ws["A1"])  # =SUM(1,2.5) 3.5
    print(formulon.localize_formula(ws.get_formula("A1"), profile))  # =SUMME(1;2,5)
```

```bash [CLI]
formulon eval --profile mac-365-de_DE --local '=SUMME(1;2,5)'
```

:::

言語を切り替えて、保存された 1 つの数式が各言語でどう表示されるかを確認できます。

<LocaleSwitchDemo />

`setFormula` はローカライズされたテキストを受け付けません。`;` は正規形の区切り記号ではないため、`=SUMME(1;2)` は構文エラーになります。利用者のテキストは先に `canonicalizeFormula` に通してください。そのロケールで解析できない数式は、エラー位置付きの `FormulonError`（Python では `FormulaSyntaxError`）を投げます。

## ロケールの規則を読む

`getLocaleFacts(profileId)` は、そのロケール向けの数式エディターや数値入力を作るのに必要な情報を返します。小数点、桁区切り、引数の区切り記号、配列の区切り記号、`TRUE` と `FALSE` の名前、ローカライズされたエラー名、日付の順序、通貨記号です。`measured` は、その情報が Excel の実測によるものか推定かを示します。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const facts = formulon.getLocaleFacts('mac-365-de_DE')

console.log(facts.decimalSeparator, facts.groupSeparator, facts.listSeparator) // , . ;
console.log(facts.trueName, facts.falseName) // WAHR FALSCH
console.log(facts.errorNames.find((e) => e.canonical === '#VALUE!').localized) // #WERT!
console.log(facts.currencySymbol, facts.measured) // € true
```

```python run [Python]
import formulon

facts = formulon.get_locale_facts("mac-365-de_DE")

print(facts.decimal_separator, facts.group_separator, facts.list_separator)  # , . ;
print(facts.true_name, facts.false_name)  # WAHR FALSCH
print(next(e.localized for e in facts.error_names if e.canonical == "#VALUE!"))  # #WERT!
print(facts.currency_symbol, facts.measured)  # € True
```

:::

## そのロケールの表示で値を見せる

`getDisplayText(cell)` は、ワークブックのプロファイルのもとで Excel が表示するとおりにセルを文字列にします。表示形式の区切り記号、日付の既定の表示形式、エラーのローカライズされた名前は、どれもプロファイルに従います。保存されている値は変わらず、`getValue` は数値や正規形のエラーを返します。`wb.formatValue(value, code)` は、任意の値を同じ規則で表示形式に従って文字列にします。セルの表示形式と `formatValue` に渡すコードは正規形の表記（`#,##0.00`）で書き、出力だけがロケールに従います。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createForProfile('mac-365-de_DE')
try {
  const ws = wb.sheet(0)
  ws.setValue('A1', 1234.5)
  ws.updateCellFormat('A1', { numberFormat: '#,##0.00' })
  ws.setFormula('A2', '=1+"x"')
  ws.setValue('A3', new Date(2026, 10, 7))

  console.log(ws.getDisplayText('A1').text) // 1.234,50
  console.log(ws.getDisplayText('A2').text, String(ws.getValue('A2'))) // #WERT! #VALUE!
  console.log(ws.getDisplayText('A3').text) // 07.11.26
  console.log(wb.formatValue(0.25, '0.0%').text) // 25,0%

  wb.setProfileId('win-365-en_US')
  console.log(ws.getDisplayText('A1').text) // 1,234.50
} finally {
  wb.dispose()
}
```

```python run [Python]
from datetime import date

from formulon import Workbook

with Workbook.create_for_profile("mac-365-de_DE") as wb:
    ws = wb[0]
    ws["A1"] = 1234.5
    ws.update_cell_format("A1", number_format="#,##0.00")
    ws.set_formula("A2", '=1+"x"')
    ws["A3"] = date(2026, 11, 7)

    print(ws.get_display_text("A1").text)  # 1.234,50
    print(ws.get_display_text("A2").text, ws["A2"])  # #WERT! #VALUE!
    print(ws.get_display_text("A3").text)  # 07.11.26
    print(wb.format_value(0.25, "0.0%").text)  # 25,0%

    wb.set_profile_id("win-365-en_US")
    print(ws.get_display_text("A1").text)  # 1,234.50
```

:::

## ロケールの規則でテキストを比較・並べ替えする

テキストの比較、並べ替え、`UNIQUE`、検索、フィルターはプロファイルの照合順序に従います。照合順序はロケールごとに、また Mac 版と Windows 版の間でも異なります。`compareText(a, b, strength, profileId)` は `-1`、`0`、`1` のいずれかを返すので、数式の外で同じ順序が必要なホストで使えます。`getCollationClasses(values, strength, profileId)` は、`UNIQUE` や `SORT` と同じ方法で値をグループに分けます。強度（`CollationStrength`）は関数が使う比較の深さです。`=` と `COUNTIF` などの条件付き関数は `Compare`、`SORT`、`UNIQUE`、`XLOOKUP` は `Dynamic`、完全一致の `MATCH` と `VLOOKUP` は `ClassicExact` を使います。

::: code-group

```js run [JavaScript]
import createFormulon, { CollationStrength } from '@libraz/formulon'

const formulon = await createFormulon()
console.log(formulon.compareText('ア', 'あ', CollationStrength.Dynamic, 'mac-365-ja_JP')) // 0
console.log(formulon.compareText('ア', 'あ', CollationStrength.Dynamic, 'win-365-ja_JP')) // -1

function distinctCount(profile) {
  const wb = formulon.Workbook.createForProfile(profile)
  try {
    const ws = wb.sheet(0)
    ws.setValues('A1', [['あ'], ['ア'], ['ｱ'], ['A']])
    ws.setFormula('B1', '=ROWS(UNIQUE(A1:A4))')
    const values = ws.getTypedValues('A1:A4').map((row) => row[0])
    const classes = formulon.getCollationClasses(values, CollationStrength.Dynamic, profile)
    return `${ws.getValue('B1')} ${classes.classCount}`
  } finally {
    wb.dispose()
  }
}
console.log(distinctCount('mac-365-ja_JP')) // 2 2
console.log(distinctCount('win-365-ja_JP')) // 3 3
```

```python run [Python]
import formulon
from formulon import CollationStrength, Workbook

print(formulon.compare_text("ア", "あ", CollationStrength.DYNAMIC, "mac-365-ja_JP"))  # 0
print(formulon.compare_text("ア", "あ", CollationStrength.DYNAMIC, "win-365-ja_JP"))  # -1



def distinct_count(profile):
    with Workbook.create_for_profile(profile) as wb:
        ws = wb[0]
        ws.set_values("A1", [["あ"], ["ア"], ["ｱ"], ["A"]])
        ws.set_formula("B1", "=ROWS(UNIQUE(A1:A4))")
        values = [row[0] for row in ws.get_typed_values("A1:A4")]
        classes = formulon.get_collation_classes(values, CollationStrength.DYNAMIC, profile)
        return ws["B1"], classes.class_count


print(distinct_count("mac-365-ja_JP"))  # (2.0, 2)
print(distinct_count("win-365-ja_JP"))  # (3.0, 3)
```

:::

これらの呼び出しを `Intl.Collator` や Unicode 正規化で置き換えないでください。どちらも特定の Excel プロファイルの結果は再現しません。
