---
title: テキスト照合
description: 測定済みの Mac 規則、Windows の単語順規則、関数ごとの強度で、文字列の比較、並べ替え、グループ化、検索を確認します。
---

# テキスト照合

スプレッドシートの文字列比較は、互換性を左右する仕様です。同じ 2 つの文字列でも、比較演算子では等しく、完全一致検索では別物で、`UNIQUE()` では 1 行にまとまることがあります。まずプロファイルを選び、そのうえで再現したい Excel の操作に合う強度を選んでください。

::: info 用語: 照合と強度
照合（collation）は、どの文字列を等しいとみなし、どの順序で並べるかを決める規則です。強度（strength）は、同じプロファイルの中で関数がどの段階までその規則を見るかを表します。
:::

## まず作業を決める

| ワークブックが行うこと | 照合強度 | 関数と対象 |
| --- | --- | --- |
| 値を比較する、またはテキスト条件を適用する | `compare` | `=`, `<>`, `<`, `>`, `<=`, `>=`、条件関数、`SWITCH`、近似一致の `MATCH` / `VLOOKUP`、`SEARCH` / `SEARCHB`、条件付き書式のテキストルール、AutoFilter とピボットテーブルのラベルフィルター |
| 並べ替え、グループ化、重複排除、現代的な検索を行う | `dynamic` | `SORT`、`UNIQUE`、`GROUPBY`、`XLOOKUP`、`XMATCH`、ピボットのグループ化 |
| 従来型の完全一致検索を再現する | `classic exact` | 完全一致の `MATCH`、`VLOOKUP`、`HLOOKUP` |

Mac プロファイルの `compare` は測定済みの展開と、比較専用の第 3 段階を含みます。`dynamic` は比較専用の第 3 段階を無視するため、動的配列の操作では幅の異なる文字を Excel と同じようにグループ化できます。Mac の `classic exact` は展開と半角濁点かなの合成を抑えます。そのため「Excel の文字列等価性」だけでは、統合テストの条件として不十分です。

## Mac と Windows は異なるモデルを使います {#mac-and-windows-profiles-use-different-models}

### Mac プロファイル {#mac-profiles}

すべての `mac-*` プロファイルは、Mac Excel の測定表から生成した順序保存キーを使います。キーには主、第 2、動的、比較専用の第 3 段階の重みと、単語ソート記号や末尾の無視可能な記号に関する測定規則が含まれます。各ロケールに専用の表と数式 Oracle があり、単一の Unicode 照合器をそのまま使っているわけではありません。

### Windows プロファイル {#windows-profiles}

- Windows プロファイルは、同じロケール表から、Windows Excel 365 ja-JP で実測したホスト規則（Windows の単語順）でキーを作ります。
- ハイフンとアポストロフィは、ほかの差がすべて同じ場合にだけ順序に影響します。`æ` は `ae` と等しく、半角かなは全角かなより前、カタカナはひらがなより前に並びます。タイ語の前置母音は位置を保ち、子音より前に並びます。
- 幅の違いは比較強度でだけ区別され、かなの種類は動的強度でも区別されます。漢字の順序はロケールごとの規則に従います。
- 照合順序は、`win-365-ja_JP` を含むすべての Windows プロファイルで未実測と報告されます。`win-365-ja_JP` でも、区切り文字などのロケール情報は実測済みです。`formulon.getLocaleFacts(profileId).collationMeasured`（Python では `formulon.get_locale_facts(profile_id).collation_measured`）は Mac で true、Windows で false となり、この区別を表します。

### Mac と Windows で結果が変わる例

同じ数式でも、2 つの日本語プロファイルでは結果が変わることがあります。次の表は各行を `mac-365-ja_JP` と `win-365-ja_JP` で評価したもので、Windows 列は Windows Excel 365 ja-JP のゴールデンと一致します。テストでは実行したマシンに依存せず、プロファイルを固定してください。

| 数式 | `mac-365-ja_JP` | `win-365-ja_JP` | Windows 側の規則 |
| --- | --- | --- | --- |
| `="Ａ"="A"` | `TRUE` | `FALSE` | 比較で全角と半角を区別します。 |
| `="ｱ"="ア"` | `TRUE` | `FALSE` | かなにも同じ幅の規則が適用されます。 |
| `="ア"="あ"` | `TRUE` | `FALSE` | 比較でカタカナとひらがなを区別します。 |
| `="æ"="ae"` | `FALSE` | `TRUE` | 合字は構成する文字に展開されます。 |
| `="ß"="ss"` | `TRUE` | `TRUE` | どちらのプロファイルも、比較では `ß` を `ss` として扱います。 |
| `=SORT({"coop";"co-op"})` | `co-op`、`coop` | `coop`、`co-op` | ハイフンは、ほかの差がすべて同じ場合にだけ順序に影響します。 |
| `=SORT({"あ";"ア"})` | `あ`、`ア` | `ア`、`あ` | カタカナがひらがなより前に並びます。Mac では 2 つが等しいため、入力順のままです。 |
| `=SORT({"กา";"เก"})` | `กา`、`เก` | `เก`、`กา` | タイ語の前置母音は子音より前に並びます。 |
| `=SORT({"家";"가"})` | `家`、`가` | `가`、`家` | ハングルが漢字より前に並びます。 |
| `=ROWS(UNIQUE({"ア";"あ"}))` | `1` | `2` | 動的強度でも、かなの種類は区別されます。 |
| `=XMATCH("Ａ",{"A"})` | `1` | `1` | 動的強度では、どちらのプロファイルも幅を無視します。 |
| `=MATCH("Ａ",{"A"},0)` | `1` | `#N/A` | 完全一致の検索では幅を区別します。 |
| `=MATCH("あ",{"ア"},0)` | `1` | `#N/A` | 完全一致の検索ではかなの種類を区別します。 |
| `ＡＢＣ` と `ABC` に対する `=COUNTIF(A1:A2,"ＡＢＣ")` | `2` | `1` | 条件の比較では全角の英字を区別します。 |
| `１２３` と `123` に対する `=COUNTIF(A1:A2,"１２３")` | `2` | `2` | 条件では先に全角数字を畳むため、両方のセルが一致します。 |

<SheetFigure figure="countif-width" />

ほかの `win-*` プロファイルも、それぞれのロケール表に同じホスト規則を適用します。幅、かな、ハイフン、合字の行はそのまま当てはまり、漢字の順序はロケールごとに決まります。`MATCH`、`CODE`、`LENB` での Mac と Windows の違いは、[ロケールと OS による文字列の違い](/ja/compatibility/edge-cases/text#text-by-host) のデモで試せます。

`MATCH`、`CODE`、`LENB` の数式を、2 つの日本語プロファイルでブラウザー上で実行して結果を比べられます。

<CompatCasesDemo group="text" />

## 測定された区別

次の例は照合 fixture と単体テストから取り出したものです。示したプロファイルと強度に対する結果であり、すべてのロケールに適用する等価関係ではありません。

### 文字幅とかな

- 測定済み Mac の `ja_JP`、`en_US`、`ko_KR`、`th_TH` では、動的操作で `ｶﾞ` と `ガ`、`Ａ` と `A`、`ア` と `あ` が同じグループになります。Mac の `zh_CN` と `zh_TW` では動的操作でも `ア` と `あ` を区別しますが、動的強度では `Ａ` と `A`、`ｶﾞ` と `ガ` を同じグループにします。
- `zh_CN` と `zh_TW` の比較強度では `A` と `Ａ`、`ｶﾞ` と `ガ` を区別します。動的強度では幅の違いを折りたたみます。
- Windows プロファイルでは、`ｶﾞ` / `ガ`、`ｱ` / `ア`、`Ａ` / `A` を比較強度では区別し、動的強度ではそれぞれ同じグループにまとめ、完全一致では区別します。`ア` と `あ` は動的強度でも区別され、カタカナが先に並びます。

### アクセントと展開

- 測定済み Mac の英語表では、比較で `straße` と `strasse` が等しくなり、`straße` は `strasze` より先になります。完全一致検索では `ß` と `ss` を区別します。
- Mac と Windows のプロファイルは、比較の前に基本文字と後続の結合文字（U+0300〜U+036F）を合成します。そのため `"a"&UNICHAR(769)` は比較、並べ替え、動的な検索で `á` と等しくなります。完全一致検索では区別されます。
- フランス語で測定された順序は `cote < coté < côte < côté` です。
- ドイツ語では `ä < ae` と `äz > aea` がテストされています。
- スペイン語のテストでは `ñ` が `nz` より後になり、英語表では `ñ` が `nz` より前になります。

### かな記号、タイ語、ハングル

- Mac 日本語では `かー` と `かあ` が比較で等しく、`かゝ` と `かか` も等しくなります。一方 `がゝ` は `がか` より後です。末尾の長音記号が隣の文字と常に交換可能になるわけではありません。
- 測定されたタイ語の順序はプロファイルごとに異なります。`mac-365-ja_JP` では `กา` が `เก` より前になり、`mac-365-zh_CN` と Windows プロファイルでは `เก` が `กา` より前になります。これはラテン文字のアルファベット順ではなく、前置母音の規則です。
- Mac の `ja_JP`、`en_US`、`ko_KR`、`th_TH` では、比較でハングルを分解します。`각` は `가` と U+11A8 の組と等しく、`간` は `가나` より後です。`zh_CN` の表では `각` と分解列を区別します。`ko_KR` には独自の KS X 1001 読み順もあります。

### 漢字と句読点の順序

漢字の順序はプロファイルデータです。測定済み Mac の表は次の順序を使います。

- `ja_JP` は JIS X 0208 のコードページ順。
- `zh_CN` は GB2312 のコードページ順（ピンインを基礎とする中国語表）。
- `ko_KR` は KS X 1001 の読み順。
- `zh_TW` は画数グループとグループ内のコードポイント順。
- それ以外のロケールは基礎となる測定表。

中国語の単語ソートでは、ソーステストが `ab < a'b < a-b` を確認しており、`a'` と `a` は等しくありません。

これらの規則を `Intl.Collator` の既定値や単一の Unicode 正規化で置き換えないでください。独自検索には役立つ場合がありますが、名前付き Excel プロファイルや Formulon が関数ごとに使う強度は再現できません。

## 数式の外で文字列を比較する

- ホストの UI でエンジンと同じ比較が必要な場合は、`formulon.compareText(a, b, strength, profileId)`（Python では `formulon.compare_text(a, b, strength, profile_id)`）を使います。戻り値は `-1`、`0`、`1` のいずれかです。
- `formulon.getCollationClasses(values, strength, profileId)`（Python では `formulon.get_collation_classes(...)`）はタグ付きの値（空白と 0 を区別するため、ネイティブな読み取りではなく `ws.getTypedValues(...)` で取得したもの）を分類し、`{ classIds, classCount }` を返します。
- クラス ID は `SORT` の昇順で 0 から始まります。順序は数値、文字列、真偽値、コード順のエラー、空白です。数値とその文字列表現は別のクラスになります。
- ID は 1 回の呼び出しの中でだけ有効なので、呼び出しをまたぐ場合は ID ではなくタグ付きの値を保持してください。

::: code-group

```js run [JavaScript]
import createFormulon, { CollationStrength } from '@libraz/formulon'

const formulon = await createFormulon()
console.log(formulon.compareText('straße', 'strasse', CollationStrength.Compare, 'mac-365-en_US')) // 0

using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [['b'], ['B'], [1], ['1'], [null]])
const values = ws.getTypedValues('A1:A5').flat()
const { classIds, classCount } = formulon.getCollationClasses(values, CollationStrength.Compare, 'mac-365-en_US')
console.log(Array.from(classIds), classCount) // [ 2, 2, 0, 1, 3 ] 4
```

```python run [Python]
import formulon
from formulon import CollationStrength, Workbook

print(formulon.compare_text("straße", "strasse", CollationStrength.COMPARE, "mac-365-en_US"))  # 0

with Workbook.create_default() as wb:
    ws = wb[0]
    ws.set_values("A1", [["b"], ["B"], [1], ["1"], [None]])
    values = [value for row in ws.get_typed_values("A1:A5") for value in row]
    classes = formulon.get_collation_classes(values, CollationStrength.COMPARE, "mac-365-en_US")
    print(list(classes.class_ids), classes.class_count)  # [2, 2, 0, 1, 3] 4
```

:::

Python の `get_collation_classes(values, strength, profile_id)` は `class_ids` と `class_count` を持つ `CollationClasses` レコードを返します。どちらのバインディングも、ホスト側の失敗では `FormulonError` を送出します。C の対応する関数は `fm_compare_text` と `fm_get_collation_classes` です。CLI には独立した比較コマンドはありません。

## 3 つのバインディングで同じ式を比較する

次の例は同じワークブック API を使い、実測済みの `mac-365-ja_JP` 照合と Windows の単語順による `win-365-ja_JP` 照合を比較します。`SORT` を動的強度で実行し、スピルした 2 セルを表示します。出力は現在の WASM と Native の成果物、および Python パッケージで確認しています。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  for (const profile of ['mac-365-ja_JP', 'win-365-ja_JP']) {
    wb.setProfileId(profile)
    ws.setFormula('A1', '=SORT({"coop";"co-op"})')
    wb.recalc()
    console.log(profile, [0, 1].map((row) => ws.getDisplayText(row, 0).text))
  }
} finally {
  wb.dispose()
}
// mac-365-ja_JP [ 'co-op', 'coop' ]
// win-365-ja_JP [ 'coop', 'co-op' ]
```

```js run [Native Node]
import createFormulon from '@libraz/formulon-native'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  for (const profile of ['mac-365-ja_JP', 'win-365-ja_JP']) {
    wb.setProfileId(profile)
    ws.setFormula('A1', '=SORT({"coop";"co-op"})')
    wb.recalc()
    console.log(profile, [0, 1].map((row) => ws.getDisplayText(row, 0).text))
  }
} finally {
  wb.dispose()
}
// mac-365-ja_JP [ 'co-op', 'coop' ]
// win-365-ja_JP [ 'coop', 'co-op' ]
```

```python run [Python]
from formulon import Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    for profile in ("mac-365-ja_JP", "win-365-ja_JP"):
        wb.set_profile_id(profile)
        ws.set_formula("A1", '=SORT({"coop";"co-op"})')
        wb.recalc()
        print(profile, [ws.get_display_text(row, 0).text for row in (0, 1)])
# mac-365-ja_JP ['co-op', 'coop']
# win-365-ja_JP ['coop', 'co-op']
```

:::

3 つとも次の内容に相当する出力になります。

```text
mac-365-ja_JP [ 'co-op', 'coop' ]
win-365-ja_JP [ 'coop', 'co-op' ]
```

これは動的配列操作の比較です。`="co-op"="coop"`、完全一致の `MATCH`、`UNIQUE` が同じ強度だという意味ではありません。ワークブックで使う関数ごとにテストしてください。

## プロファイルと強度を組み合わせてテストする

回帰テスト用のデータには、プロファイル ID、関数、入力文字列、期待結果を記録してください。小さな組み合わせでも、次を含めておくと役立ちます。

- `ß` / `ss`、`Ａ` / `A`、`ｶﾞ` / `ガ`、`ア` / `あ` を使う `SORT` と `UNIQUE`
- 同じ組を使う比較演算と完全一致 `MATCH`
- 動的検索の組を使う `XLOOKUP` または `XMATCH`
- 日本語、中国語簡体字、中国語繁体字、韓国語のラベルを並べ替える場合は、ロケール固有の漢字の組
- そのデータがタイ語またはハングルのラベルなら、タイ語またはハングルの組

結果が変わったら、最初にプロファイル ID と関数の強度を確認してください。そのうえで、同じプロファイルで取得した検証データと比較します。照合の実装とテストは、Formulon ソースツリーの `src/eval/collation.h`、`src/eval/collation.cpp`、`tests/unit/eval/collation_test.cpp`、`tests/unit/eval/sort_eval_test.cpp` にあります。

## 次に読むもの

- [ロケールプロファイル](/ja/compatibility/locale-profiles) ─ 区切り文字、コードページ、通貨、測定状況
- [ワークブックの言語](/ja/workbook/language) ─ 数式テキストのローカライズ
- [セルの言語切り替え](/ja/cell/language-switching) ─ エディター言語の変更
- [Oracle テスト](/ja/compatibility/oracle-testing) ─ 測定表と数式ゴールデンの検証方法
