---
description: Formulon が Excel の数式を評価する仕組みです。関数カタログ、参照と配列、エラー値、表示形式、ロケールに依存する挙動を扱います。
---

# 数式エンジン

評価器は、スカラー値、範囲、配列、エラー、参照、ロケール依存の挙動を Excel と一致させることを目指しています。Formulon は認識対象の関数名を起動時に登録し、各バインディングは登録済みの関数を評価できます。

<CellFeatureDemo feature="formulas" />

たとえば、`A1` に数値 `10`、`B1` に数式 `=A1*2` が入っている場合、`B1` の評価結果は数値 `20` です。数式の文字列、結果の種類、計算結果のキャッシュ値はそれぞれ別のものです。数式の結果は数値・文字列・真偽値・エラー・配列などになります。エンジンは値をホストへ返し、[formulon-cell](/ja/cell/) のような UI がグリッド上での表示を担当します。

## できること

- スカラー値、範囲、配列、エラー、参照に対して数式を評価する: [参照と配列](#参照と配列)
- 認識対象の関数を名前や目的から探す: [認識対象の関数](#function-catalog)
- エラーをホストの例外ではなく値として受け取る: [エラーの扱い](#エラーの扱い)
- 何も変更する前に数式パーサーが拒否する入力を知る: [入力時の拒否](#入力時の拒否)
- セルをゼロ始まりの `(row, col)` か A1 形式で指定する: [座標](#座標)
- 数値、真偽値、エラーの表記を決めるロケールプロファイルを選ぶ: [ロケール依存挙動](#ロケール依存挙動)

## 評価の流れ

::: info 用語: tree-walker
評価器は、解析済みの数式の構文木（AST）をバイトコードに変換せず、そのまま辿って評価します。すべてのビルドがこの 1 つの評価器を使い、結果がずれうる別の高速経路はありません。
:::

::: info 用語: value kind（値の種類）
型付きのセル値・数式結果に付く弁別子です。`Blank` / `Number` / `Bool` / `Text` / `Error` / `Array` / `Ref` / `Lambda` / `Picture` の 9 種類があります。各バインディングは enum として公開します（例: WASM `ValueKind.Number`、Python `ValueKind.NUMBER`）。

通常の読み出しはネイティブ値（`null`、数値、真偽値、文字列、`ExcelError`、2 次元配列）を返します。空白と空文字列の区別や、参照・ラムダ・画像の読み出しが必要なコードには、型付きの `getTypedValue` / `get_typed_value` を使います。
:::

<DiagramFlow :steps="[
  { label: '数式テキスト', note: '=SUM(A1:A10)' },
  { label: '字句・構文解析', note: '構文木 (AST) を作る' },
  { label: '参照解決', note: '名前・テーブル・範囲' },
  { label: '評価器', note: 'AST を直接たどる' },
  { label: 'Value', note: '8 種類の値の種別のいずれか' }
]" label="数式テキストを AST に解析し、参照を解決して、tree-walker の評価器が Value を返す" caption="どのビルドでも評価器は 1 つだけなので、結果がずれる別の高速経路はありません。" />

## 認識対象の関数 {#function-catalog}

Formulon は、数学、統計、論理、テキスト、日付 / 時刻、検索、財務、エンジニアリング、情報、データベース、Web、キューブ、`LET` / `LAMBDA` / 動的配列系など、合計 {{ FUNCTION_COUNT }} 件の Excel 関数名を認識します。これは認識カタログであり、Microsoft 365 の外部サービスに依存する関数まですべてローカル実装済みという意味ではありません。

**{{ FUNCTION_IMPLEMENTED }} 件の実装（環境依存の関数 {{ FUNCTION_ENV_BOUND }} 件（`CELL`、`INFO`）を含む）と、{{ FUNCTION_STUBS }} 件の未提供スタブで、認識対象は合計 {{ FUNCTION_COUNT }} 件**です。カテゴリ別、状態別の内訳は [数式カバレッジ](/ja/compatibility/formula-coverage) を参照してください。

関数名ややりたい操作で検索できます。件数は実行中のエンジンから取得しています。

<FunctionLookupDemo />

## 参照と配列

範囲形の定義名は配列として評価され、スピルによる仮想セルも列挙されます。1900 / 1904 日付システムは評価器まで伝わり、行全体 / 列全体や 3-D 範囲はワークブックモデルに基づいて解決されます。配列の要素数の拡張（ブロードキャスト）は関数ごとの Excel 規則に従います。数式をセルに書き込まずに評価する方法は [シート・セル・構造 — アドホック数式評価](/ja/workbook/operations#ad-hoc-formula-evaluation) を参照してください。

### 参照値を範囲の端点に使う

参照値を返す定義名や `INDEX`、`OFFSET`、`XLOOKUP`、`IFS`、`SWITCH` などの関数は、範囲の端点に使えます（`A1:MyName`、`A1:INDEX(...)`、`XLOOKUP(...):B3`）。`ROW` / `COLUMN` も、このような動的な範囲を受け取ります。

`LET`、ラムダの呼び出し、`@` も端点に使え、それぞれが返す参照として読みます（`A9:LET(a,A2:A4,a)`）。このような範囲だけでできた数式は、範囲のセルにスピルします。

参照ではない端点は、次のように動作します。

| 端点 | 結果 |
| --- | --- |
| `A9:IFERROR(A2:A4,0)` や `SORT(A2:A4):A9` のように参照ではなく値を返す呼び出し | 入力時に `StatusCode.ParserInvalidReference`（1004）で拒否されます。ファイルに保存されている場合はそのまま保持され、`#VALUE!` に評価されます |
| 定数・通常の式・文字列を返す名前の定義 | `#VALUE!` |
| 未定義の名前 | `#NAME?` |
| 別シートの端点 | `#VALUE!` |

同じブックの名前や関数は `[0]!Name`、`[0]!Fn(args)` の形式で指定できます。`A1:[0]!Rng` のような範囲や、`[0]!Rng A1:A5` のような交差にも使えます。

### 外部ワークブック参照とキャッシュ値

数式バーでは、ブック名やパスを使って外部ワークブックを指定できます。次の形式に対応します。

- `=[Book.xlsx]Sheet1!A1`
- `='/Users/x/[Book.xlsx]Sheet1'!A1`
- `=SUM([Book.xlsx]Sheet1:Sheet2!A1)`
- `=Book.xlsx!Name`

同じ形式はセル、定義名、条件付き書式の数式、入力規則の数式でも使えます。

外部リンク表にないブックを参照する数式を入力するとリンクレコードが追加され、以後は大文字・小文字を区別せず同じレコードを再利用します。保存時はリンクのインデックス形式に変換しますが、数式取得 API ではブック名やパスの表記を返します。

`[1]Sheet1!A1`、`[2]!Name`、`'[1]My Sheet'!A1` のようにファイルから読み込んだインデックス形式も同じ外部リンクキャッシュを解決します。数式取得 API は保存用インデックスではなく対応するブック名やパスを返します。

外部参照に対する集計は次のとおりです。

| 関数 | 結果 |
| --- | --- |
| 外部のセル、範囲、列全体に対する `COUNTBLANK` | 外部リンクのキャッシュに値がないセルをすべて数えます。`S!A1` だけがキャッシュされているとき、`=COUNTBLANK([1]S!A1:A5)` は `4` です |
| 外部参照に対する `COUNTIF` などの `*IF` 関数 | `#VALUE!` |

ブック単位で保存された `[1]!#REF!` は、リンク先のファイル名から拡張子を除き 31 文字までに切った名前のシートに対する参照エラーとして読み込まれます。Excel 自身が保存する形と同じです。`ShortBook1.xlsx` へのリンクでは、保存された `=COUNTA([1]!#REF!)` は `1` になり、`=COUNTA([ShortBook1.xlsx]ShortBook1!#REF!)` として読み戻されます。リンク先が `/data/ShortBook1.xlsx` のような絶対パスでも値は同じで、数式の文字列には `=COUNTA('/data/[ShortBook1.xlsx]ShortBook1'!#REF!)` のようにパスが付きます。

`=Book.xlsx!Sales[#Data]` のような、別のブックのテーブルへの構造化参照も受け付け、書いたとおりに保持しますが、評価結果は `#REF!` です。外部リンクのキャッシュはシートのセルと定義名を持ちますがテーブルは持たないためで、参照元のブックを閉じた Excel と同じ結果です。

`.xlsb` では、`#All`、`#Headers`、`#Data`、`#Headers` と `#Data` の組み合わせ、`#This Row` を、列の指定なし、1 列、列範囲のいずれと組み合わせても Excel と同じトークンで読み書きします。`#Totals` を含む形と、1 列以外を指す `#This Row` の参照は、キャッシュされた値で保存します。

ファイルには省略しない形で保存するため、`[@v]` は `[[#This Row],[v]]` と書き出されます。数式取得 API はブック名を付けたまま `Sales[@v]` の形で返し、Excel の数式バーと同じ表示になります。

外部参照は外部リンクパーツに保存されたセルと定義名のキャッシュ値を読み取ります。Formulon は参照元ワークブックを開いたり、ネットワークから取得したり、外部データを更新したりしません。XLSX と XLSB は保存・再読み込み時にリンク表と数式を保持しますが、評価結果はキャッシュ値だけから得られます。

別のブックの削除されたセルへの参照 `[Book.xlsx]Sheet1!#REF!` は、同じブック内の `Sheet1!#REF!` と同じ `#REF!` の値です。`COUNTA` はこれを数え、`SUM` は `#REF!` を返し、`ISREF` は同じブック内の形と同じ結果を返します。ブックの指定はエラーに残り、数式バーではパス、保存時はリンクの番号として表されます。入力すると、そのブックのセル参照を入力した場合と同じく、ブックがリンクとして追加されます。

### 関数値とトリミング参照

`SUM` のような登録済み組み込み関数を単独で書くと関数値になります。`TYPE(SUM)` は `128`、`LET(f,ABS,f(-2))` は `2` になります。字句スコープの `LET` バインディングや定義名で組み込み関数名を隠すこともできます。関数値は `CHOOSE`、`IF`、`REDUCE` などを経由してから呼び出すこともできます。

参照に束縛された `LET` や `LAMBDA` の名前、定義名は、1 セルの参照も含めてその参照そのものとして扱われます。

| 式 | 結果 |
| --- | --- |
| `LET(r,A1,ISREF(r))` | `TRUE` |
| `LET(r,A1,MATCH(1,r,0))` | `A1` を検索範囲として検索します |
| 文字列が入ったセルを `TextCell` と名付けたときの `MAX(TextCell)` | `0` |
| 同じ名前での `MIN(TextCell,3)` | `3` |
| `"text"` に束縛した名前に対する `MAX` | `#VALUE!` |
| 参照に束縛された `LET` の名前や `LAMBDA` の引数を呼び出す `LET(f,A1,f(2))` | `#REF!` |

集計関数の引数では、セルや範囲に束縛された定義名はその参照として読まれ、参照を直接書いた場合と同じく、その先の文字列や論理値のセルは無視されます。定数値に束縛された定義名は引き続き直接の引数として扱われます。

`A1:.A10`、`A1.:A10`、`A1.:.A10` の参照形式は、それぞれ範囲の末尾、先頭、両端にある空白の行・列を取り除きます。`TRIMRANGE(...)` も同じ参照として動作します。これらは参照のまま編集に追随します。

数式バーの表記は Excel の保存形式へ変換され、読み取り時に戻されます。XLSX / XLSB の保存・再読み込みでも同じです。

| 数式バーの形式 | Excel の保存形式 |
| --- | --- |
| 関数値 | `_xleta.` |
| トリミング演算子 | `_xlfn._TRO_TRAILING`、`_xlfn._TRO_LEADING`、`_xlfn._TRO_ALL` |

### 配列数式と LAMBDA のテキスト

従来の配列数式（CSE）は、1 つの数式で矩形を埋めます。`ws.setArrayFormula({ range, formula })`（Python は `set_array_formula(ArrayFormula(range=..., formula=...))`。`range` は `CellRect` かそのシート上の A1 形式の範囲）で保存すると、次の計算で結果がブロックに配られます。

`ws.getArrayFormula(cell)`（Python は `get_array_formula`）は、ブロックのどのセルでも同じレコードを返し、ブロックの外では `null`（Python は `None`）を返します。動的配列のスピルは配列数式ではないので、`ws.getSpill()` で読みます。

次の場合、矩形は拒否されます。

- 別の配列と一部だけ重なる場合
- 結合範囲、データテーブル、ピボットテーブルをまたぐ場合
- 複数セルで、テーブルをまたぐ場合

左上のセルへ書き込むとブロック全体が置き換わり、ブロックを消すにはこの方法を使います。ブロックのほかのセルへの書き込みは拒否されます。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1, 2], [3, 4]])
ws.setArrayFormula({ range: 'D1:E2', formula: '=A1:B2*2' })
console.log(JSON.stringify(ws.getValues('D1:E2'))) // [[2,4],[6,8]]
console.log(ws.getArrayFormula('E2').formula, ws.getArrayFormula('F1')) // =A1:B2*2 null
```

```python run [Python]
from formulon import ArrayFormula, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B2"] = [[1, 2], [3, 4]]
    ws.set_array_formula(ArrayFormula(range="D1:E2", formula="=A1:B2*2"))
    print(ws["D1:E2"])  # [[2.0, 4.0], [6.0, 8.0]]
    print(ws.get_array_formula("E2").formula, ws.get_array_formula("F1"))  # =A1:B2*2 None
```

:::

`ws.getLambdaText(cell)`（Python は `get_lambda_text`）は、セルが持つラムダ値を `=LAMBDA(p1,p2,body)` のテキストにして返します。セルがない場合やラムダ以外の値の場合は `null`（Python は `None`）を返します。

`[b]` と書く `LAMBDA` の省略可能な引数は、Excel と同じ形で保存します。`.xlsx` ファイルのセルの数式と定義名では、宣言する位置で `_xlop.b`、使う位置で `_xlpm.b` と書きます。`.xlsb` ファイルでは非表示の名前で宣言します。どちらも `[b]` として読み込み、同じ形で保存し直します。

### 数式の境界ケース

混同しやすい文字列と空白の状態も、現在の Excel と同じ挙動にしています。

- `TRIM` は連続する空白を 1 文字にまとめますが、残すのは連続の先頭にあった文字です。全角スペース（U+3000）を U+0020 に書き換えることはありません。
- `ISOMITTED` は `LAMBDA` 呼び出しで省略された引数を `TRUE` と判定します。先頭、途中、末尾のどこで省略しても同じです。
- 長さ 0 の文字列は空白セルではなく文字列です。`CELL("type", ...)` は `"l"` を返し、ワイルドカード条件 `COUNTIF(range, "*")` はこれを含めます。一方、`COUNTIF(range, "=")` の空白セル検査はこの値を満たしません。

`USDOLLAR` と `DOLLAR` はどちらも文字列を返します。

- `USDOLLAR` はプロファイルに米ドル専用の設定がある場合はそれを使い、設定がなければそのロケールの `DOLLAR` 通貨形式へフォールバックします。
- `DOLLAR` は常に選択したロケールの通貨形式と既定の小数桁数に従います。

たとえば `win-365-ja_JP` では `DOLLAR(1234.5)` は小数 0 桁の円表示になり、プロファイルの米ドル専用の `USDOLLAR` の設定は `$1,234.50` のままです。米ドル設定がないプロファイルでは、`USDOLLAR` もロケールの通貨形式になります。

表示上 0 に丸められる負数も符号を保つため、`USDOLLAR(-0.001, 2)` は `($0.00)`、`DOLLAR(-0.001, 2)` は `¥-0.00` になります。

### 集計関数の参照と行の表示状態

`SUBTOTAL` と `AGGREGATE` は、参照先セルに保存された数式を調べます。セル自身の数式に `SUBTOTAL` または `AGGREGATE` が含まれていれば、そのセルは除外されます。

- この判定は `LET` / `LAMBDA` の本体や、実行されない `IF` の分岐にも入ります。
- スピル配列や CSE 配列では、条件を満たす起点セルに従ってすべてのセルが除外されます。
- 定義名の別名、`INDIRECT`、またはそのセルを参照するだけの数式は、入れ子の呼び出しを作りません。

この規則は `SUBTOTAL` のすべての関数番号と、`AGGREGATE` のオプション 0–3（配列形式 14–19 を含む）に適用されます。`AGGREGATE` のオプション 4–7 では入れ子のセルを保持します。

非表示行は関数番号によって扱いが異なります。

| 関数番号 | 非表示行 |
| --- | --- |
| `SUBTOTAL` の 1–11 | シートまたはそのテーブルの AutoFilter に条件がある場合だけ、フィルターによる非表示として扱います。条件が 1 つでもあれば、そのシートの非表示行をすべて除外します |
| `SUBTOTAL` の 101–111 | 常に除外します |

参照先がすべて除外された場合、`SUBTOTAL` は `#VALUE!` ではなく空集合に対する結果を返します。

`OFFSET`、`INDIRECT`、`INDEX` などの呼び出しが返す参照や、それを使った範囲（`A1:OFFSET(...)`）にも、直接書いた範囲と同じ非表示行と入れ子のセルの規則が適用されます。

### 数値書式と日付 / 時刻の値

数値書式の検証は Excel のセクション規則に従います。

- セクションは最大 4 個です。
- 条件は最初の 2 個だけに書けます。
- `@` と数値 / 日付トークンは混在できません。
- 閉じていない引用符・角括弧・エスケープ・`_`・`*` は拒否されます。

条件付きセクションでは Excel の正数 / 負数に対する暗黙の符号用セクションを使います。数値を受け入れるセクションがなければ、`TEXT` は `#VALUE!`、表示テキストは `########` になります。テキスト専用セクションが数値を選んだ場合は `General` で表示します。

`TEXT` と表示形式の分数は、固定分母や 0 で埋める分母を含む連分数探索を使い、分数への変換前に `%` を適用します。科学表記は工学的な桁区切りに対応し、小数点より前のカンマは値をスケールします。

整数の分数用空白、`General` と組み合わせた `[DBNum1]`、シリアル値 0 の `1900/1/0`、1904 日付システムの負の日付 / 時刻、1904 日付システムの上限シリアル値は Excel と同じです。

日付は 1 回だけ丸めた秒から描画し、深夜を越える場合は翌日へ繰り上げます。

`TIME` は各成分を切り捨ててから、日へ繰り上げる前の時・分・秒を 32767 以下に制限します。32767 を超える成分は `#NUM!` になり、有限でない日付 / 時刻入力や範囲外の入力も同じエラーになります。

### ネストの上限

数式テキストは Excel の入力上限に従います。

| ネスト | 上限 |
| --- | --- |
| グループ化の括弧 | 256 段まで（関数呼び出し自身の括弧は数えません） |
| `---1` のような単項符号の連続 | 1024 個まで |
| 関数呼び出し | 65 段まで（最も外側の呼び出しと、その内側の 64 段）。間に演算子や括弧があっても同じです |

いずれかの上限を超えた数式は、Excel が入力を拒否するのと同様に、切り詰められずに `StatusCode.ParserExcessiveNesting`（`ParseErrorCode.NestedFormulaTooDeep`）で丸ごと拒否されます。

### 修飾付き組み込み関数の呼び出し {#qualified-built-in-calls}

`Sheet1!SUM(...)` や `[0]!LET(...)` のようにシートまたはワークブックで修飾した組み込み関数の呼び出しは、数式の入口で拒否されます。拒否は `ParseErrorCode.EntryQualifiedBuiltin` で報告され、セル、条件付き書式、定義名、入力規則を含むすべての入口に適用されます。ユーザー定義関数の修飾付き呼び出しは許可されます。

リンク先のブックで修飾した呼び出し（入力では `Book.xlsx!NAME(...)` や `'C:\dir\Book.xlsx'!NAME(...)`、ファイル内ではリンク番号付きの `[1]!NAME(...)`）と、`_xll.NAME(...)` と書かれたアドイン関数の呼び出しには、`NAME` として登録した [ホスト関数](/ja/tasks/host-functions) が応答します。登録がなければ `#NAME?` になります。`Sheet1!NAME(...)` のようにシートで修飾した呼び出しは、同じ名前のホスト関数を登録していても `#NAME?` になります。

### 接頭辞なしで保存された新しい関数

xlsx ファイルは、Excel 2007 より後に追加された関数を `_xlfn.XLOOKUP(...)` のように `_xlfn.` 接頭辞付きで保存します。

保存された数式でこうした関数が `XLOOKUP(...)` のように接頭辞なしで書かれている場合は、大文字小文字を問わず、Excel 365 と同じくその名前のユーザー定義関数の呼び出しとして読み込みます。結果は `#NAME?` になり、数式バーには `=@XLOOKUP(...)` と表示され、保存時は `_xludf.XLOOKUP(...)` として書き出します。セルの数式、定義名、条件付き書式、データの入力規則の数式のいずれでも同じです。

例外は `ANCHORARRAY` で、組み込み関数として読み込みます。`ECMA.CEILING`、`ISO.CEILING`、`NETWORKDAYS.INTL`、`WORKDAY.INTL` は、Excel と同じく `.xlsx` では接頭辞なしで保存し、組み込み関数として読み込みます。数式の入力で `XLOOKUP(...)` と入力した場合は、通常どおり組み込み関数を呼び出します。

`.xlsx` ファイルを自前で書き出すコードでは、Excel と同じく、これらの関数を `_xlfn.` 接頭辞付きで保存し、Excel が使う箇所では `_xlfn._xlws.` や `_xlpm.` も付けてください。

### 入力時の拒否

Excel がそのままの入力として受け付けない数式テキストは、数式の入口で拒否され、何も変更されません。理由は `parseError.code` でわかります。

| `ParseErrorCode` | 拒否される入力 |
| --- | --- |
| `EntryWrongArity` | 組み込み関数を、受け付けない個数の引数で呼び出す |
| `EntryReferenceRequired` | 参照だけを受け取る引数に値を渡す |
| `EntryQualifiedBuiltin` | 組み込み関数名にシートまたはワークブックの修飾が付いている |
| `EntryRefusedWhitespace` | タブ、復帰文字、または関数名と `(` の間の空白 |
| `EntryParamShapedName` | セル参照の形をした名前の前に `_xlpm.` が付いている |
| `EntryDoubleEquals` | `==A1` のように先頭の `=` が 2 つある |
| `EntryBomNotSupported` | 先頭にバイトオーダーマークがある |
| `EntryAnchorArrayCall` | `ANCHORARRAY(...)` や `_xlfn.ANCHORARRAY(...)` を関数呼び出しとして入力した。スピル演算子 `#` を使って `B1#` のように書く。この呼び出しを含む保存済みの数式は、そのまま読み込まれ評価される |

## エラーの扱い

Excel エラーはホスト言語の例外ではなく **値** として扱います。以下は代表例で、全 `ErrorCode` は [エラーモデル](/ja/compatibility/errors) にまとめています。

| Excel エラー | 意味 |
| --- | --- |
| `#DIV/0!` | 0 除算、または除数が空 |
| `#VALUE!` | 引数・オペランドの型不一致 |
| `#REF!` | 参照を解決できない（削除されたシート、壊れた範囲など） |
| `#NAME?` | 未知の関数または定義名 |
| `#NUM!` | 数値オーバーフローや不正な数値入力 |
| `#N/A` | 値なし。`MATCH` / `VLOOKUP` 系で発生 |
| `#NULL!` | 範囲交差が空 |
| `#SPILL!` | 動的配列のスピルが成立しない（衝突・範囲外） |
| `#CALC!` | エンジンが結果を返せない（再帰・未完了評価など） |
| `#GETTING_DATA` | Excel の非同期検索用プレースホルダー。Formulon は外部データを取得しません |

::: tip セルエラーとホスト失敗は別物
`#DIV/0!` を返す数式は API として **失敗していません**。呼び出しは成功しており、結果がエラー値になっただけです。

`ws.getValue('B4')` は `ExcelError` を返し、`code` は `ErrorCode`、`toString()` は `'#DIV/0!'` です（Python も同じ形の `ExcelError` で、`str()` がリテラルを返します）。`getTypedValue` は `{ kind: ValueKind.Error, errorCode }` を返します。

不正なバイト列、無効なハンドル、IO 失敗などのホスト側の失敗は、`FormulonError` が投げられる（CLI では非ゼロの終了コードになる）という別の経路で報告されます。
:::

解析できない数式はエラー値ではなくホスト側の失敗です。`setFormula`、および `=` で始まる文字列を渡した `setValue` は、`FormulonError` を投げます。`code` はパーサーのステータス（1000〜1014）、`parseError` は `{ code, start, end, line, column }` です。`code` は `ParseErrorCode`、`start` と `end` は渡したテキストへの UTF-16 オフセットです。

Python は `FormulaSyntaxError`（`FormulonError` かつ `ValueError` で、`InvalidArgumentError` ではありません）を送出し、`parse_error`（`code`、`start`、`end`、`line`、`column` を持つ `ParseError`）を持ちます。

`#NAME?` になるのは、構文は正しく未知の名前を参照している数式だけです。コマンドラインは構文エラーで終了コード 65 を返します。

::: code-group

```js run [JavaScript]
import createFormulon, { ErrorCode, ExcelError, ParseErrorCode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1], [0]])

ws.setFormula('B1', '=A1/A2')
const value = ws.getValue('B1')
console.log(value instanceof ExcelError, value instanceof ExcelError && value.code === ErrorCode.Div0, String(value)) // true true #DIV/0!

try {
  ws.setFormula('B2', '=SUM(')
} catch (e) {
  console.log(e.name, e.parseError.code === ParseErrorCode.UnexpectedEof, e.parseError.column) // FormulonError true 6
}
```

```python run [Python]
from formulon import ErrorCode, ExcelError, FormulaSyntaxError, ParseErrorCode, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:A2"] = [[1], [0]]

    ws["B1"] = "=A1/A2"
    value = ws["B1"]
    print(isinstance(value, ExcelError), value.code == ErrorCode.DIV0, str(value))  # True True #DIV/0!

    try:
        ws["B2"] = "=SUM("
    except FormulaSyntaxError as e:
        print(e.parse_error.code == ParseErrorCode.UNEXPECTED_EOF, e.parse_error.column)  # True 6
```

:::

<ErrorsDemo />

## 座標

バインディングは 0 から始まる数値座標を `Sheet` ハンドル上の `(row, col)` で表し、ロケールごとのアドレス解析を避けます。

| Excel のアドレス | Sheet ハンドル | `(row, col)` |
| --- | --- | --- |
| `Sheet1!A1` | `wb.sheet(0)` | `(0, 0)` |
| `Sheet1!B4` | `wb.sheet(0)` | `(3, 1)` |
| `Sheet2!C10` | `wb.sheet(1)` | `(9, 2)` |

A1 テキストは CLI 引数・数式文字列・MCP ツール入力、および `Sheet` のメソッドのセル引数・矩形引数（`ws.getValue('B4')`、`ws.setValue('B4', value)`、`ws.getValues('A1:B2')`）が期待する場面で受け付けます。セル引数はそのシートの 1 セルを受け取り、シート名付きの文字列や複数セルの文字列は `InvalidArgument` です。

## ロケール依存挙動

現在の Excel プロファイルは、数値・真偽値・エラーの表記と解析、`TEXT` の書式文字と名前、文字列の照合と型変換、`CODE` / `CHAR` と 2 バイト文字のコードページ、R1C1 の文字、`CELL` のコード、`FORMULATEXT` の関数名と区切り文字、`GROUPBY` / `PIVOTBY` のラベル、ピボットテーブルのラベルとレイアウトの既定値を制御します。数式は常に英語の関数名と保存用の区切り文字で入力し、CLI の出力はロケールに依存しません。

既定は `win-365-en_US` です。14 のロケールに 28 のプロファイル ID があり、ID は `mac-365-<locale>` と `win-365-<locale>` の形で、`ja_JP`、`en_US`、`de_DE`、`fr_FR`、`zh_CN`、`ko_KR`、`th_TH`、`es_ES`、`es_MX`、`pt_BR`、`ru_RU`、`zh_TW`、`it_IT`、`nl_NL` に対応します。

すべての `mac-*` と `win-365-ja_JP` は Excel との実測に基づき、その他の `win-*` は Mac の実測から推定しています。Mac プロファイルは比較、並べ替え、検索、グループ化、AutoFilter に各ロケールの Excel 実測照合順序を使います。Windows プロファイルは Windows Excel 365 ja-JP で実測した Windows の単語順を使います。

プロファイルはワークブックに保存されないため、読み込み後に再適用してください。詳しくは [ロケールプロファイル](/ja/compatibility/locale-profiles) と [テキスト照合](/ja/compatibility/text-collation) を参照してください。

## 次に読むもの

- [再計算](/ja/workbook/recalculation) ─ エンジンが評価をどう順序付けるか
- [シート・セル・構造](/ja/workbook/operations#ad-hoc-formula-evaluation) ─ セルを変更せずに数式を評価する
- [数式カバレッジ](/ja/compatibility/formula-coverage) ─ 関数族ごとの登録状況
- [エラーモデル](/ja/compatibility/errors) ─ エラー値とホスト側のエラーの違い
