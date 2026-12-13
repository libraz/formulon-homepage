---
title: セルの独自表示と数式ヒント
description: instance.cells で一致するセルの表示を変え、数式ヒントで関数名を補い、ワークブックにホスト関数を登録します。
---

# セルの独自表示と数式ヒント

セルレジストリは、セルの描画に使う文字列を変更します。数式、編集、保存に使う保存値はそのままです。数式ヒントは、数式の入力候補と引数ヘルパーに名前、引数ラベル、説明を追加します。ヒントは呼び出し方を説明するだけで、計算は行いません。ワークブックに登録するホスト関数は計算を行います。

```ts
import { mount } from '@libraz/formulon-cell'
import { ValueKind } from '@libraz/formulon'

const instance = await mount(host, {
  ui: { profile: 'standard' },
  formulaHints: [
    { name: 'TAX', args: ['amount', '[rate]'], description: 'Returns the tax on an amount.' },
  ],
  seed: (wb) => {
    const sheet = wb.sheet(0)
    sheet.setValue('A1', 'Order')
    sheet.setValue('A2', 42)
  },
})

// A 列の注文番号を INV-0042 の形式で描画します。
const removeFormatter = instance.cells.add({
  id: 'invoice-number',
  match: ({ sheet, at, value }) => sheet === 0 && at.col === 0 && value.kind === ValueKind.Number,
  format: ({ value }) =>
    value.kind === ValueKind.Number ? `INV-${String(value.number).padStart(4, '0')}` : null,
})
```

A2 セルには数値 `42` が入っており、`INV-0042` と描画されます。`TAX` は引数ラベル付きで数式の入力候補に表示されます。ワークブックにその名前の関数を持たせる方法は [数式ヒント](#formula-hints) を参照してください。

どちらのレジストリもマウントしたインスタンスに属します。`instance.cells` は `CellRegistry`、`instance.formulaHints` は `FormulaHints` です。React と Vue では、`onReady` または `ready` イベントで受け取るインスタンスから使えます。

## 表示フォーマッター

フォーマッターは、条件に合うセルに描画する文字列を置き換えます。グリッドはその文字列を通常の描画処理で描くため、フォント、色、塗りつぶし、配置はセルの書式に従います。変わるのは描画される文字列だけです。セルの値、数式バー、セル内エディターは保存値のままで、保存時にも保存値が書き込まれます。

`cells.add(entry)` は `CellFormatter` を受け取ります。

| フィールド | 意味 |
| --- | --- |
| `id` | 固定の識別子。同じ `id` で再度追加すると、前の登録を置き換えます。 |
| `match(cell)` | このセルに `format` を実行する場合は `true` を返します。 |
| `format(cell)` | 描画する文字列を返します。`null` を返すと次のフォーマッターに渡します。 |
| `priority` | 小さい値から順に実行します。既定は `50` です。 |

どちらの関数にも、同じセルの情報が渡されます。

| フィールド | 型 |
| --- | --- |
| `sheet` | 0 始まりのシート番号。 |
| `at` | 0 始まりの `{ row, col }`。 |
| `value` | エンジンのタグ付きの値。`kind` は `@libraz/formulon` の `ValueKind` で、隣に `number`、`text`、`boolean`、`errorCode`、`pictureId` のいずれかが入ります。 |
| `formula` | 保存されている数式の文字列、または `null`。 |

フォーマッターは優先度の順に実行され、最初に `null` 以外を返した結果が描画されます。どれも文字列を返さない場合、セルは通常どおり表示形式に従った文字列を表示します。フォーマッターの結果は表示形式の文字列を置き換えるため、日付や通貨に一致するフォーマッターはその表示を引き継ぎます。

`cells.add()` はその登録だけを削除する関数を返します。後の `add()` で同じ ID が置き換えられていれば、この関数は何もしません。`cells.remove(id)` は ID で削除し、その ID がなければ `NotFound` を送出します。`cells.get(id)` と `cells.list()` で登録内容を読み、`cells.on('change', listener)` で追加と削除を購読できます。フォーマッターを追加・削除するとグリッドを再描画します。

`match` と `format` は、スクロールを含むすべての再描画で、描画するセルごとに実行されます。処理は数回の比較にとどめ、ホスト側のデータはコールバック内で取得せず、あらかじめ用意した `Map` から引いてください。

```ts
const statusLabels = new Map([
  [1, 'Open'],
  [2, 'Shipped'],
  [3, 'Closed'],
])

instance.cells.add({
  id: 'order-status',
  priority: 10,
  match: ({ sheet, at }) => sheet === 0 && at.col === 3 && at.row > 0,
  format: ({ value }) =>
    value.kind === ValueKind.Number ? (statusLabels.get(value.number) ?? null) : null,
})
```

ラベルのない状態コードでは `null` を返すため、そのセルは通常の表示に戻ります。

## 数式ヒント {#formula-hints}

`formulaHints` オプションは、各 `{ name, args?, description? }` を `instance.formulaHints` に登録します。後から追加するには `add()` を使います。

```ts
const removeNet = instance.formulaHints.add({
  name: 'NET',
  args: ['gross', 'rate'],
  description: 'Removes tax from a gross amount.',
})
```

| メンバー | 動作 |
| --- | --- |
| `add(entry)` | ヒントを追加または置き換えます。このヒントだけを削除する関数を返し、後の `add()` で同じ名前が置き換えられていれば、その関数は何もしません。 |
| `remove(name)` | ヒントを削除します。その名前がなければ `NotFound` を送出します。 |
| `has(name)`、`get(name)` | ヒントの有無を確かめ、内容を読みます。 |
| `list()`、`clear()` | ヒントを一覧し、すべて削除します。 |
| `on('change', listener)` | 追加と削除を購読します。 |

名前は大文字小文字を区別せずに照合します。省略可能な引数は角かっこで囲みます（`'[step]'`）。ユーザーが `=` に続けて入力すると、入力候補と引数ヘルパーに `args` のシグネチャと説明が表示されます。`update({ formulaHints })` は一覧全体を置き換えます。

ヒントはワークシート関数を追加せず、計算エンジンがヒントを呼び出すこともありません。ワークブックに独自の関数を持たせる方法は 2 つあります。数式が `LAMBDA` の定義名はワークブックに保存され、エンジンが評価します。[ホスト関数](#host-functions)はホストが JavaScript で実装します。どちらにも同じ名前のヒントを登録すると、エディターで引数ラベルと説明が付きます。

## ワークブックの関数ヘルプ {#function-help}

ホストが用意した数式の入力欄のために、ワークブックは、セルエディターのオートコンプリートと引数のヒントが使うのと同じ情報を返します。どのメソッドも、組み込み関数、ワークブックの LAMBDA の定義名、ホスト関数を対象にします。ホスト関数と LAMBDA の名前は、ワークブックでの綴りのまま返します。

| メソッド | 戻り値 |
| --- | --- |
| `workbook.suggestFunctions(formula, caret, { sheet?, max? })` | `{ token, tokenStart, names }`。`caret` の前にある入力途中の名前、その開始位置、それを補完する名前を最大 `max` 件（既定は 8）返します。入力した文字で始まる名前が先に並びます。`caret` が関数名の位置にないとき、または直後に名前の文字が続く関数名の途中にあるときは `null` |
| `workbook.functionCallAt(formula, caret, { sheet? })` | `{ name, args, argIndex }`。`caret` を囲むいちばん内側の呼び出しの正規の関数名、引数のラベル、`caret` がある引数の位置（0 から数えます）を返します。引数のラベルがない既知の関数では `args: []` になります。呼び出しの外や、知らない名前では `null` |
| `workbook.describeFunction(name, { sheet? })` | 組み込み関数、LAMBDA の名前、ホスト関数について `{ name, localizedName, args, description }` を返します。名前は正規の名前でも、ワークブックの言語の名前でも指定できます。それ以外の名前では `null` |

```ts
const typed = '=ROUND(SUM(A1:A3), 2) + VLO'
workbook.suggestFunctions(typed, typed.length)
// { token: 'VLO', tokenStart: 24, names: ['VLOOKUP'] }

workbook.functionCallAt('=ROUND(SUM(A1:A3), ', 19)
// { name: 'ROUND', args: ['number', 'num_digits'], argIndex: 1 }

workbook.describeFunction('ROUND')
// { name: 'ROUND', localizedName: 'ROUND', args: ['number', 'num_digits'],
//   description: 'Rounds a number to a given precision.' }
```

`caret` と `tokenStart` は、数式の中の UTF-16 のオフセットです。入力欄の `selectionStart` がそのまま使えます。候補の名前、引数の区切り文字、説明はワークブックのロケールに従い、ロケールを指定するオプションはありません。たとえばドイツ語のワークブックでは、`=SU` の候補に `SUMME` が入り、`describeFunction('SUMME')` は `name: 'SUM'` と `localizedName: 'SUMME'` を返します。`sheet` を省くと、ワークブック全体が範囲の LAMBDA の名前だけが対象です。`sheet` を渡すと、そのシートが範囲の名前も加わります。LAMBDA の引数はそのパラメーターで、説明は空です。ホスト関数の引数は宣言したパラメーターで、省略可能なものは角かっこで囲みます。説明は登録時の説明です。同じ綴りの LAMBDA の名前があれば、そちらが優先されます。マウントしたスプレッドシートの `formulaHints` は、そのスプレッドシート自身のセルエディターにだけ加わり、これらのメソッドには反映されません。

## ホスト関数 {#host-functions}

`instance.workbook` には、ホストが JavaScript で実装する関数を登録できます。メンバーはエンジンの `Workbook` の同名メンバーと同じです。数式はこの関数を名前で呼び出し、数式エディターは入力候補と引数ヘルパーに、ワークブックの LAMBDA の名前に続けて表示します。

```ts
instance.workbook.addHostFunction(
  { name: 'TAX', description: 'Tax on an amount', params: [{ name: 'amount' }] },
  (_call, amount) => Number(amount) * 0.1
)
instance.workbook.sheet(0).setFormula('B1', '=TAX(A1)')
```

| メンバー | 動作 |
| --- | --- |
| `addHostFunction(input, callback)` | 関数を登録し、登録された名前を返します。その名前をすでに呼び出しているセルは、登録した関数で計算されます。関数名として使えない名前（空、数字かアンダースコアで始まる、空白を含む）、`NOW2` のようにロケールでセル参照として読める名前、省略可能なパラメーターの後の必須パラメーターには `InvalidArgument` を、組み込み関数の名前、`TRUE` などの予約語、登録済みのホスト関数の名前には `AlreadyExists` を投げます。 |
| `removeHostFunction(name)`、`clearHostFunctions()` | 関数を 1 つ、またはすべて削除します。削除した名前を呼び出すセルは、結果を待っているセルも含め、すぐに `#NAME?` になります。該当するホスト関数がない場合、`removeHostFunction` は `NotFound` を投げます。 |
| `getHostFunction(name)`、`listHostFunctions()` | 登録内容を 1 つ、または登録順にすべて読み取ります。 |
| `hasPendingHostCalls()` | 結果を待っている非同期の呼び出しがあるかどうかを返します。 |

関数の登録と削除は計算の変更として `workbook.on('change')` で通知され、元に戻す単位にはなりません。非同期の結果やストリームの値は届いた時点で計算され、描画されます。`#BUSY!` を表示しているセルは、ホストが再計算しなくても更新されます。手動計算では、次の再計算まで `#BUSY!` のままです。

保存したファイルには数式と最後の値が残り、登録は残りません。読み込んだワークブックで、登録されていない関数を呼ぶセルは、編集などでもう一度計算されるまで保存された値を保ち、計算後は `#NAME?` になります。`workbook.recalc()` だけでは再計算されません。コールバック、引数の種類、ストリームの結果は[独自の関数を追加する](/ja/tasks/host-functions)で説明しています。

## 新しいワークブックに初期値を入れる {#seed-a-new-workbook}

`seed(workbook)` はインスタンスが作成した `Workbook` を受け取り、最初の描画前に 1 回だけ実行されます。`workbook` と同時には指定できません。渡したワークブックに `seed` が実行されることはなく、両方を指定するとマウントは `TypeError` でリジェクトされます。ロケールの Excel プロファイルはすでに選ばれているため、`seed` で入れた数式は最初の描画と同じ設定で計算されます。`seed` が例外を送出するとマウントはリジェクトされ、ワークブックは解放されます。`seed` は主にデモやテストで使います。

React と Vue では `formulaHints` と `seed` をプロパティとして渡せます。`seed` はコンポーネントのマウント時に読まれ、`formulaHints` の変更は `update()` で反映されます。

## 関連ページ

- [API 一覧](/ja/cell/api) — インスタンスのメンバーとイベント。
- [ホスト統合](/ja/cell/host-integration) — `applyChanges()`、保存の流れ、ホストのプロバイダー。
- [オプション](/ja/cell/options) — `autocomplete` を含む機能スイッチ。
- [React / Vue アダプター](/ja/cell/frameworks) — `formulaHints` と `seed` のプロパティ。
- [独自の関数を追加する](/ja/tasks/host-functions) — エンジンのホスト関数。
