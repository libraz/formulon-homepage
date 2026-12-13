---
title: 拡張
description: formulon-cell の任意 UI 機能を選択し、置き換え、合成する方法を説明します。
---

# 拡張

拡張は、`id` と `setup()` 関数を持つオブジェクトです。スプレッドシートはマウント時に `setup()` を呼び、返されたハンドルをスプレッドシートと一緒に破棄します。組み込みのダイアログやパネルも拡張として実装されているため、同じ仕組みで追加、置き換え、削除ができます。

2 つのオプションを組み合わせて使います。`ui` のプロファイルで開始時の構成を選んで `ui.features` で組み込み機能を切り替え、`extensions` で拡張オブジェクトを追加します。プロファイルとスイッチの一覧は [オプション](/ja/cell/options#ui-profile-and-feature-switches) を参照してください。ファクトリーと拡張の型は `@libraz/formulon-cell/extensions` からエクスポートされています。

## 組み込み機能を切り替える

```ts
import { mount } from '@libraz/formulon-cell'

const instance = await mount(host, {
  ui: {
    profile: 'standard',
    features: { formatDialog: true, contextMenu: false },
  },
})

// 権限の変更に合わせて、実行中の画面を更新できます。
instance.update({ ui: { profile: 'standard', features: { clipboard: false } } })
```

`update({ ui })` は `ui` 全体を置き換えるため、変更したキーだけでなく、プロファイルとすべてのスイッチを渡し直してください。

- `@libraz/formulon-cell/extensions` の `resolveSpreadsheetUiOptions(ui)` は、`ui` の値から解決されるプロファイル、プラットフォーム、テーマ、`print` スイッチ、機能フラグを返します。現在のスイッチを表示するホストのパネルで使えます。
- `ALL_FEATURE_IDS` はすべての機能 ID の一覧です。
- `isFeatureDefaultOff(id)` は、スイッチを省略したときにオフになるか（`watchWindow`、`slicer`、`viewToolbar`、`localeSwitcher`）オンになるかを返します。

これらのスイッチにかかわらず、[操作ポリシー](/ja/cell/options#interaction-policy) はユーザーが実行できる操作を制限します。

## 組み込み拡張を選んで追加する

置き換え可能な組み込み機能には、それぞれファクトリーがあります。既定のプロファイルを小さくしたまま、ダイアログやパネルを 1 つだけ追加したい場合に便利です。

```ts
import { mount } from '@libraz/formulon-cell'
import { findReplace, formatDialog } from '@libraz/formulon-cell/extensions'

const instance = await mount(host, {
  ui: {
    profile: 'minimal',
    features: { findReplace: false, formatDialog: false },
  },
  extensions: [findReplace(), formatDialog()],
})
```

各ファクトリーの名前は、提供する機能の ID と同じです。公開されているファクトリーは次のとおりです。

- ナビゲーションと確認: `contextMenu`、`findReplace`、`gotoSpecial`、`quickAnalysis`、`watchWindow`、`viewToolbar`。
- 編集と書式: `clipboard`、`pasteSpecial`、`formatDialog`、`formatPainter`、`borderDraw`、`validation`。
- ワークブックの作成: `conditional`、`namedRanges`、`hyperlink`、`commentDialog`、`hoverComment`、`iterative`（計算方法の設定）、`pageSetup`。
- 視覚的なオブジェクトと集計: `charts`、`illustrations`、`pivotTableDialog`、`slicer`、`workbookObjects`。
- ホスト向けのコントロール: `statusBar`、`wheel`。

`conditionalDialog`、`goToSpecialDialog`、`hyperlinkDialog`、`iterativeDialog`、`namedRangeDialog`、`pageSetupDialog`、`validationList` は、同じファクトリーの長い名前です。`allBuiltIns()` は、既定で有効なファクトリーを 1 つの配列で返します。すべての機能を無効にして、拡張だけで画面を組み立てる場合に使います。数式バー、シート見出し、言語セレクター、関数の引数ダイアログ、入力候補、ショートカット、エラーインジケーターにはスイッチがありますが、ファクトリーはありません。

## 小さなホスト拡張を作る

スプレッドシートと一緒にマウント・破棄したいリスナーやコントロールがアプリケーションにある場合は、独自の拡張を使います。

```ts
import { mount } from '@libraz/formulon-cell'
import type { Extension } from '@libraz/formulon-cell/extensions'

const saveShortcut: Extension = {
  id: 'hostSaveShortcut',
  setup({ host }) {
    const onKeyDown = (event: KeyboardEvent) => {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') {
        event.preventDefault()
        saveFromHost()
      }
    }

    host.addEventListener('keydown', onKeyDown)
    return {
      dispose() {
        host.removeEventListener('keydown', onKeyDown)
      },
    }
  },
}

await mount(host, { extensions: [saveShortcut] })
```

`setup()` のコンテキストには次が含まれます。

- ホスト要素とその内部要素（`grid`、`formulabar`、`viewbar`、`statusbar`、`canvas`、読み上げ用の `a11y` ライブリージョン）。
- 現在の `workbook`、`i18n`、`spreadsheet`（元に戻す `history` と、ワークブックの差し替えを通知する `on('workbook')`）。
- `refreshCells()`、`invalidate()`、ほかの拡張のハンドルを返す `resolve(id)`。その拡張が読み込まれていなければ `null` を返します。

使い方の規則です。

- `update({ workbook })` でワークブックが差し替わるため、`workbook` は毎回コンテキストから読んでください。参照を保持する拡張は、`spreadsheet.on('workbook')` のリスナーで参照を付け替えます。
- 拡張が登録したものは `dispose()` で解除します。
- ハンドルには、ロケール変更後に呼ばれる `setStrings()` も実装できます。`open()` のようなアプリケーション用メソッドを追加することもでき、ハンドルは `instance.extensions.get(id)` から取得できます。
- 任意の `priority` で `setup()` の実行順を指定できます（小さいほど先、既定は 50）。

## 組み込み UI を置き換える {#replace-a-built-in-surface}

アプリケーション固有の実装を使う場合は、組み込み機能を無効にし、同じ ID の拡張を登録します。それ以外の既定の画面はそのまま使えます。

```ts
const customMenu: Extension = {
  id: 'contextMenu',
  setup({ host }) {
    const menu = attachApplicationMenu(host)
    return { dispose: () => menu.dispose() }
  },
}

await mount(host, {
  ui: { profile: 'standard', features: { contextMenu: false } },
  extensions: [customMenu],
})
```

独自の拡張はホストの UI に絞ってください。メニュー項目だけを変更する場合は `contextMenu` オプションを使います。既存のダイアログに配置を任せる場合は [モーダルとオーバーレイ](/ja/cell/modals) を使います。

`instance.dialogs.open()` は機能 ID で判定し、その ID で登録した置き換えの拡張があれば機能があるものとして扱います。ほとんどの ID では組み込みのダイアログを対象にし、組み込み機能が無効な間は何もしません。置き換えた拡張は、そのハンドル `instance.extensions.get(id)` から開いてください。

例外は 4 つで、置き換えの拡張を先に探します。

| ダイアログ ID | 置き換えの拡張で呼ぶメソッド | 拡張の ID |
| --- | --- | --- |
| `quickAnalysis` | `open()` | `quickAnalysis` |
| `workbookObjects`（`pivotFieldList`、`activePivotFieldList`、`pivotFieldSettings`、`pivotOptions` も同様） | `open()`。ピボットのダイアログでは `openPivotFieldList()`、`openPivotFieldSettings()`、`openPivotOptions()` | `workbookObjects` |
| `pivotTable` | `open()` | `pivotTableDialog` |
| `chartSettings` | `openSettings(tab)` | `charts` |

## マウント後に更新・削除する

マウント済みのインスタンスにも拡張を追加または削除できます。

```ts
import { findReplace, formatDialog } from '@libraz/formulon-cell/extensions'

const removeFind = instance.extensions.add(findReplace())
instance.extensions.remove('findReplace')
instance.update({ extensions: [formatDialog()] })
```

- `extensions.add()` は拡張を 1 つ追加し、それを削除する関数を返します。使用中の ID を追加すると、その拡張を置き換えます。
- `extensions.remove(id)` は一致する拡張を破棄し、その ID がなければ `NotFound` を送出します。
- `extensions.get(id)` は組み込み機能を含むマウント済みの拡張のハンドルを、`extensions.list()` はその ID を返します。
- `update({ extensions })` は、`extensions` と `add()` で追加したすべての拡張を破棄してから、新しい一覧をマウントします。

いずれも組み込み機能の有効化や無効化は行いません。組み込み機能を切り替えるには `update({ ui })` を使います。

## 次に読むページ

- [API 一覧](/ja/cell/api#extensions) — インスタンスのメンバーとプロファイル。
- [埋め込み](/ja/cell/embedding) — 具体的なアプリケーションのレイアウトに合わせたオプションの組み合わせ。
- [テーマ](/ja/cell/theming) — グリッドと有効にした拡張のスタイル。
- [言語を切り替える](/ja/cell/language-switching) — セレクターの拡張か、ホスト側のロケール操作を使う方法。
