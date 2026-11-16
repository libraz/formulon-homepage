---
title: formulon-cell の埋め込み
description: ホスト側のポリシー、コマンド、ライフサイクルで表計算 UI を組み込む方法です。
---

# 埋め込みガイド

コア API は、スプレッドシートの表示と周囲のアプリケーションを分けて扱います。埋め込み先のアプリケーション（ホスト）が、表示する UI、編集を許可するセル、メニューやダイアログなどの浮動 UI の配置、ワークブックのライフサイクルを選びます。`ui.platform` は `ui.profile` とは独立して選べます。Mac リボンと対応するダイアログは [プラットフォームと Mac UI](/ja/cell/platform) を参照してください。

マウント前にパッケージのスタイルシートを読み込み、ホスト要素に高さを指定します。CSS の読み込み、サイズ指定、破棄方法は [インストール](/ja/cell/install) を参照してください。

```ts
const instance = await mount(host, {
  workbook,
  ui: { profile: 'standard' },
  policy,
  viewport,
  contextMenu,
  overlays
})
```

これらのオプションのセルと範囲は、`'B2'`、`'B2:D20'`、シート名付きの `'Input!B2:D20'` のような A1 形式の文字列です。オプションやイベントがセルをオブジェクトで返す場合は 0 始まりで、セルは `{ row, col }`、シートは別の `sheet` 番号で表します。

## 利用例: レポートビューアー

レポートページではグリッドをコンパクトにし、すべての変更操作を無効にします。

```ts
import { mount, viewerPolicy, Workbook } from '@libraz/formulon-cell'
import '@libraz/formulon-cell/styles.css'

const workbook = await Workbook.load(reportBytes)
const instance = await mount(host, {
  workbook,
  ui: {
    profile: 'embedded',
    features: { clipboard: true, shortcuts: true }
  },
  policy: viewerPolicy(),
  viewport: { mode: 'fixed', range: 'A1:I41' },
  contextMenu: { mode: 'disabled' }
})
```

`viewerPolicy()` は選択とコピーを許可し、編集を拒否します。エクスポートやページ移動のボタンはグリッドの周囲にホスト側で追加できます。

`Workbook.load(bytes, { locale, platform })` は、マウントが使うプロファイルでファイルを開きます。ホストが `locale` や `ui.platform` を指定する場合は、同じ値を渡してください。

<CellEmbedDemo scenario="viewer" />

## 利用例: 入力セルを限定したフォーム

フォームでは入力セルを宣言し、Tab キーでそのセルを順に移動できるようにします。

```ts
import { fixedFormPolicy, mount, Workbook } from '@libraz/formulon-cell'

const workbook = await Workbook.createDefault()
const instance = await mount(host, {
  workbook,
  ui: {
    profile: 'embedded',
    features: { clipboard: true, shortcuts: true }
  },
  policy: fixedFormPolicy(['B3:D21']),
  viewport: { mode: 'fixed', range: 'A1:F25', tabNavigation: 'editable' }
})

// ファサードからのホスト側の事前入力。ポリシーの対象外です。
workbook.sheet(0).setValue('B3', 'Ada Lovelace')
```

Tab と Shift+Tab は宣言したセルの間を移動します。`embedded` プロファイルはグリッドだけを表示するため、`tabBoundary` の既定は `'leave'` になります。最後のセルでの Tab と最初のセルでの Shift+Tab はページへ移り、ほかに移れる領域のない `F6` はページ側に任されます。Tab をセルの中にとどめるには `tabBoundary: 'stop'` を指定します。フォームに埋め込むグリッドには、この例のようにビューポートの範囲か選択できるセルを指定してください。指定がないと、Tab でグリッドを出るための端がありません。[ビューポートとキーボードナビゲーション](/ja/cell/options#viewport) を参照してください。

`fixedFormPolicy()` は範囲の配列、`EditableCells` の判定関数、または `ranges` / `predicate` を持つオブジェクトを受け取ります。ヘルパーは宣言したセルへの値入力、値の消去、貼り付け、オートフィルを許可します。フォームに別の操作を許可する場合は `InteractionPolicy` を明示します。フィールドの一覧と、ポリシーが組み込み UI も制限する点は [オプション](/ja/cell/options#interaction-policy) で説明しています。

<CellEmbedDemo scenario="form" />

## ホスト更新とユーザー操作 {#host-owned-updates-and-user-commands}

同じワークブックに届く書き込みの経路は 2 つあり、誰が認可するかが異なります。

`Workbook` と `Sheet` のファサード（`instance.workbook.sheet(ref).setValue(...)`、`workbook.batch(fn)`、`Sheet.importCsv()`）はホストのコードです。操作ポリシーもシートの保護も適用されないため、事前入力、サーバーからの更新、ホスト側で許可済みのインポートに向いています。マウント中のワークブックでは、ファサードからの書き込みもインスタンスの元に戻す履歴に入ります。`workbook.batch(fn)` は複数の書き込みを 1 つの操作にまとめ、再計算も 1 回にします。

`instance.applyChanges(changes, { history })` はユーザーの編集と同じように書き込みます。どの履歴モードでも操作ポリシーとシートの保護がまとめて判定し、全部か無しかで適用します。拒否された変更は何も書き込まず、`rejections` で通知されます。このとき例外は送出されません。`history: 'record'` はまとめて 1 つの元に戻す単位にし、`'reset'` は書き込み後に元に戻す履歴を消去します。各変更はセルを A1 形式の文字列（シート名付き、または `sheet` 上で、省略時はアクティブシート）か `{ row, col }` で指定し、`input` の文字列か、`value` と省略可能な `formula` を持ちます。

```ts
const result = instance.applyChanges(
  [{ at: 'C5', input: 'Approved' }],
  { history: 'record', origin: 'host:server-refresh' }
)

if (result.status === 'refused') showUpdateError(result.rejections)
```

`origin` には操作の発生元か、`host:` で始まる任意のラベルを指定します。この値は `change` と `cell` のイベントで通知されます。`instance.importCsv(text, { at })` は、`Sheet.importCsv()` をポリシーで判定する版です。

ホスト UI からリボンのコマンドを実行するには `instance.commands.execute(id)` を呼びます。実行できない場合は `policy-denied` または `protected` を送出し、事前に確かめるには `instance.commands.can(id)` を使います。Mac リボンのゴール シーク、統合、小計も、インスタンスを通じて変更を認可してから適用します。

## 利用例: ホスト側のツールバーとメニュー {#host-owned-toolbar}

小さい UI プロファイルから始め、周囲のコントロールをアプリケーション側で管理します。

```ts
import { mount } from '@libraz/formulon-cell'

const instance = await mount(host, {
  workbook,
  ui: { profile: 'minimal' },
  contextMenu: {
    mode: 'host',
    onOpen: ({ cell, selection, permission }) => {
      openCellMenu({
        cell,
        selection,
        canEdit: permission({
          operation: 'valueEdit',
          origin: 'contextMenu',
          effects: [{ kind: 'cells', cells: [cell] }]
        }).allowed
      })
    }
  }
})
```

`host` モードはブラウザと組み込みのメニューを抑止し、現在のセル、選択範囲、権限を問い合わせる関数をアプリケーションへ渡します。ホスト側のメニューからは、`instance.commands.execute()` でコマンドを実行したり、`instance.dialogs.open()` で組み込みダイアログを開いたり、ホストのモーダルを開いたりできます。

組み込みメニューにホストの項目を 1 つ追加する場合は、`mode: 'builtIn'` と `transform` コールバックを使います。

```ts
import type { ContextMenuOptions } from '@libraz/formulon-cell'

const contextMenu: ContextMenuOptions = {
  mode: 'builtIn',
  transform: ({ defaultItems }) => [
    ...defaultItems,
    {
      id: 'host:details',
      label: 'Open details',
      action: ({ cell }) => openDetails(cell)
    }
  ]
}
```

ホスト側に別の操作面がある場合や、コンパクトなビューアーで右クリックメニューを出さない場合は `{ mode: 'disabled' }` を使います。

## 実行時の変更とライフサイクル

ここまでのオプションは、ワークブックを置き換えずにマウント後も変更できます。たとえばユーザーの権限が変わったら `instance.update({ policy: viewerPolicy() })` を呼びます。`update()` の動作は [オプション](/ja/cell/options#runtime-changes) で説明しています。

インスタンスとワークブックを同じビューの所有者で管理し、ビューを外すときに両方を破棄します。

```ts
const instance = await mount(host, { workbook })

function closeView() {
  instance.dispose()
  workbook.dispose()
}
```

非同期のマウントでは `signal` を渡し、早く閉じたビューがマウントを中止できるようにします。詳しくは [インストール](/ja/cell/install#errors-and-cancellation) を参照してください。インスタンスが破棄するワークブックは [インストール](/ja/cell/install#host-sizing) で説明しています。React と Vue のアダプターは、コンポーネントと一緒にインスタンスを破棄します。
