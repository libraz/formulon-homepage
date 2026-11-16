---
title: フックとコンポーザブル
description: formulon-cell の選択範囲、状態、イベント、ラベルを React / Vue の UI へ接続します。
---

# フックとコンポーザブル

React と Vue のアダプターは、スプレッドシートの周囲の UI 向けに同じ 4 つの購読方法を提供します。

<div class="wide-table cell-hook-table">

| 用途 | React | Vue |
| --- | --- | --- |
| アクティブセルや範囲を表示する | `useSelection(spreadsheet)` | `useSelection(spreadsheetRef)` |
| ホストのパネル用に値を計算する | `useSpreadsheet(spreadsheet, selector)` | `useSpreadsheet(spreadsheetRef, selector)` |
| 現在のロケールとラベルに追従する | `useI18n(spreadsheet)` | `useI18n(spreadsheetRef)` |
| スプレッドシートのイベントに反応する | `useSpreadsheetEvent(spreadsheet, event, handler)` | `useSpreadsheetEvent(spreadsheetRef, event, handler)` |

</div>

これらのフックは、アダプターがマウントしたインスタンスを購読します。マウント中は、React では `null` を渡します。Vue では `SpreadsheetInstance | null` の ref、getter、値のいずれかを渡します。インスタンスの準備ができるまで、React のフックは `null` を返し、Vue のコンポーザブルは `null` を持つ shallow ref を返します。どちらもインスタンスが変わったり破棄されたりすると購読を切り替えます。

フックは状態とイベントを観察するだけで、スプレッドシートを所有せず、`dispose()` も呼びません。`<Spreadsheet>` アダプターは、コンポーネントがツリーから外れるときにインスタンスを破棄します。ホストが `mount()` を呼んだ場合は、ホストがそのインスタンスを所有し、ビューの終了時に破棄する必要があります。

<CellEmbedDemo scenario="host-sync" />

## React: 選択範囲インスペクターと編集状態

この例では、スプレッドシートとホスト側のインスペクターを同じコンポーネントに置き、4 つのフックをすべて使います。

- `useSelection` はアクティブセルと選択中の範囲を返します。
- `useSpreadsheet` はアクティブシートの名前を計算します。
- `useI18n` はインスペクターで使うロケールとステータスバーのラベルを返します。
- `useSpreadsheetEvent` は、`change` が適用された後にインスペクターを更新します。

```tsx
import { useState } from 'react'
import { formatA1Cell, type SpreadsheetInstance, type SpreadsheetUiOptions } from '@libraz/formulon-cell'
import {
  Spreadsheet,
  useI18n,
  useSelection,
  useSpreadsheet,
  useSpreadsheetEvent,
} from '@libraz/formulon-cell-react'
import '@libraz/formulon-cell/styles.css'

// モジュール定数にすると、インスペクターが再描画されてもプロパティが安定します。
const ui: SpreadsheetUiOptions = { profile: 'embedded', features: { shortcuts: true, clipboard: true } }

export function SheetWithInspector() {
  const [spreadsheet, setSpreadsheet] = useState<SpreadsheetInstance | null>(null)
  const [lastEdit, setLastEdit] = useState<string | null>(null)
  const [mountError, setMountError] = useState<string | null>(null)

  // フックは描画の分岐より前に置きます。spreadsheet が null の間も動作します。
  const selection = useSelection(spreadsheet)
  const sheetName = useSpreadsheet(spreadsheet, (s) =>
    s.workbook.sheet(s.selection.get().sheet).name,
  )
  const i18n = useI18n(spreadsheet)
  useSpreadsheetEvent(spreadsheet, 'change', (event) => {
    if (event.status !== 'applied') return
    const label = i18n?.strings.statusBar.cells ?? 'cells'
    setLastEdit(`${event.applied.length} ${label} (${event.origin})`)
  })

  const cellCount = (selection?.ranges ?? []).reduce(
    (sum, r) => sum + (r.lastRow - r.firstRow + 1) * (r.lastCol - r.firstCol + 1),
    0,
  )

  return (
    <section className="sheet-layout">
      <div className="sheet-host">
        <Spreadsheet
          ui={ui}
          locale="en"
          onReady={setSpreadsheet}
          onError={(error) => setMountError(error instanceof Error ? error.message : String(error))}
          style={{ width: '100%', height: 420 }}
        />
      </div>
      <aside className="sheet-inspector" aria-live="polite">
        {spreadsheet && selection && i18n ? (
          <>
            <strong>{i18n.strings.statusBar.ready}</strong>
            <label>
              Language
              <select
                value={i18n.locale}
                onChange={(event) => {
                  try {
                    spreadsheet.update({ locale: event.target.value })
                  } catch {
                    // 言語は変わっていません。select は i18n.locale から再描画されます。
                  }
                }}
              >
                <option value="en">English</option>
                <option value="ja">日本語</option>
              </select>
            </label>
            <span>Active cell: {sheetName}!{formatA1Cell(selection.active.row, selection.active.col)}</span>
            <span>Selected: {cellCount} cells</span>
            <span>{lastEdit ?? 'No applied edit yet'}</span>
          </>
        ) : !mountError ? (
          <span>Loading spreadsheet…</span>
        ) : null}
        {mountError && <span role="alert">{mountError}</span>}
      </aside>
    </section>
  )
}
```

スプレッドシートのホストには実際の高さを与えてください。読み込んだコアのスタイルシートがグリッドのスタイルを、ホストのレイアウトがアダプターの描画領域を提供します。

```css
.sheet-layout {
  display: grid;
  gap: 12px;
  min-width: 0;
}

.sheet-host {
  min-height: 320px;
  height: 420px;
}

.sheet-inspector {
  display: flex;
  gap: 12px;
  flex-wrap: wrap;
}
```

フックは `onReady` が呼ばれる前も、条件分岐なしで呼び出します。インスペクターの内容が変わってもスプレッドシートのコンポーネントはマウントしたままにし、インスタンスの準備ができた後に `<Spreadsheet>` 要素を置き換えるのではなく、インスペクターの中身を条件付きで描画してください。

上の件数は `selection.ranges` のすべての矩形を合計するため、離れた範囲の選択（`Ctrl` または `Cmd` を押しながらドラッグして範囲を追加）も全体が数えられます。`selection.range` はアクティブセルを含む矩形です。

## Vue: 同じインスペクターを SFC で作る

Vue のコンポーザブルには ref そのものを渡します。すべてのコンポーザブルに `spreadsheet.value` ではなく `spreadsheet` を渡してください。コンポーザブルは ref を監視し、アダプターの準備ができたときや新しいインスタンスに置き換わったときに購読を差し替えます。各コンポーザブルは shallow ref を返します。

```vue
<script setup lang="ts">
import { computed, ref, shallowRef } from 'vue'
import { formatA1Cell, type SpreadsheetInstance, type SpreadsheetUiOptions } from '@libraz/formulon-cell'
import {
  Spreadsheet,
  useI18n,
  useSelection,
  useSpreadsheet,
  useSpreadsheetEvent,
} from '@libraz/formulon-cell-vue'
import '@libraz/formulon-cell/styles.css'

const ui: SpreadsheetUiOptions = { profile: 'embedded', features: { shortcuts: true, clipboard: true } }
const spreadsheet = shallowRef<SpreadsheetInstance | null>(null)
const lastEdit = ref<string | null>(null)
const mountError = ref<string | null>(null)

const selection = useSelection(spreadsheet)
const sheetName = useSpreadsheet(spreadsheet, (s) => s.workbook.sheet(s.selection.get().sheet).name)
const i18n = useI18n(spreadsheet)
useSpreadsheetEvent(spreadsheet, 'change', (event) => {
  if (event.status !== 'applied') return
  const label = i18n.value?.strings.statusBar.cells ?? 'cells'
  lastEdit.value = `${event.applied.length} ${label} (${event.origin})`
})

const activeCell = computed(() =>
  selection.value
    ? `${sheetName.value}!${formatA1Cell(selection.value.active.row, selection.value.active.col)}`
    : '',
)
const cellCount = computed(() =>
  (selection.value?.ranges ?? []).reduce(
    (sum, r) => sum + (r.lastRow - r.firstRow + 1) * (r.lastCol - r.firstCol + 1),
    0,
  ),
)

const onError = (error: unknown) => {
  mountError.value = error instanceof Error ? error.message : String(error)
}
const changeLocale = (event: Event) => {
  try {
    spreadsheet.value?.update({ locale: (event.target as HTMLSelectElement).value })
  } catch {
    // 言語は変わっていません。
  }
}
</script>

<template>
  <section class="sheet-layout">
    <div class="sheet-host">
      <Spreadsheet
        :ui="ui"
        locale="en"
        style="width: 100%; height: 420px"
        @ready="spreadsheet = $event"
        @error="onError"
      />
    </div>
    <aside class="sheet-inspector" aria-live="polite">
      <template v-if="spreadsheet && i18n">
        <strong>{{ i18n.strings.statusBar.ready }}</strong>
        <label>
          Language
          <select :value="i18n.locale" @change="changeLocale">
            <option value="en">English</option>
            <option value="ja">日本語</option>
          </select>
        </label>
        <span>Active cell: {{ activeCell }}</span>
        <span>Selected: {{ cellCount }} cells</span>
        <span>{{ lastEdit ?? 'No applied edit yet' }}</span>
      </template>
      <span v-else-if="!mountError">Loading spreadsheet…</span>
      <span v-if="mountError" role="alert">{{ mountError }}</span>
    </aside>
  </section>
</template>

<style scoped>
.sheet-layout {
  display: grid;
  gap: 12px;
  min-width: 0;
}

.sheet-host {
  min-height: 320px;
  height: 420px;
}

.sheet-inspector {
  display: flex;
  gap: 12px;
  flex-wrap: wrap;
}
</style>
```

Vue のテンプレートでは、`@selection-change` や `@locale-change` のように、コンポーネントのイベントをケバブケースで書きます。`useSpreadsheetEvent` に渡すイベント名はインスタンスのイベント名で、`change`、`cell`、`workbook`、`recalc`、`update`、`error` のいずれかです。ペイロードは次のとおりです。`change` は `ChangeBatchResult` に `origin` を加えたもの、`cell` は `{ sheet, at, value, origin }` で数式は含まず、`workbook` は `{ workbook }`、`recalc` は `{ cells }`、`update` は `{ keys, source }`、`error` は `{ error, source }` です。`selection.on('change')`、`useSelection`、`selectionChange` イベントは `SelectionState`（`{ sheet, active, range, ranges }`）を返します。

## ユースケース: 拒否された変更を表示する

`useSpreadsheetEvent(spreadsheet, 'change', handler)` は、適用されたバッチに追従します。ポリシーやシートの保護が拒否した変更は、適用された書き込みにはなりません。ユーザーがグリッドで行った編集が拒否された場合は、スプレッドシート自身が UI の言語で理由を表示します。ホストが行う書き込みでは、`applyChanges()` が `ChangeBatchResult` を返します。`status` は `'refused'` で、何も書き込まれず、判定の決め手になった拒否が `rejections` に入ります。

React では、その結果を書き込みを行ったホストのコントロールの横に表示できます。事前に `commands.can()` で確かめ、書き込みが拒否される場合はコントロールを無効にできます。

```tsx
import { useState } from 'react'
import type { SpreadsheetInstance } from '@libraz/formulon-cell'
import { useSelection } from '@libraz/formulon-cell-react'

export function ApproveButton({ spreadsheet }: { spreadsheet: SpreadsheetInstance | null }) {
  const [message, setMessage] = useState<string | null>(null)
  // 選択範囲が変わるたびに再描画し、下の権限の確認を最新に保ちます。
  useSelection(spreadsheet)
  const allowed =
    spreadsheet?.commands.can({ kind: 'edit', operation: 'valueEdit', at: 'E2' }) ?? false

  const approve = () => {
    if (!spreadsheet) return
    const result = spreadsheet.applyChanges([{ at: 'E2', input: 'Approved' }], { history: 'record' })
    const first = result.rejections[0]
    setMessage(result.status === 'refused' ? `${first?.code}: ${first?.reason}` : null)
  }

  return (
    <>
      <button disabled={!allowed} onClick={approve}>Approve</button>
      {message && <p role="alert">{message}</p>}
    </>
  )
}
```

`commands.can()` の答えはポリシー、保護、選択範囲によって変わるため、`update`、`change`、選択範囲の変更の後には確かめ直してください。拒否の `reason` は `code` と対になる英語の文字列です。組み込みの拒否には `reasonKey` も付いており、ホストはこの固定のキーで理由を翻訳できます。ホストが指定した理由には付きません。スプレッドシート自身の UI はローカライズした理由を表示します。

## ユースケース: ホスト側のコントロールをローカライズする

ホスト側のパネルを UI の言語やラベルの上書きに追従させるには `useI18n` を使います。返される文字列はスプレッドシートの UI と同じ辞書なので、ロケールの購読を別に持たなくても、ホストのコントロールで現在のロケールを共有できます。`update({ locale })` は変更が拒否されると例外を送出し、現在のロケールを保ちます。一連の流れは [言語を切り替える](/ja/cell/language-switching) にあります。

```tsx
const i18n = useI18n(spreadsheet)

return (
  <label>
    {i18n?.locale === 'ja' ? '言語' : 'Language'}
    <select
      disabled={!spreadsheet}
      value={i18n?.locale ?? 'en'}
      onChange={(event) => {
        try {
          spreadsheet?.update({ locale: event.target.value })
        } catch {
          showLanguageError()
        }
      }}
    >
      <option value="en">English</option>
      <option value="ja">日本語</option>
    </select>
    <span>{i18n?.strings.statusBar.ready}</span>
  </label>
)
```

インスタンスの準備ができるまで、React の結果は `null`、Vue の ref も `null` を持ちます。テンプレートや computed では入れ子のラベルを参照する前に確認し、上の例のように、ロケールに結び付いたコントロールは準備ができるまで無効にしてください。

## ユースケース: スプレッドシートの状態からホスト表示を導出する

パネルにインスタンス全体ではなく小さな計算値だけが必要な場合は `useSpreadsheet` を使います。セレクターはインスタンスを受け取り、変更の適用、セルの変更、ワークブックの差し替え、再計算、オプションの更新、選択範囲の変更、ロケールの変更のたびに再実行されます。インスタンスがない間、結果は `null` です。

```tsx
const activeSheet = useSpreadsheet(spreadsheet, (s) => s.selection.get().sheet)
const zoom = useSpreadsheet(spreadsheet, (s) => s.viewport.zoomPercent)
const canUndo = useSpreadsheet(spreadsheet, (s) => s.history.canUndo)
```

パネルが描画するものだけを選んでください。ワークブックの操作は `SpreadsheetInstance` で行い、フックはリアクティブな表示値に使います。

## どの購読方法を使うか

処理に合う最も狭い範囲を使います。

<DiagramLayers
  label="購読の持ち主は 4 つあります。コンポーネントの状態にはフック、コンポーネント内の副作用には useSpreadsheetEvent、マウント境界には onReady、onError、アダプターのイベントプロパティ、コンポーネントの外のサービスには instance.on を使います。"
  caption="イベントの種類ではなく、処理が置かれる場所で持ち主を選びます。"
  :layers="[
  { title: 'コンポーネントの中', nodes: [
    { label: '状態から再描画する', note: 'useSelection、useSpreadsheet、useI18n' },
    { label: 'コンポーネント内の副作用', note: 'useSpreadsheetEvent' }
  ] },
  { title: 'マウント境界と外側', nodes: [
    { label: 'マウント境界', note: 'onReady、onError、アダプターのイベントプロパティ' },
    { label: 'コンポーネント外のサービス', note: 'instance.on()、selection.on()、i18n.on()。解除関数を保持する', tone: 'alt' }
  ] }
]" />

- ホストのコンポーネントを現在のスプレッドシートの状態から再描画する場合は、`useSelection`、`useSpreadsheet`、`useI18n` を使います。
- 適用された編集の件数や再計算の通知など、コンポーネント内の副作用を起こす特定のイベントには `useSpreadsheetEvent` を使います。
- マウント境界の小さなコールバックには、`onReady`、`onError`、アダプターのイベントプロパティを使います。Vue のテンプレートでは、アダプターのケバブケースのイベント名を使います。
- React や Vue のコンポーネントの外にあるサービスやホストのコントローラーでは、`instance.on(event, listener)`、`instance.selection.on('change', listener)`、`instance.i18n.on('change', listener)` を使います。返された解除関数を保持し、サービスの停止時に呼んでください。

2 つの独立した利用者が必要とする場合を除き、同じイベントをフックとアダプターのプロパティの両方で受け取らないでください。フックは、コンポーネントのスコープが終わったときやインスタンスが変わったときに自分の購読を解除します。所有者側の `instance.dispose()` の呼び出しを代わりに行うことはありません。

コンポーネントの外では、観察をやめるときに解除関数を呼びます。

```ts
const offSelection = instance.selection.on('change', (state) => {
  console.log('selection changed', state.range)
})

function stopWatching() {
  offSelection()
}
```

ビューがスプレッドシートのインスタンスを置き換える場合は、所有者側のインスタンスの参照も同時に更新します。React のフックは新しいオブジェクトで購読し直し、Vue のコンポーザブルは ref を監視して、古い購読を解除してから新しい購読を付けます。

購読は観察する側が所有します。マウントした側はインスタンスを破棄し、呼び出し側が渡したワークブックは別に管理します。[埋め込みと後始末](./embedding) を参照してください。

関連: [React / Vue の設定](./frameworks)、[ホスト統合](./host-integration)、[ローカライズ](./i18n)。
