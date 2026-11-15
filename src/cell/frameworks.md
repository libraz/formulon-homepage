---
title: React and Vue adapters
description: Use formulon-cell from React or Vue with the same UI options, host providers, and events as the core package.
---

# React and Vue adapters

`@libraz/formulon-cell-react` and `@libraz/formulon-cell-vue` each export a `Spreadsheet` component, a `SpreadsheetToolbar` component, and four hooks or composables. They mount the same core spreadsheet surface, so the options described in [Options](/cell/options) and [Embedding](/cell/embedding) apply here. The adapters export nothing else: import `Workbook`, the policy helpers, and the types from `@libraz/formulon-cell`, and ribbon pieces from `@libraz/formulon-cell/toolbar`.

## A complete React mount

Import the core stylesheet once in the application. Give the component a height through its parent; the grid fills the available space.

Set `locale` explicitly so the UI dictionary and workbook Excel profile match the host application's language. This setting is separate from `ui.profile`, which chooses the control layout.

```tsx
import '@libraz/formulon-cell/styles.css'
import {
  fixedFormPolicy,
  type ContextMenuOptions,
  type SpreadsheetUiOptions,
  type ViewportConfig,
} from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-react'

// Module constants keep the props stable; structurally equal objects are not re-applied either.
const ui: SpreadsheetUiOptions = {
  profile: 'embedded',
  features: { shortcuts: true, clipboard: true },
}
const policy = fixedFormPolicy(['A1:D21'])
const viewport: ViewportConfig = { mode: 'fixed', range: 'A1:D21', tabNavigation: 'editable' }
const contextMenu: ContextMenuOptions = { mode: 'disabled' }

export function OrderForm() {
  return (
    <div className="cell-frame">
      <Spreadsheet
        ui={ui}
        locale="en"
        policy={policy}
        viewport={viewport}
        contextMenu={contextMenu}
        onReady={(spreadsheet) => console.log('spreadsheet ready', spreadsheet)}
        onChange={(event) => console.log('applied batch', event.applied.length)}
        onCell={(event) => console.log('draft changed', event.at, event.value)}
      />
    </div>
  )
}
```

```css
.cell-frame {
  height: 560px;
  min-height: 0;
}

.cell-frame > * {
  height: 100%;
}
```

`onReady` receives the live `SpreadsheetInstance`. Keep it when an outer button, save action, or host dialog needs to call methods such as `applyChanges()`, `print()`, or `dialogs.open()`. `policy` controls what a user may edit, while `viewport` controls the visible and navigable area; using both is useful for forms embedded in a larger screen.

The component mounts once. Every option prop except `seed` and `signal` is applied to the live instance with `update()` when it changes, so changing `workbook`, `ui`, `toolbar`, `theme`, `locale`, `policy`, `viewport`, `host`, or any other option does not remount. Props are compared structurally: arrays element by element and plain objects key by key, while functions, class instances such as a `Workbook`, DOM nodes, and `AbortSignal` compare by identity. An inline object literal with the same content is therefore not re-applied, but an inline function is a new value on every render. A prop that goes back to `undefined` resets that option to its default.

Each changed key is applied with its own `update()` call, so a key the instance refuses does not hold back the others. A refused change, such as a `locale` the spreadsheet rejects while an edit or dialog is open, is reported through `onError` and the current value stays; see [Language switching](/cell/language-switching#change-language-from-the-host).

## A complete Vue mount

The Vue package exposes the same options as props and the same events as emits.

```vue
<script setup lang="ts">
import '@libraz/formulon-cell/styles.css'
import {
  fixedFormPolicy,
  type CellEvent,
  type ContextMenuOptions,
  type SpreadsheetUiOptions,
  type ViewportConfig,
} from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-vue'

// Constants in setup keep the prop references stable across re-renders.
const ui: SpreadsheetUiOptions = {
  profile: 'embedded',
  features: { shortcuts: true, clipboard: true },
}
const policy = fixedFormPolicy(['A1:D21'])
const viewport: ViewportConfig = { mode: 'fixed', range: 'A1:D21', tabNavigation: 'editable' }
const contextMenu: ContextMenuOptions = { mode: 'disabled' }

function saveDraft(event: CellEvent) {
  console.log('draft changed', event.at, event.value)
}
</script>

<template>
  <div class="cell-frame">
    <Spreadsheet
      :ui="ui"
      locale="en"
      :policy="policy"
      :viewport="viewport"
      :context-menu="contextMenu"
      @cell="saveDraft"
      @change="(event) => console.log(event.status)"
    />
  </div>
</template>

<style>
.cell-frame {
  height: 560px;
  min-height: 0;
}

.cell-frame > * {
  height: 100%;
}
</style>
```

A template ref on the component exposes `{ spreadsheet }`, the mounted instance or `null`. Use it when a parent action must call the imperative API. The `ready` event is the convenient place to store the instance for application state.

## Component options

Both components take one prop per `SpreadsheetOptions` key, so the [option reference](/cell/options#option-reference) is also the prop list. `seed` and `signal` are read when the component mounts; the others follow the update rule above. Typical uses:

| Prop | Typical use |
| --- | --- |
| `workbook` | Mount a workbook loaded or prepared by the host. |
| `ui` | Choose `embedded`, `minimal`, `standard`, or `full`, switch features, and choose a `platform` of `default`, `mac`, or `auto`. |
| `theme` | `paper`, `ink`, `contrast`, or a custom name. |
| `toolbar` | `ribbon()` from `@libraz/formulon-cell/toolbar` to mount the ribbon in the component. See [Ribbon toolbar](/cell/toolbar). |
| `policy`, `viewport` | Create a read-only viewer or restrict edits to form cells; limit the visible area and configure Tab navigation. |
| `contextMenu`, `overlays` | Keep, transform, or hand over the menu; keep menus and dialogs inside a modal or fullscreen root. |
| `locale`, `strings` | Set the UI language and override labels. Use `ui.features.localeSwitcher` for the optional built-in selector. |
| `extensions`, `formulaHints` | Add extensions; describe extra names for formula autocomplete. |
| `host` | Workbook name for the Watch Window, printer profiles, screen capture, and Mac argument help. |
| `spelling`, `autoCorrect`, `customLists`, `showAllNotes` | Proofing services, custom lists, and Show All Notes. |
| `uploadStatus`, `macroRecording` | Drive optional status-bar indicators. |
| `seed`, `signal` | Fill a component-created workbook before the first render; cancel the mount. |

The React component additionally accepts `className`, `style`, `errorFallback`, a `ref` (a `SpreadsheetRef` whose `spreadsheet` is the instance), and `children` (nodes, or a function that receives the live instance). Vue accepts `class`, `style`, an `errorFallback` function, and a default slot that receives `{ spreadsheet }` once it is mounted.

## Events and hooks

React event props and Vue emits cover the same events. A Vue template listens to the camelCase emits in kebab-case, for example `@selection-change`.

| React | Vue | Use it for |
| --- | --- | --- |
| `onReady` | `ready` | Store the mounted instance. |
| `onChange` | `change` | React to an applied batch of user edits or `applyChanges()` writes. |
| `onCell` | `cell` | Mirror a changed cell into draft state or analytics. |
| `onSelectionChange` | `selectionChange` | Update a side panel or field inspector. |
| `onWorkbook` | `workbook` | Refresh host state after a workbook swap. |
| `onLocaleChange` | `localeChange` | Follow the UI locale and strings. |
| `onUpdate` | `update` | Persist an option the user changed, such as the theme (`source: 'user'`). |
| `onRecalc` | `recalc` | Update a save indicator or derived host view. |
| `onError` | `error` | A mount rejection, a refused option change, or an instance `error` event's `error`. |

React hooks and Vue composables connect selection, derived display values, events, and language settings to host controls. The [Hooks and composables guide](/cell/hooks) includes a selection inspector, edit indicators, shared language controls, and refused-change feedback.

The selection state lists every selected range in `ranges`, the active one first, so a host panel can total across disjoint ranges.

## The toolbar component {#toolbar-component}

`SpreadsheetToolbar` mounts the ribbon outside the `Spreadsheet` component; [Ribbon toolbar](/cell/toolbar) covers its props, the inline `toolbar` option, and styling.

## Mount errors and framework fallbacks {#mount-errors-and-framework-fallbacks}

`onError` / `error` runs when an instance cannot be mounted. React renders `errorFallback`, a node or a render function, in place of the grid; Vue calls its `errorFallback` function and renders the VNode it returns. The host can use this to show a mount failure message with a retry control without querying the generated DOM.

```tsx
<Spreadsheet
  onError={(error) => reportMountError(error)}
  errorFallback={(error) => <MountError error={error} />}
/>
```

## Read next

- [Hooks and composables](/cell/hooks) — selection, edit notifications, and shared language controls.
- [Language switching](/cell/language-switching) — the host API, optional selector, formula profile, and rejection behavior.
- [Embedding](/cell/embedding) — vanilla mounting, options, and modal placement.
- [Platform and Mac UI](/cell/platform) — platform selection, Mac ribbon, and argument help.
- [Ribbon toolbar](/cell/toolbar) — `SpreadsheetToolbar`, the inline ribbon, and host hooks.
- [Host integration](/cell/host-integration) — saving, status indicators, printing, and host providers.
- [Internationalization](/cell/i18n) — runtime locale and string overrides.
