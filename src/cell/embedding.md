---
title: Embedding formulon-cell
description: Embed the spreadsheet UI with host-owned policies, commands, and lifecycle.
---

# Embedding guide

The core API separates the spreadsheet surface from the surrounding application. The host, or embedding application, chooses the visible UI, the cells that may be edited, the placement of floating UI, and the lifecycle of the workbook. Choose `ui.platform` independently from `ui.profile`; [Platform and Mac UI](/cell/platform) describes the Mac ribbon and its supported dialogs.

Before mounting, import the package stylesheet and give the host a height. See [Install](/cell/install) for the CSS import, sizing example, and disposal contract.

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

Cells and ranges in these options are A1 text, such as `'B2'`, `'B2:D20'`, or the sheet-qualified `'Input!B2:D20'`. Where an option or event reports a cell as an object, it is zero-based: a cell is `{ row, col }` with a separate `sheet` index.

## Use case: report viewer

For a report page, keep the grid compact and make every mutation unavailable:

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

`viewerPolicy()` keeps selection and copying available while blocking editing. The host can still provide its own export or navigation buttons around the grid.

`Workbook.load(bytes, { locale, platform })` opens the file under the profile the mount uses; pass the mount's `locale` and `ui.platform` when the host sets them.

<CellEmbedDemo scenario="viewer" />

## Use case: fixed-input form

For a form, declare the input cells and guide Tab through them:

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

// Host-owned prefill through the facade. The policy does not gate it.
workbook.sheet(0).setValue('B3', 'Ada Lovelace')
```

Tab and Shift+Tab move through the declared cells. The `embedded` profile shows only the grid, so `tabBoundary` defaults to `'leave'`: Tab past the last cell, and Shift+Tab before the first, move on to the page, and `F6`, with no other region to move to, is left to the page. Set `tabBoundary: 'stop'` to keep Tab in the cells. A grid embedded in a form needs a viewport range or selectable cells, as here, for Tab to have an edge to leave from. See [Viewport and keyboard navigation](/cell/options#viewport).

`fixedFormPolicy()` accepts a range list, an `EditableCells` predicate, or an object containing `ranges` or `predicate`. The helper allows value entry, clearing, paste, and fill in the declared cells. Use an explicit `InteractionPolicy` when the form needs a different set of operations; [Options](/cell/options#interaction-policy) lists the fields and explains how a policy also limits the built-in UI.

<CellEmbedDemo scenario="form" />

## Host-owned updates and user commands {#host-owned-updates-and-user-commands}

Two write paths reach the same workbook, and they differ in who authorizes them.

The `Workbook` and `Sheet` facade (`instance.workbook.sheet(ref).setValue(...)`, `workbook.batch(fn)`, `Sheet.importCsv()`) is host code. Neither the interaction policy nor sheet protection gates it, so it suits prefilled values, server refreshes, and imports the host has already authorized. On a mounted workbook, a facade write lands in the instance's undo history, and `workbook.batch(fn)` makes several writes one operation with one recalculation.

`instance.applyChanges(changes, { history })` writes the way a user edit does: the interaction policy and sheet protection decide the batch in every history mode, all or nothing. A refused change writes nothing and is reported in `rejections`; nothing throws for it. `history: 'record'` makes the batch one undo step, and `'reset'` clears the undo history afterwards. Each change names a cell as A1 text (sheet-qualified, or on `sheet`, the active sheet when omitted) or a `{ row, col }` address, and carries either `input` text or a `value` with an optional `formula`:

```ts
const result = instance.applyChanges(
  [{ at: 'C5', input: 'Approved' }],
  { history: 'record', origin: 'host:server-refresh' }
)

if (result.status === 'refused') showUpdateError(result.rejections)
```

`origin` is an interaction origin or any `host:`-prefixed label; it is reported on the `change` and `cell` events. `instance.importCsv(text, { at })` is the policy-checked counterpart of `Sheet.importCsv()`.

To run a ribbon command from host UI, call `instance.commands.execute(id)`; it throws `policy-denied` or `protected` when the command may not run, and `instance.commands.can(id)` asks first. The Mac ribbon actions for Goal Seek, Consolidate, and Subtotal authorize their changes through the instance before applying them.

## Use case: host-owned toolbar and menu {#host-owned-toolbar}

Start with a small UI profile and let the application own the surrounding controls:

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

The `host` context-menu mode suppresses the browser and built-in menu and hands the current cell, selection, and permission query to the application. A host menu can run a command with `instance.commands.execute()`, open a built-in dialog with `instance.dialogs.open()`, or open a host modal.

For a built-in menu with one host action, use `mode: 'builtIn'` and a `transform` callback to change the current item snapshot:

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

Use `{ mode: 'disabled' }` when the host supplies another interaction surface or when a compact viewer should have no right-click menu.

## Runtime changes and lifecycle

Every option above can change after mount without replacing the workbook, for example `instance.update({ policy: viewerPolicy() })` when a user's role changes. [Options](/cell/options#runtime-changes) describes `update()`.

Keep the instance and the workbook under the same view owner and dispose both when the view is removed:

```ts
const instance = await mount(host, { workbook })

function closeView() {
  instance.dispose()
  workbook.dispose()
}
```

For asynchronous mounts, pass a `signal` so a view that closes early cancels the mount; see [Install](/cell/install#errors-and-cancellation). [Install](/cell/install#host-sizing) explains which workbook the instance disposes for you; React and Vue adapters dispose the instance with the component.
