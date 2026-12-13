---
title: Extensions
description: Select, replace, and compose optional formulon-cell UI features without taking over the spreadsheet mount.
---

# Extensions

An extension is an object with an `id` and a `setup()` function. The spreadsheet calls `setup()` during mount, and the returned handle is disposed with the spreadsheet. Built-in dialogs and panels are extensions too, which is why the same mechanism can add, replace, or remove them.

Two options work together: `ui` chooses the starting surface with a profile and turns built-in pieces on or off with `ui.features`, and `extensions` mounts additional extension objects. The profiles and the full switch list are in [Options](/cell/options#ui-profile-and-feature-switches). The factories and the extension types are exported from `@libraz/formulon-cell/extensions`.

## Turn built-in features on or off

```ts
import { mount } from '@libraz/formulon-cell'

const instance = await mount(host, {
  ui: {
    profile: 'standard',
    features: { formatDialog: true, contextMenu: false },
  },
})

// A role change can update the running surface.
instance.update({ ui: { profile: 'standard', features: { clipboard: false } } })
```

`update({ ui })` replaces `ui` as a whole, so pass the profile and every switch again rather than only the changed key.

- `resolveSpreadsheetUiOptions(ui)` from `@libraz/formulon-cell/extensions` returns the profile, platform, theme, `print` switch, and feature flags a `ui` value resolves to, for a host panel that shows the current switches.
- `ALL_FEATURE_IDS` lists every feature id.
- `isFeatureDefaultOff(id)` tells whether a switch that is left out means off (`watchWindow`, `slicer`, `viewToolbar`, and `localeSwitcher`) rather than on.

An [interaction policy](/cell/options#interaction-policy) limits what users may do whatever these switches say.

## Add a built-in extension selectively

Each replaceable built-in has a factory. This is useful when the default profile is small but one dialog or panel is needed.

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

Each factory is named after the feature id it provides. The public factories are:

- Navigation and review: `contextMenu`, `findReplace`, `gotoSpecial`, `quickAnalysis`, `watchWindow`, `viewToolbar`.
- Editing and formatting: `clipboard`, `pasteSpecial`, `formatDialog`, `formatPainter`, `borderDraw`, `validation`.
- Workbook authoring: `conditional`, `namedRanges`, `hyperlink`, `commentDialog`, `hoverComment`, `iterative` (calculation options), `pageSetup`.
- Visual objects and summaries: `charts`, `illustrations`, `pivotTableDialog`, `slicer`, `workbookObjects`.
- Host-facing controls: `statusBar`, `wheel`.

`conditionalDialog`, `goToSpecialDialog`, `hyperlinkDialog`, `iterativeDialog`, `namedRangeDialog`, `pageSetupDialog`, and `validationList` are the same factories under longer names. `allBuiltIns()` returns the default-on factories as one array, for a mount that turns every feature off and composes the surface from extensions instead. The formula bar, sheet tabs, language selector, Function Arguments dialog, autocomplete, shortcuts, and error indicators have switches but no factory.

## Write a small host extension

Use a custom extension when an application needs a listener or control that should be mounted and disposed with the spreadsheet.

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

The `setup()` context includes:

- The host element and its chrome elements (`grid`, `formulabar`, `viewbar`, `statusbar`, `canvas`, a polite `a11y` live region).
- The current `workbook`, `i18n`, and `spreadsheet` (the undo `history` and `on('workbook')` for workbook swaps).
- `refreshCells()`, `invalidate()`, and `resolve(id)`, which returns another extension's handle, or `null` when that extension is not loaded.

Rules for using it:

- Read `workbook` from the context each time, because `update({ workbook })` swaps it; an extension that holds a reference rebinds in its `spreadsheet.on('workbook')` listener.
- Return `dispose()` for anything the extension registers.
- A handle may also implement `setStrings()` (called after a locale change) and expose application methods such as `open()`; it is available as `instance.extensions.get(id)`.
- An optional `priority` orders setup (lower runs first, default 50).

## Replace a built-in surface {#replace-a-built-in-surface}

To provide an application-specific implementation, turn the built-in feature off and register an extension using the same id. The host can then keep the rest of the default surface.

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

Keep custom extensions focused on the host's UI. Use the `contextMenu` option when only menu items need to change, and use [Modal and overlay options](/cell/modals) when an existing dialog should own the placement.

`instance.dialogs.open()` decides by the feature id, and a replacement registered under that id counts as the feature being present. For most ids it targets the built-in dialog, which does nothing while the built-in feature is off, so open a replacement through its own handle, `instance.extensions.get(id)`.

Four look for a replacement first:

| Dialog id | Method called on the replacement | Extension id |
| --- | --- | --- |
| `quickAnalysis` | `open()` | `quickAnalysis` |
| `workbookObjects` (also `pivotFieldList`, `activePivotFieldList`, `pivotFieldSettings`, and `pivotOptions`) | `open()`; `openPivotFieldList()`, `openPivotFieldSettings()`, or `openPivotOptions()` for the pivot dialogs | `workbookObjects` |
| `pivotTable` | `open()` | `pivotTableDialog` |
| `chartSettings` | `openSettings(tab)` | `charts` |

## Update and remove extensions

The live instance can add or remove an extension after mount:

```ts
import { findReplace, formatDialog } from '@libraz/formulon-cell/extensions'

const removeFind = instance.extensions.add(findReplace())
instance.extensions.remove('findReplace')
instance.update({ extensions: [formatDialog()] })
```

- `extensions.add()` mounts one more extension and returns a function that removes it; adding an id already in use replaces that extension.
- `extensions.remove(id)` disposes the matching extension and throws `NotFound` when none has that id.
- `extensions.get(id)` returns the handle of a mounted extension, built-in features included, and `extensions.list()` their ids.
- `update({ extensions })` disposes every extension added through `extensions` or `add()` and mounts the new list.

None of them enables or disables a built-in feature; use `update({ ui })` for that.

## Read next

- [API surface](/cell/api#extensions) — the instance members and profiles.
- [Embedding](/cell/embedding) — compose options for a concrete application layout.
- [Theming](/cell/theming) — style the grid and whichever extensions are enabled.
- [Language switching](/cell/language-switching) — use the selector extension or a host-owned locale control.
