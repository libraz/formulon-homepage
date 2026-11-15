---
title: formulon-cell options
description: Choose the visible UI, editable cells, navigation bounds, menus, and overlay root.
---

# Options

`mount(host, options)` takes a `SpreadsheetOptions` object. Its keys are independent: the UI profile, interaction permissions, the visible area, the context menu, floating UI, language, and host services can each be set without the others. Start with a profile and add only the restrictions or host integrations the page needs.

Every key except `seed` and `signal` can be changed after mount with `instance.update(patch)`; see [Change settings after mount](#runtime-changes). The [option reference](#option-reference) at the end of this page lists every key.

## UI profile and feature switches {#ui-profile-and-feature-switches}

`ui.profile` chooses a starting surface:

| Profile | Starting point |
| --- | --- |
| `embedded` | Every built-in feature off, and printing off. Turn individual pieces back on with `ui.features`. |
| `minimal` | Formula bar, status bar, clipboard, keyboard shortcuts, and wheel scrolling. |
| `standard` | Adds sheet tabs, context menu, Find/Replace, format painter, Quick Analysis, charts, and autocomplete, without the authoring dialogs. |
| `full` | Every feature except the opt-in ones listed below. This is the profile used when `ui.profile` is omitted. |

`ui.platform` is resolved independently from `ui.profile`. Use `default` for the default surface, `mac` for an explicit Mac surface, or `auto` for browser detection; iPad and iPhone user agents, including touch-enabled `MacIntel`, resolve to `default`. The platform also sets the grid's screen scale and the defaults of a workbook the mount creates. See [Platform and Mac UI](/cell/platform) for the Mac ribbon, sheet geometry, and limits.

```ts
import { mount } from '@libraz/formulon-cell'

const instance = await mount(host, {
  workbook,
  theme: 'ink',
  ui: {
    profile: 'standard',
    features: {
      sheetTabs: true,
      statusBar: false,
      comments: false,
      charts: false
    }
  }
})
```

`ui.features` takes one on/off switch per built-in feature, named after the feature id. A switch that is set wins over the profile; an omitted switch keeps the profile's value. Three features also have a friendlier name, and two switches control chrome rather than a feature:

| Switch | Effect |
| --- | --- |
| `formulaBar`, `viewToolbar`, `sheetTabs`, `statusBar`, `localeSwitcher`, `workbookObjects`, `contextMenu`, `findReplace`, `formatDialog`, `formatPainter`, `borderDraw`, `conditional`, `iterative`, `namedRanges`, `hyperlink`, `commentDialog`, `fxDialog`, `pasteSpecial`, `quickAnalysis`, `charts`, `illustrations`, `pivotTableDialog`, `validation`, `autocomplete`, `hoverComment`, `clipboard`, `wheel`, `shortcuts`, `watchWindow`, `errorIndicators`, `gotoSpecial`, `pageSetup`, `slicer` | Turns the feature of that id on or off. |
| `conditionalFormatting` | Same as `conditional`. |
| `comments` | Same as `commentDialog`. |
| `pivotTable` | Same as `pivotTableDialog`. |
| `print` | Enables `instance.print()`; on by default except in `embedded`. `print: false` also turns off `pageSetup` unless you set it. |
| `ribbon` | Defaults to `true` except in `embedded`. The ribbon itself is mounted by the `toolbar` option, not by this switch. |

A feature that is not mentioned is on, except four opt-in features that start off in every profile: `watchWindow`, `slicer`, `viewToolbar`, and `localeSwitcher`.

`localeSwitcher` adds the built-in language selector below the formula bar. It is opt-in because many hosts already own a language menu; see [Language switching](/cell/language-switching). `validation` controls input assistance and list dropdowns in cells, while the Data Validation dialog is a page of the Format Cells dialog and therefore needs `formatDialog`.

`resolveSpreadsheetUiOptions(ui)` from `@libraz/formulon-cell/extensions` returns what a `ui` value resolves to: the profile, the platform, the `ribbon` and `print` switches, and every feature flag. A host's settings panel can show that as the current state. `isFeatureDefaultOff(id)` from the same entry tells whether an absent switch means off.

The `theme` option sets the theme (default `paper`; the built-in themes are `paper`, `ink`, and `contrast`); see [Theming](/cell/theming).

::: info When does the ribbon appear?
Only when `toolbar` is set to `ribbon()` from `@libraz/formulon-cell/toolbar`. A mount without `toolbar` has no ribbon, whatever the profile. `update({ toolbar: ribbon() })` adds one later and `update({ toolbar: null })` removes it; see [Ribbon toolbar](/cell/toolbar).
:::

`update({ ui })` keeps the current workbook while re-resolving the profile and platform. Pass the complete UI configuration: `ui` is replaced as a whole, so omitted fields return to their defaults. A platform change closes an open Mac formula palette and discards its suspended draft, re-reads row heights and column widths, and clears the undo history.

<CellEmbedDemo scenario="profiles" />

## Extensions {#extensions}

`extensions` accepts extension objects, including the objects returned by factories such as `findReplace()` from `@libraz/formulon-cell/extensions`. Use it when a host supplies a replacement or an additional surface:

```ts
import { mount } from '@libraz/formulon-cell'
import { findReplace } from '@libraz/formulon-cell/extensions'

const instance = await mount(host, {
  workbook,
  ui: { profile: 'minimal', features: { findReplace: false } },
  extensions: [findReplace()]
})
```

Keep `ui.features` and `extensions` as separate concerns: the first enables or disables built-in features, while the second mounts extension objects. [Extensions](/cell/extensions) lists the factories and the replacement pattern.

## Interaction policy {#interaction-policy}

`policy` controls what a user may do through the grid, keyboard, clipboard, fill handle, context menu, ribbon, and the instance API. It is independent from the visible UI profile. Undo and redo re-check the current policy. `null`, or leaving `policy` out, lifts every restriction.

Use `viewerPolicy()` for a selectable, copyable viewer. It denies every mutation, and print and export stay denied until the host allows them. This example allows export:

```ts
import { viewerPolicy } from '@libraz/formulon-cell'

const policy = {
  ...viewerPolicy(),
  operations: {
    export: true
  }
}
```

Use `fixedFormPolicy()` for a form with declared input cells. Ranges are A1 text: `'B2:B11'` applies on every sheet, and `'Input!B2:B11'` on one sheet. A range object `{ sheet, r0, c0, r1, c1 }` (zero-based, both ends included) is accepted as well.

```ts
import { fixedFormPolicy } from '@libraz/formulon-cell'

const policy = fixedFormPolicy(['B4:C13'])
```

The policy helper accepts a range list, a predicate, or `{ ranges }` / `{ predicate }`. A predicate receives `{ addr, operation, origin }`, where `addr` is a zero-based `{ sheet, row, col }`:

```ts
const policy = fixedFormPolicy(({ addr, operation }) =>
  addr.sheet === 0 &&
  addr.col === 2 &&
  addr.row >= 3 &&
  addr.row <= 12 &&
  operation === 'valueEdit'
)
```

`fixedFormPolicy()` allows value entry, clearing, paste, and fill in the declared cells, plus selection and copy. A custom policy is a plain `InteractionPolicy` object. Once a policy is supplied, any operation it does not allow is denied:

| Field | Meaning |
| --- | --- |
| `operations` | Per-operation `true` / `false`. |
| `defaultOperation` | `'deny'` (default) or `'allow'` for operations not listed in `operations`. |
| `readOnly` | Denies every mutating operation, whatever `operations` says. |
| `editable` | Cells that may change: a range list, a predicate, or `{ ranges }` / `{ predicate }`. Omitted means every cell. |
| `selection`, `copy` | Whether the user may select cells and copy them. |
| `restrict` | A final synchronous check that can deny a request but never grant one the policy already denied. |

The 27 operation names are `valueEdit`, `formulaEdit`, `clear`, `paste`, `fill`, `format`, `insertRows`, `deleteRows`, `insertColumns`, `deleteColumns`, `resizeRows`, `resizeColumns`, `sort`, `merge`, `filter`, `table`, `pivot`, `comment`, `hyperlink`, `validation`, `namedRange`, `sheet`, `object`, `protection`, `pageSetup`, `print`, and `export`. Cut, drag-move, and Insert Copied Cells are decided as the paste and insert they perform.

A cell batch is all or nothing: the first refused cell refuses the whole paste, fill, or `applyChanges()` call, and nothing is written. Call `instance.update({ policy })` when a view changes from editable to read-only. `instance.commands.can()` answers whether something would be allowed now: a command id, `{ kind: 'select' }`, `{ kind: 'copy' }`, or `{ kind: 'edit', operation, sheet?, at }`, which is decided as `applyChanges()` decides a batch over the same cells.

Protection and merged cells remain part of authorization. A write touching a merged range is checked across the merge and committed at its anchor. Composite edits, including multi-area formatting and Clear, are re-authorized when they are executed and again when they are undone or redone, so a policy change can reject a later replay.

::: warning A policy also limits the built-in UI
Under a policy, ribbon commands that are not classified by an operation stay disabled, and `dialogs.open()` throws `policy-denied` for a dialog whose command the policy refuses. A restricted sheet is best shown without the ribbon, or with host-built controls. Host code that writes through the `Workbook` and `Sheet` facade is not gated by the policy.
:::

<CellEmbedDemo scenario="form" />

## Viewport and keyboard navigation {#viewport}

`viewport` decides the visible and selectable area. `{ mode: 'auto' }`, the default, shows the whole sheet. `{ mode: 'fixed', range }` bounds the visible and selectable rectangle to an A1 range, optionally sheet-qualified; it does not remove workbook data:

```ts
const viewport = {
  mode: 'fixed',
  range: 'Input!A1:G31',
  tabNavigation: 'editable'
} as const
```

Both modes take three navigation options:

| `viewport` key | Meaning |
| --- | --- |
| `selectable` | The cells the cursor may move to: a list of A1 ranges, or a predicate that receives `{ addr }` (zero-based `{ sheet, row, col }`), as the `policy.editable` predicate does. A range without a sheet name applies to every sheet; a list constrains only the sheets it names. Tab walks the fixed range, or else the bounding rectangle of the list. |
| `tabNavigation` | `normal` (the default) to follow the grid, or `editable` to move Tab between the cells the active policy lets the user edit. Tab stays inside a fixed range. |
| `tabBoundary` | What Tab does at the last stop: `stop` (the default) keeps focus in the grid, and `leave` lets the browser move focus on. |

In `auto` mode `tabNavigation` and `tabBoundary` take effect only together with `selectable`. `update({ viewport: null })` lifts the limits.

```ts
const viewport = {
  mode: 'auto',
  selectable: ['B2:B11', 'Input!D2:D5'],
  tabBoundary: 'leave'
} as const
```

Arrow keys, Tab, the move after Enter, and movement inside a selection skip hidden rows and columns and step over merged cells. On the `mac` [platform](/cell/platform), Tab moves along a row and Return goes back to the column where the Tab run started. Keys pressed on a control outside the grid stay with that control: the sheet tabs, the status bar, the formula bar buttons, the ribbon, or a task pane docked beside the grid. Tab and the arrow keys there do not move the active cell, Enter reaches the focused button, and `Delete` or a typed character does not change the active cell.

While a formula is being edited in the cell or the formula bar, an arrow key at an operand position (after `=`, an operator, a comma, or an open parenthesis) inserts a reference to the neighboring cell, and further arrow keys move or extend it. Typing into a cell starts in this pointing mode, F2 switches between pointing and editing the text, and Ctrl+Arrow jumps to the edge of the data. Ctrl+Z undoes within the formula being edited and Ctrl+Y or Ctrl+Shift+Z redoes, separately from the sheet's undo history; Cmd works in place of Ctrl. A URL typed into a cell becomes a hyperlink when the entry is committed.

Use `instance.update({ viewport })` to switch a report area or form page after mount. `instance.viewport.scrollTo(ref)` scrolls a cell into view, `instance.viewport.zoomPercent` reads the active sheet's zoom, and `instance.viewport.options` returns the current configuration.

## Context menu {#context-menu}

Choose one of three modes:

```ts
import type { ContextMenuOptions } from '@libraz/formulon-cell'

const noMenu: ContextMenuOptions = { mode: 'disabled' }

const builtInMenu: ContextMenuOptions = {
  mode: 'builtIn',
  items: ['copy', 'cut'],
  transform: ({ defaultItems }) => defaultItems
}

const hostMenu: ContextMenuOptions = {
  mode: 'host',
  onOpen: ({ cell, selection, canExecute }) => {
    openApplicationMenu({ cell, selection, canCopy: canExecute('copy').allowed })
  }
}
```

`builtIn` keeps the package menu and can limit or transform the item snapshot. `host` suppresses the package and browser menu and passes the current cell, selection, and a permission query (`canExecute`, alias `permission`) to the host. `disabled` removes the right-click menu.

An item returned from `transform` has an `id` and optionally `label`, `hint`, `separator`, `children`, `disabled`, `disabledReason`, and `checked`. Give it an `action` callback to open a host dialog or dispatch an application event, or a `command` to submit a cell batch that goes through the active policy. The `items` option is typed with the built-in item IDs, so an editor completes them; prefix custom IDs (for example `host:details`) so they stay distinct from built-ins.

## Overlay placement {#overlay-placement}

Floating menus, tooltips, and built-in dialogs are placed in an overlay portal. Set `overlays.root` when a host modal or fullscreen container owns the presentation boundary:

```ts
const instance = await mount(host, {
  workbook,
  overlays: { root: modalSurface }
})
```

`root` may also be a resolver:

```ts
instance.update({
  overlays: { root: () => document.querySelector<HTMLElement>('.modal-surface')! }
})
```

The root must be an `HTMLElement` in the same document as the mounted host. See [Modals and dialogs](/cell/modals) for native `<dialog>` and fullscreen examples.

## Change settings after mount {#runtime-changes}

`instance.update(patch)` changes options without replacing the instance. Keys present in the patch are replaced, a `null` resets a key to its default, and keys left out keep their values:

```ts
instance.update({ theme: 'ink', locale: 'ja' })
instance.update({ policy: viewerPolicy(), viewport: { mode: 'auto' } })
instance.update({ toolbar: null }) // remove the ribbon
```

Each call emits `update` with the patch's `keys` and `source: 'api'`, also for a key set to the value it already has. When the user changes the theme, the language, Show All Notes, or the AutoCorrect configuration from the UI, `instance.options` follows and `update` fires with `source: 'user'`, so the host can persist the value and pass it to the next mount. `instance.options` holds what was passed to `mount` and `update`, with the changes the user made from the UI. A key left out of `mount`, or reset with `null`, is absent from it and takes its default; this holds for `locale` too. The language in effect is `instance.i18n.locale`, which reads `'en'` when `locale` is absent.

`update({ locale })` throws a `FormulonError` and keeps the current locale when the change is rejected; see [Language switching](/cell/language-switching#change-language-from-the-host). `update({ workbook })` swaps the workbook; see [Install](/cell/install#host-sizing) for ownership. React and Vue adapters call `update()` when a prop changes.

## Spelling, AutoCorrect, and notes {#proofing-and-notes}

These options set the proofing services, the user's custom lists, and one view preference. Each can be changed after mount with `instance.update()`.

### `spelling` {#spelling}

`spelling` is a `SpellingService` that supplies the checker for Review > Spelling. Without it, a short list of common English typos is checked and every word of other languages passes. `SpellingService` is exported.

```ts no-run
interface SpellingService {
  check(word: string, locale: string): boolean
  suggest(word: string, locale: string): readonly string[]
  addWord?(word: string, locale: string): void
}
```

`check` returns `true` when the word is spelled correctly, and `suggest` lists replacements, best first. `locale` is the UI language, such as `'en'`. Japanese is proofed as English, as in the desktop app. `addWord` is optional; it receives the words the user adds, so the host can keep them beyond the session.

### `autoCorrect` {#autocorrect}

`autoCorrect` is plain configuration data with no function-valued fields. The user edits it in AutoCorrect Options (`dialogs.open('autoCorrect')`, or the AutoCorrect button of the Spelling dialog).

```ts no-run
interface AutoCorrectOptions {
  entries?: Record<string, readonly { from: string; to: string }[]>
  exceptions?: Record<string, { firstLetter: readonly string[]; initialCaps: readonly string[] }>
  replaceAsYouType?: boolean
  replaceHyperlinks?: boolean
  correctTwoInitialCapitals?: boolean
  capitalizeSentences?: boolean
  capitalizeDays?: boolean
}
```

| Field | Meaning |
| --- | --- |
| `entries` | Replacement lists by language: typing `from` enters `to`. A language that is not listed keeps its built-in list. |
| `exceptions` | Words the capitalization rules leave alone, by language. `firstLetter` holds abbreviations after whose period a sentence does not start, such as `approx`; `initialCaps` holds words kept with two initial capitals, such as `IDs`. A language that is not listed has none beyond the rules' own. Matching ignores case. |
| `replaceAsYouType` | Replace text as it is typed. Default `true`. |
| `replaceHyperlinks` | Replace internet and network paths with hyperlinks. Default `true`. |
| `correctTwoInitialCapitals` | Correct TWo INitial CApitals. Default `true`. |
| `capitalizeSentences` | Capitalize the first letter of sentences. Default `true`. |
| `capitalizeDays` | Capitalize names of days (English day names, in every language). Default `true`. |

A key of `entries` or `exceptions` is a language (`'ja'`) or a full locale (`'ja-JP'`); the full locale wins over its language. The user's edits are written under the locale `instance.i18n.locale` reports.

A user edit in AutoCorrect Options updates `instance.options.autoCorrect` and emits `update` with `source: 'user'`, the same persistence pattern as `theme`, `locale`, and `showAllNotes`. Keep the value from `instance.options` to restore it on the next mount.

::: info Differs from desktop Excel
AutoCorrect ships only the desktop's generic symbol replacements (`(c)`, `(e)`, `(r)`, `(tm)`, `...`) and the two Japanese greeting corrections. The desktop's full word lists are not bundled; supply them through `autoCorrect.entries`.
:::

### `customLists` {#customlists}

`customLists` is the user's custom lists, each a `readonly string[]` of entries in order: `[['S', 'M', 'L']]`. Custom-list sorting and AutoFill follow them after the locale's built-in day and month lists. A list the user adds or deletes in the Custom Lists dialog updates `instance.options.customLists` and emits `update` with `source: 'user'`; the built-in lists are never part of the value. Keep the value from `instance.options` to restore it on the next mount.

### `showAllNotes` {#showallnotes}

`showAllNotes` sets Review > Show All Notes: every note is drawn, whatever each note's own Show/Hide state. Default `false`. It is a view preference of the spreadsheet, so the workbook and its saved file do not change; Show/Hide Note on a single cell is still saved with the workbook. When the user toggles it from the UI, `instance.options.showAllNotes` follows and `update` is emitted with `source: 'user'`; a change made through `update()` reports `source: 'api'`.

## Host providers {#host}

`host` groups the callbacks and data the spreadsheet asks the host for. `update({ host })` replaces the whole set; function providers are read when they are called, so a replacement takes effect at once.

| Field | Use it for | Details |
| --- | --- | --- |
| `workbookName` | `() => string \| null`: the file name or title the Watch Window shows. | [Host integration](/cell/host-integration#live-workbook-name) |
| `printerProfiles`, `printerProfileId` | Printable areas for the print and PDF flow, and the active profile. | [Host integration](/cell/host-integration#printer-profiles) |
| `refreshPrinterProfiles` | Re-reads the printer list; called by `instance.refreshPrinterProfiles()`. | [Host integration](/cell/host-integration#printer-profiles) |
| `captureScreenClip` | Insert > Screenshot > Screen Clipping in a native shell; called by `instance.captureScreenClip()`. | [Host integration](/cell/host-integration#native-screen-capture) |
| `functionArgumentHelp` | Per-argument help in the Mac formula palette. | [Platform and Mac UI](/cell/platform#function-arguments-palette) |

## Option reference {#option-reference}

| Option | Type and default | Details |
| --- | --- | --- |
| `workbook` | `Workbook`. Omitted, the instance creates a workbook and disposes it with itself; a workbook passed in stays the caller's. | [Install](/cell/install#host-sizing) |
| `seed` | `(workbook) => void`, run once on the workbook the instance creates, before the first render. Mount only; not allowed together with `workbook`. | [Custom cells and formula hints](/cell/custom-cells#seed-a-new-workbook) |
| `ui` | `SpreadsheetUiOptions`: `profile` (default `full`), `platform` (default `default`), and `features`. | [UI profile and feature switches](#ui-profile-and-feature-switches) |
| `policy` | `InteractionPolicy` or `null`. Default: no restriction. | [Interaction policy](#interaction-policy) |
| `viewport` | `ViewportConfig`: `{ mode: 'auto' }` or `{ mode: 'fixed', range }`, each with `selectable`, `tabNavigation`, and `tabBoundary`. Default `{ mode: 'auto' }`. | [Viewport and keyboard navigation](#viewport) |
| `contextMenu` | `ContextMenuOptions`: `disabled`, `builtIn`, or `host`. Default: the built-in menu. | [Context menu](#context-menu) |
| `overlays` | `OverlayOptions`: `root`, an element or a resolver. Default: the portal follows the host. | [Overlay placement](#overlay-placement) |
| `toolbar` | `ribbon()` from `@libraz/formulon-cell/toolbar`, or `null`. Default: no ribbon. | [Ribbon toolbar](/cell/toolbar) |
| `theme` | `paper`, `ink`, `contrast`, or a custom name. Default `paper`. | [Theming](/cell/theming) |
| `locale` | A built-in locale id or a BCP 47 tag. Default `en`. Sets the UI language and the workbook's calculation profile. | [Language switching](/cell/language-switching) |
| `strings` | `DeepPartial<Strings>`: label overrides on top of the locale's strings. | [Internationalization](/cell/i18n) |
| `extensions` | Extension objects, nested arrays allowed. | [Extensions](/cell/extensions) |
| `formulaHints` | `{ name, args?, description? }` entries that autocomplete and the argument helper show. A hint does not add a worksheet function; the calculator never calls it. | [Custom cells and formula hints](/cell/custom-cells#formula-hints) |
| `spelling` | `SpellingService`. Default: a short list of common English typos. | [`spelling`](#spelling) |
| `autoCorrect` | `AutoCorrectOptions`. Default: the desktop's symbol replacements. | [`autoCorrect`](#autocorrect) |
| `host` | `HostProviders`: workbook name, printer profiles, screen capture, and argument help. | [Host providers](#host) |
| `uploadStatus` | `'saved'`, `'saving'`, `'error'`, or `null`. Default: no indicator. | [Host integration](/cell/host-integration#status-bar) |
| `macroRecording` | `true`, `false`, or `null`. Default: no indicator. | [Host integration](/cell/host-integration#status-bar) |
| `customLists` | `readonly (readonly string[])[]`: the user's custom lists. Default: none. | [`customLists`](#customlists) |
| `showAllNotes` | `boolean`. Default `false`. | [`showAllNotes`](#showallnotes) |
| `signal` | `AbortSignal` that cancels the mount; an aborted signal rejects with its reason. Mount only. | [Install](/cell/install#errors-and-cancellation) |

`SpreadsheetOptions` in the package declarations is the complete type; `SpreadsheetPatch` is the shape `update()` takes.
