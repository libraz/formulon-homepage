---
title: formulon-cell platforms
description: Choose the default or Mac spreadsheet surface and connect Mac-only UI to a host application.
---

# Platform and Mac UI

The spreadsheet platform is selected with `ui.platform`. It is independent of `ui.profile`: the profile chooses the feature surface, while the platform chooses platform-specific interaction details and ribbon layout.

| Value | Behavior |
| --- | --- |
| `default` | Use the default spreadsheet surface. This is the default when `platform` is omitted. |
| `mac` | Opt in explicitly to the Mac ribbon and Mac interaction surface. |
| `auto` | Resolve from the browser platform. iPad and iPhone user agents, including touch-enabled `MacIntel`, fall back to `default`. |

Use the resolver when the host needs the result before mounting:

```ts
import {
  mount,
  resolveSpreadsheetPlatform,
  type SpreadsheetPlatform,
} from '@libraz/formulon-cell'

const requested: SpreadsheetPlatform = 'auto'
const resolved = resolveSpreadsheetPlatform(requested)
const instance = await mount(host, {
  ui: { profile: 'full', platform: requested },
})

console.log(resolved) // 'mac' or 'default'
```

`ui.platform` does not change the selected `ui.profile`. For example, `{ profile: 'embedded', platform: 'mac' }` keeps an embedded surface while opting into the Mac platform behavior. A host can change both values after mount:

```ts
instance.update({ ui: { profile: 'full', platform: 'mac' } })
```

`update({ ui })` does not replace the workbook. Pass the complete desired UI configuration, because `ui` is replaced as a whole and omitted fields return to their defaults. Changing away from Mac closes an open formula palette and discards its suspended draft. See [Options](/cell/options#ui-profile-and-feature-switches) for the profile and feature switches.

## Sheet geometry and render scale {#sheet-geometry}

### Grid scale {#grid-scale}

The platform also decides how the grid is sized. The grid is laid out at a screen scale that multiplies the sheet zoom: 1 on `default`, 0.75 on `mac` (one point per screen pixel).

- Column widths and row heights snap to whole screen pixels.
- A row can be at most 409.5 pt tall.
- The row-header column is 32 px wide on `default` and 23 px on `mac`.
- The cell editor, charts, pictures, and shapes are placed at the same scale.
- `--fc-cell-text-size` sets the cell text size and defaults to `--fc-text-cell`; see [Theming](/cell/theming#public-grid-tokens).

### Workbook sizes {#workbook-sizes}

A workbook created by the mount follows the platform. A Mac workbook comes from the engine's Mac profile (font, default row height, base column width); a `default` workbook states the locale font and the Windows default row height. Create the same workbook yourself with `Workbook.createDefault({ locale, platform })`, where `platform` is `default` or `mac`.

A workbook you pass in or load keeps the sizes stored in the file (pass the mount's `locale` and `platform` to `Workbook.load()` to open the file under the same profile), and the mount applies the platform's column-width model to it: Mac column widths follow the Mac digit-width rule, so the same stored width can differ in pixels between the two platforms.

A sheet may be named `History` on the `mac` platform; on `default` the name is reserved.

### Row heights {#row-heights}

A sheet that states no default row height is laid out at the engine's default for the profile: the Normal font's row height, 15 pt (20 px) for English and 18.75 pt (25 px) for Japanese on the `default` platform. On `mac`, unless the file pins its stated default, a Normal font in the built-in height table keeps its Mac height, and any other Normal font takes the engine's default row height. A sheet that hides rows by default shows them at another sheet's default height, or at 20 px (`default`) or 20 pt (`mac`) when no other sheet has one.

A row without an explicit height grows to fit the largest font size in it, so a larger font does not clip and a smaller one leaves no extra space. The height follows font changes, including those made in the workbook, and is used for layout, painting, and hit-testing. A height stored in the file or set by the user is kept as is.

### Platform changes {#platform-changes}

`update({ ui })` re-reads row heights and column widths when the platform changes and clears the undo history, because recorded sizes were computed under the previous platform. A change that keeps the platform, and a theme change, keep sizes and history.

## Mac ribbon

### Ribbon and Draw tab {#mac-draw-tab}

The Mac platform supplies its own ribbon tabs, shortcuts, and dialog routes. The Home tab follows the desktop Mac layout: Cut, Copy, and Format Painter are icon-and-text rows, and Insert, Delete, and Format are large tiles. The cell context menu is drawn as a Mac menu with Mac wording. [Ribbon toolbar](/cell/toolbar#platform-differences) covers the Mac tab set, `mac.` command IDs, and the `excel365Mac` ribbon model for a separate toolbar.

The built-in Mac ribbon is available through `ui.platform: 'mac'`. Its Draw tab exposes black and red pens, a pencil, a highlighter, an eraser, and trackpad controls. Ink is stored in the mounted session illustration layer, with at most 2,000 points per stroke; it is not written to workbook data or persisted in an `.xlsx` file. The active policy still authorizes the affected cells before a stroke is committed.

### Focus Cell {#mac-focus-cell}

View > Focus Cell on the Mac ribbon is a menu of Focus Cell, Focus Cell Color, and Show Auto-Highlight.

- Focus Cell, checked while on, bands the active cell's row and column across the sheet in light green. The selection is left out of the band, the row and column headers are not banded, and a cell with a fill of its own keeps its fill.
- Show Auto-Highlight is on by default: when Enter in Find lands on a hit, the hit's row and column are banded the same way until the selection changes other than by a Find hit or the Find box closes.
- Both are view settings of the spreadsheet and are not saved with the workbook.
- Focus Cell Color is unavailable.

### Sheet View {#mac-sheet-view}

The Sheet View group on the View tab keeps named views of a sheet: its AutoFilter ranges and criteria, sort key, frozen panes, and hidden rows and columns. Its switcher selects Default or a saved view.

- New (`mac.view.sheetViewNew`) opens a Temporary View.
- Keep (`mac.view.sheetViewKeep`) saves it under a name.
- Exit (`mac.view.sheetViewExit`) returns to Default.
- Options (`mac.view.sheetViewOptions`) opens the Sheet View options window. The window lists Default and the sheet's saved views, with Rename, Duplicate, and Delete above the list and Switch to as the default button.

A name cannot be empty, cannot contain a semicolon, and cannot repeat another view of the sheet; Default cannot be renamed.

### Preferences {#mac-preferences}

The Preferences window (`dialogs.open('preferences')`) has four panes under two groups. The window opens on Show All unless a pane is named.

| Group | Pane | Holds |
| --- | --- | --- |
| Authoring | View | The Zero values setting of the active sheet. |
| Authoring | AutoCorrect | The AutoCorrect options. |
| Formulas and Lists | Calculation | The calculation mode and iteration settings. |
| Formulas and Lists | Error Checking | Turns background checking on, resets ignored errors, and switches each error rule. |

### Shortcuts and pointer targets {#mac-shortcuts}

With the shortcuts feature enabled, the grid supports these Mac bindings:

| Shortcut | Action |
| --- | --- |
| `Control+U` | Edit the active cell using its existing content. |
| `Command+Control+V` | Open Paste Special when that feature is enabled. |
| `Option+Left` / `Option+Right` | Move to the previous or next sheet. |

On the Mac chrome the status bar's zoom out and zoom in buttons and the formula bar input take pointer targets of at least 24 px; the glyphs, the zoom label, and the drawn input field keep their size.

## Function Arguments palette {#function-arguments-palette}

The Mac Function Arguments palette is nonmodal. Opening it suspends an inline or formula-bar draft. Cancel restores the draft text, focus, and caret or selection, including when the caret is inside a function call in a compound formula. Editing a function argument changes that call while preserving the surrounding formula. The picker reads the live workbook catalog and groups functions into families. Recent records successfully inserted functions for the mounted spreadsheet store.

Use `instance.dialogs.open('functionArguments', { name?, category? })` to open it from host UI. `category` is ignored when `name` names a function; supported categories include `all`, `recent`, `logical`, `lookup`, `text`, `datetime`, `math`, `financial`, `dynamicArray`, `statistical`, `engineering`, `information`, `database`, `compatibility`, `cube`, and `web`. `instance.dialogs.close('functionArguments')` closes the function-arguments UI on both hosts; on Mac it closes this palette.

`host.functionArgumentHelp` receives the canonical function name, a zero-based argument index, and the active locale. An omitted `label` uses the catalog argument label. Descriptions and reference links come from the host provider. The palette reads the help link from the result for argument index `0`; object property order has no effect. Reference URLs must use an allowed scheme (`http:`, `https:`, `mailto:`, or `tel:`); relative paths are not shown as links.

```ts
import { mount, type FunctionArgumentHelpProvider } from '@libraz/formulon-cell'

const functionArgumentHelp: FunctionArgumentHelpProvider = (
  functionName,
  argumentIndex,
  locale,
) => {
  if (functionName.toUpperCase() !== 'SUM' || argumentIndex !== 0) return null
  const japanese = locale.toLowerCase().startsWith('ja')
  return {
    url: japanese
      ? 'https://formulon.libraz.net/ja/workbook/formula-engine'
      : 'https://formulon.libraz.net/workbook/formula-engine',
    label: japanese ? '数値' : 'numbers',
    description: japanese ? '加算する値または範囲です。' : 'The values or range to add.',
  }
}

const instance = await mount(host, {
  ui: { profile: 'full', platform: 'mac' },
  host: { functionArgumentHelp },
})
```

The React and Vue components pass `host` through to the core mount. Import the `FunctionArgumentHelpProvider` type from `@libraz/formulon-cell`. The Vue example receives the provider as a component prop:

::: code-group

```tsx [React]
import { Spreadsheet } from '@libraz/formulon-cell-react'

<Spreadsheet
  ui={{ profile: 'full', platform: 'mac' }}
  host={{ functionArgumentHelp }}
/>
```

```vue [Vue]
<script setup lang="ts">
import type { FunctionArgumentHelpProvider } from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-vue'

defineProps<{ functionArgumentHelp: FunctionArgumentHelpProvider }>()
</script>

<template>
  <Spreadsheet
    :ui="{ profile: 'full', platform: 'mac' }"
    :host="{ functionArgumentHelp }"
  />
</template>
```

:::

## Mac ribbon dialogs {#mac-ribbon-dialogs}

The Mac ribbon opens these dialogs. A host can open one by passing its command ID to the ribbon's `execute(id)`; see [Ribbon toolbar](/cell/toolbar#toolbarinstance). `instance.commands.execute(id)` runs every route here except Goal Seek and Data Table, which are items of the What-If menu. Goal Seek, Consolidate, and Subtotal check the instance policy before changing workbook data.

| Ribbon route | Command ID | Supported behavior and limits |
| --- | --- | --- |
| Data → What-If Analysis → Goal Seek | `mac.data.goalSeek` | Iterative solve with at most 100 iterations. |
| Data → What-If Analysis → Data Table | `mac.data.dataTable` | Row and column input cells; the engine must support data tables. Results are read-only `{=TABLE()}` cells, and edits into a result block are refused. |
| Data → Consolidate | `mac.data.consolidate` | `sum`, `average`, `count`, `min`, or `max`; the combined source area is limited to 100,000 cells. |
| Data → Subtotal | `mac.data.subtotal` | Active sheet only; up to 100,000 input rows, 100,000 output cells, and 1,000 groups. The engine must support `SUBTOTAL`, objects that the operation cannot process are rejected, and the output needs room. |
| Insert → Sparkline | `mac.insert.sparkline` | Rectangular source range, one-cell destination, and `line`, `column`, or `win-loss` kinds. |
| Insert → Slicer | `mac.insert.slicer` | Requires an existing workbook table and one of its columns. |
| Review → Workbook Statistics | `mac.review.stats` | Counts sheets, populated cells, formulas, numbers, text, booleans, errors, tables, comments, hyperlinks, used rows, and used columns; it recounts when opened. |

Subtotal and other Mac data changes remain policy-controlled and undoable. See [Options](/cell/options), [API surface](/cell/api), [Modals and dialogs](/cell/modals), and [Embedding](/cell/embedding) for host policy, overlay, and helper details.

## Related pages

- [Options](/cell/options) — profile, platform, feature, and policy resolution.
- [Ribbon toolbar](/cell/toolbar) — mounting the ribbon, tab sets, and command dispatch.
- [API surface](/cell/api) — resolver types and host helpers.
- [React and Vue adapters](/cell/frameworks) — adapter props and event boundaries.
- [Hooks and composables](/cell/hooks) — multi-range state in host panels.
- [Demo](/cell/demo) — switch the demo header between Default, Mac, and Auto.
