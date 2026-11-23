---
title: Ribbon toolbar
description: Mount the formulon-cell ribbon inside the spreadsheet host or in a separate element, and connect its tabs, hooks, and commands to the host application.
---

# Ribbon toolbar

Pass `toolbar: ribbon()` to `mount()` and the ribbon is mounted in the same call, above the formula bar:

```ts
import '@libraz/formulon-cell/styles.css'
import { mount } from '@libraz/formulon-cell'
import { ribbon, type RibbonTab } from '@libraz/formulon-cell/toolbar'

const instance = await mount(host, {
  ui: { profile: 'full' },
  toolbar: ribbon({
    activeTab: (localStorage.getItem('ribbon-tab') as RibbonTab | null) ?? 'home',
  }),
})

instance.toolbar?.on('change', ({ activeTab }) => localStorage.setItem('ribbon-tab', activeTab))
instance.toolbar?.update({ activeTab: 'data' })
```

`ribbon(options?)` from `@libraz/formulon-cell/toolbar` takes the [ribbon options](#ribbon-options); `ribbon()` uses the defaults. The mounted ribbon is available as `instance.toolbar`, an `InstanceRibbon`; it is `null` when no ribbon is mounted. A mount without `toolbar` has no ribbon, whatever the `ui` profile; see [Options](/cell/options#ui-profile-and-feature-switches).

Like the rest of formulon-cell, the ribbon is beta. Its tabs follow a desktop spreadsheet, but individual commands, dropdowns, and keyboard behavior are not guaranteed to match one. Evaluate it as an integration surface for your application rather than a finished end-user toolbar.

## Inline or separate ribbon

| | Inline: `toolbar` option | Separate: `mountToolbar()` |
| --- | --- | --- |
| Placement | First child of the spreadsheet host, above the formula bar. | Any element the host owns, such as a title bar or an application header. |
| Handle | `instance.toolbar`, an `InstanceRibbon`. | The `Toolbar` the returned promise resolves with: an `InstanceRibbon` that also has `dispose()`. |
| Runtime changes | `toolbar.update(patch)` for the active tab, display mode, formula bar toggle, and backstage; `instance.update({ toolbar: ribbon(next) })` mounts it again with other options, and `{ toolbar: null }` removes it. | `toolbar.update(patch)` for the same state; dispose it and mount again for other options. |
| Theme | Follows the spreadsheet theme. | Follows the theme of the instance it drives. |
| Accent color | Follows the grid's `--fc-accent`. | Uses the toolbar defaults; set `--fc-tb-*` on a wrapper. |
| Disposal | Released by `instance.dispose()`. | Call `toolbar.dispose()` before disposing the instance. |

Use the separate form when the ribbon belongs somewhere else in the layout:

```ts
import { mount } from '@libraz/formulon-cell'
import { mountToolbar } from '@libraz/formulon-cell/toolbar'

const instance = await mount(sheetHost, { ui: { profile: 'full' } })
const toolbar = await mountToolbar(toolbarHost, instance, {
  hooks: { review: { spelling: () => openSpellChecker() } },
})

function close() {
  toolbar.dispose()
  instance.dispose()
}
```

`mountToolbar(host, instance, options)` resolves with the mounted `Toolbar`. Its options are the [ribbon options](#ribbon-options) plus `signal`: an aborted signal rejects with the signal's reason, before `host` is touched when it is already aborted. `Toolbar` also implements `Symbol.dispose` and has a `disposed` flag. The separate ribbon is the first stop of the spreadsheet's `F6` cycle until it is disposed; see [Viewport and keyboard navigation](/cell/options#viewport).

The ribbon shell is a flex item. The framework components render a `display: contents` wrapper so the ribbon takes part in the parent's flex column; give a vanilla `toolbarHost` the same treatment, or make it a flex column itself.

## React and Vue components

`SpreadsheetToolbar` is exported from the root of `@libraz/formulon-cell-react` and of `@libraz/formulon-cell-vue`. Both wrap `mountToolbar()` and take the instance from `onReady` or the `ready` event.

::: code-group

```ts [Vanilla]
import { mount } from '@libraz/formulon-cell'
import { mountToolbar } from '@libraz/formulon-cell/toolbar'

const instance = await mount(sheetHost, { ui: { profile: 'full' } })
const toolbar = await mountToolbar(toolbarHost, instance, {
  activeTab: 'home',
  hooks: { review: { spelling: () => openSpellChecker() } },
})
toolbar.on('change', ({ activeTab }) => saveActiveTab(activeTab))
```

```tsx [React]
import { useState } from 'react'
import type { SpreadsheetInstance } from '@libraz/formulon-cell'
import type { RibbonHooks, RibbonTab } from '@libraz/formulon-cell/toolbar'
import { Spreadsheet, SpreadsheetToolbar } from '@libraz/formulon-cell-react'

const ui = { profile: 'full' } as const
const hooks: RibbonHooks = { review: { spelling: () => openSpellChecker() } }

export function Editor() {
  const [spreadsheet, setSpreadsheet] = useState<SpreadsheetInstance | null>(null)
  const [tab, setTab] = useState<RibbonTab>('home')

  return (
    <div className="editor">
      <SpreadsheetToolbar
        spreadsheet={spreadsheet}
        activeTab={tab}
        onTabChange={setTab}
        hooks={hooks}
      />
      <Spreadsheet ui={ui} onReady={setSpreadsheet} />
    </div>
  )
}
```

```vue [Vue]
<script setup lang="ts">
import { ref, shallowRef } from 'vue'
import type { SpreadsheetInstance } from '@libraz/formulon-cell'
import type { RibbonHooks, RibbonTab } from '@libraz/formulon-cell/toolbar'
import { Spreadsheet, SpreadsheetToolbar } from '@libraz/formulon-cell-vue'

const ui = { profile: 'full' } as const
const hooks: RibbonHooks = { review: { spelling: () => openSpellChecker() } }
const spreadsheet = shallowRef<SpreadsheetInstance | null>(null)
const tab = ref<RibbonTab>('home')
</script>

<template>
  <div class="editor">
    <SpreadsheetToolbar :spreadsheet="spreadsheet" v-model:activeTab="tab" :hooks="hooks" />
    <Spreadsheet :ui="ui" @ready="spreadsheet = $event" />
  </div>
</template>
```

:::

`spreadsheet` is required and may be `null` until the spreadsheet is ready; nothing is mounted while it is `null`. The other props are optional:

| Prop | Use |
| --- | --- |
| `activeTab` | The selected tab. React follows `onTabChange` to keep it controlled, and also accepts `defaultActiveTab` for the tab selected at mount; Vue binds it with `v-model:activeTab`. |
| `hooks` | `RibbonHooks` for the commands the ribbon cannot run on its own; see [Host hooks](#host-callbacks). |
| `ribbonTabs` | The tab set; see [Tabs and display](#tabs-and-display). |
| `onReady` / `ready` | Receives the mounted `Toolbar`, and `null` once it is disposed. |
| `onError` / `error` | Receives a failed toolbar mount. |

The components mount the ribbon again when `spreadsheet` changes, when `ribbonTabs` changes structurally, or when a hook is added or removed. A new function identity for an existing hook is picked up in place, so inline hook functions do not remount. A changed `activeTab` is applied with `update()` without a remount.

## Ribbon options {#ribbon-options}

Every field is optional, so `ribbon()` and `mountToolbar(host, instance)` use the defaults. The ribbon labels follow the instance's UI language, and its platform follows the instance's `ui.platform`.

| Field | Default | Meaning |
| --- | --- | --- |
| `hooks` | None | `RibbonHooks` for commands that call into host code; see [Host hooks](#host-callbacks). |
| `ribbonTabs` | The platform's standard tabs | The tab set to render; see [Tabs and display](#tabs-and-display). |
| `activeTab` | `'home'` | Initial `RibbonTab`. A tab outside the tab set falls back to the first tab. |
| `displayMode` | `'full'` | `full`, `singleLine`, `tabsOnly`, or `autoHide`. |
| `formulaBarVisible` | `true` | Initial state of the View tab's formula bar toggle. |

## The ribbon handle {#toolbarinstance}

`instance.toolbar` and the `Toolbar` from `mountToolbar()` share these members:

| Member | Use |
| --- | --- |
| `activeTab`, `displayMode`, `formulaBarVisible`, `backstageOpen` | The ribbon's current state. |
| `update(patch)` | Apply any of `activeTab`, `displayMode`, `formulaBarVisible`, and `backstageOpen`. A tab that is not rendered is ignored. |
| `execute(commandId)` | Run a ribbon command or a dropdown menu item on the current selection through the same path as a click. Throws `policy-denied` when the interaction policy refuses it. |
| `focusActiveTab()` | Focus the active tab button, as `F6` does when it reaches the ribbon. Returns whether focus moved. |
| `on('change', listener)` | Receive the state after the active tab, display mode, formula bar toggle, or backstage changes. |

A `Toolbar` adds `dispose()`, `disposed`, and `Symbol.dispose`. `instance.commands.execute(id)` runs the ribbon's button commands without a ribbon mounted. It takes a `CommandId`, the set of button-level commands generated from the ribbon model. An item of a dropdown menu, such as `mac.data.goalSeek` or `mac.data.dataTable`, is not a `CommandId` and runs through the toolbar's `execute()`.

Selecting the File tab switches the active tab and reports `activeTab: 'file'` through `on('change')`; the host renders its own file menu or backstage from that. `Escape` while `backstageOpen` is set closes the backstage and focuses the File tab.

Other ribbon keyboard and mouse behavior:

- Users can change the display mode by double-clicking the active tab or pressing `Ctrl+F1`.
- Arrow keys, `Home`, and `End` move between tabs.
- `Alt+Down` on a focused split button opens its menu, as clicking its arrow does, and puts focus on the first item the menu shows; on a disabled button it does nothing.
- Every ribbon dropdown, Number Format included, shows the keyboard focus ring when it has focus.

A dropdown that shows its current value, such as Font Size or Number Format, is named with that value, for example "Font Size: 11", so the accessible name contains the visible text. A label that already ends in a colon takes the value after a space ("Width: Automatic").

## Tabs and display {#tabs-and-display}

`RibbonTab` is one of `file`, `home`, `insert`, `draw`, `pageLayout`, `formulas`, `data`, `review`, `view`, `help`, `automate`, and `acrobat`, plus the contextual tabs `chartDesign`, `chartFormat`, `shapeFormat`, `pictureFormat`, `tableDesign`, `pivotAnalyze`, `pivotDesign`, and `sparklineDesign`. `@libraz/formulon-cell/toolbar` exports these tab sets:

| Constant | Tabs |
| --- | --- |
| `EXCEL365_STANDARD_RIBBON_TABS` | File, Home, Insert, Page Layout, Formulas, Data, Review, View, Help. |
| `OPTIONAL_RIBBON_TABS` | Draw, Automate, Acrobat. |
| `RIBBON_TABS` | The standard set followed by the optional tabs. |
| `EXCEL365_MAC_RIBBON_TABS` | Home, Insert, Draw, Page Layout, Formulas, Data, Review, View, Automate. |
| `CHART_CONTEXTUAL_RIBBON_TABS` | Chart Design, Format. |
| `PICTURE_CONTEXTUAL_RIBBON_TABS` | Picture Format. |
| `CONTEXTUAL_RIBBON_TABS` | Every contextual tab. |

When `ribbonTabs` is omitted, the default platform renders `EXCEL365_STANDARD_RIBBON_TABS` and the Mac platform renders `EXCEL365_MAC_RIBBON_TABS`; the React and Vue components share this default.

- The Draw, Automate, and Acrobat tabs need an explicit `RIBBON_TABS` or `[...EXCEL365_STANDARD_RIBBON_TABS, ...OPTIONAL_RIBBON_TABS]`, and should be added only when the host has wired what they need.
- An explicit `ribbonTabs` also replaces the Mac tab set.
- Tabs render in the order of the array, and keyboard navigation skips tabs that are hidden or disabled.

`buildRibbonModel(lang, { tabs, profile, contextualTabs, strings })` returns the same model the ribbon renders: tabs with an `id` and `label`, groups with a `title`, and commands with an `id`, `label`, `title`, and optional `disabledReason`.

- `profile` is a `RibbonProfile`, either `default` or `excel365Mac`.
- `contextualTabs` takes a list of contextual tabs, such as `CHART_CONTEXTUAL_RIBBON_TABS` (see [Contextual tabs](#contextual-tabs)), and appends them to the model.
- `strings` replaces the bundled dictionary's labels for that locale, such as a customized copy; `lang` still picks the layout and the font list.

Use it to build a host-owned command palette or to look up the command IDs to pass to `execute()`:

```ts
import { buildRibbonModel, type RibbonProfile } from '@libraz/formulon-cell/toolbar'

const profile: RibbonProfile = 'excel365Mac'
const commands = buildRibbonModel('en', { profile }).flatMap((tab) =>
  tab.groups.flatMap((group) => group.commands.map((command) => command.id)),
)
```

`buildRibbonSearchIndex()` and `queryRibbonSearchIndex()` from the same entry build the ribbon's command search, and `createExcelRibbonSvg()` draws its icons, so a host title bar, quick access toolbar, or backstage can match the ribbon.

### Contextual tabs {#contextual-tabs}

The ribbon adds tabs after the regular ones while an object is selected or the active cell is inside one, on both platforms and whatever `ribbonTabs` is:

| Selection | Tabs | Commands |
| --- | --- | --- |
| Chart | Chart Design, Format | Chart Design: Add Chart Element, Change Colors, Switch Row/Column, Select Data, Change Chart Type. Format: Format Selection and Arrange. |
| Shape | Shape Format | Change Shape, Shape Fill, Shape Outline (color, Weight, Dashes), and Arrange with Rotate. |
| Picture | Picture Format | Arrange with Rotate. |
| Cell inside a table | Table Design | Table Name, the style options (Header Row, Total Row, Banded Rows, First Column, Last Column, Banded Columns), the table styles, and Tools: Summarize with PivotTable, Remove Duplicates, Convert to Range, and Insert Slicer. |
| Cell inside a PivotTable | PivotTable Analyze, Design | The PivotTable commands, including Insert Slicer; see [PivotTable tabs](#pivottable-tabs). Hidden on a protected sheet that does not allow using PivotTables. |
| Cell hosting a sparkline | Sparkline | Edit Data, Line, Column, and Win/Loss, the Show checkboxes, the Style strip, Sparkline Color and Marker Color, Axis, Group, Ungroup, and Clear. |

#### PivotTable tabs {#pivottable-tabs}

- PivotTable Analyze › Show has +/- Buttons and Field Headers (`pivotButtons`, `pivotHeaders`), pressed while the report shows them. Each turns the report's setting over as one undo step, the setting the PivotTable Options dialog edits.
- With +/- Buttons off the row labels draw no collapse buttons and move left by the button's width.
- With Field Headers off the Row Labels caption cell is blank, with no drop-down.
- PivotTable Analyze › Active Field has Expand Field and Collapse Field (`pivotExpandField`, `pivotCollapseField`), each one undo step on a row label. Expand Field expands every item of the label's field, and Collapse Field collapses them, or those of the field above when the label is on the innermost field.
- Expand Field is greyed out on the innermost row field, Collapse Field on a report's only row field, and both on value, caption, and grand total cells.
- PivotTable Analyze › Group Selection (`pivotGroupSelection`) opens the Grouping dialog on a row or column item label of a date or number field, and is greyed out on text items.

#### Arrange and rotate {#arrange-and-rotate}

Arrange is one group shared by the chart, shape, and picture tabs: Bring Forward, Send Backward, and Selection Pane act on the selected object.

- On the shape and picture tabs it also has Rotate: Rotate Right 90°, Rotate Left 90°, Flip Vertical, and Flip Horizontal, each one undo step.
- A flip mirrors the object inside its frame, keeps text unmirrored, and stores the rotation as (360 − r) mod 360, as Excel does; the flip is kept through save, copy, and undo.
- Inserting or pasting an object selects it and opens its first tab; deselecting it returns to the tab that was active before.
- Color menus show the workbook theme's colors.
- A host can open the selected chart's settings with `instance.dialogs.open('chartSettings', { tab })`, where `tab` is `'elements'` (default), `'styles'`, or `'filters'`; it does nothing when no chart is selected.

#### Table style {#table-style}

A table created from Format as Table, Insert > Table or `Ctrl+T` takes the workbook's default table style, and Table Style Medium 2 when none is set. The `insert.createTable` hook takes no argument.

#### Review notes and comments {#review-notes}

Review > Notes is a menu of New Note, Previous Note, Next Note, Show/Hide Note, Show All Notes, and Convert to Comments.

- New Note reads Edit Note on a cell that has a note, and is hidden when the policy or a locked cell keeps that note from changing.
- The two Show items read as pressed while on.
- Convert to Comments (`notesReview`) asks for confirmation, then turns every note of the workbook into a threaded comment as one undo step. It is available when some sheet holds a note, and a note the policy or a locked cell protects stays a note.
- Review > Comments > Show Comments (`showCommentsReview`) lists the active sheet's threads in a report, and the `review.showComments` hook replaces it.

## Host hooks {#host-callbacks}

Some ribbon commands call into host or feature code: Spelling, Translate, and Check Accessibility in Review, the Draw tab's pen and eraser, the Automate script and add-in items, and a few others. `hooks` supplies host handlers for them, grouped by area:

| Group | Handlers |
| --- | --- |
| `clipboard` | `copy`, `cut`, `paste` |
| `sortFilter` | `sort(dir)`, `customSort`, `openFilter`, `removeDuplicates`, `splitTextToColumns(sep)`, `splitTextToColumnsCustom` |
| `insert` | `createTable`, `createTableDialog`, `createChart`, `createRecommendedChart`, `insertPicture('online')`, `insertShape(shape)`, `insertScreenshot`, `insertSymbol(symbol)`, `refreshPivot` |
| `page` | `pageBreak`, `sheetBackground('set')`, `pdf('create')`, `inspect`, `outline(action)` |
| `drawing` | `setInkMode('pen' \| 'erase')`, for the default platform's Draw tab |
| `review` | `spelling`, `translate`, `accessibility`, `deleteComment`, `selectComment(direction, mode?)`, `showComments` |
| `protection` | `runSheet`, `runWorkbook(protect)`, `allowEditRanges` |
| `automation` | `runScript`, `recordActions`, `allScripts`, `addInManager` |
| `formula` | `autoSum(fn)`, `errorChecking` |
| `sheetView` | `save`, `create`, `keep`, `exit`, `options`, `deleteActive`, `zoomDialog` |

A provided handler replaces the built-in behavior for that command, and every handler left out keeps it. Without hooks, Spelling opens the built-in Spelling dialog, Check Accessibility opens the Accessibility pane, and Translate shows a report for the selected cells. Pass the same `hooks` to `ribbon()`, `mountToolbar()`, or the `hooks` prop of `SpreadsheetToolbar`.

A mounted ribbon disables the commands the active policy denies, and commands that are not classified by an operation stay disabled under a policy; see [Options](/cell/options#interaction-policy).

## Platform differences {#platform-differences}

On the Mac platform the ribbon uses `EXCEL365_MAC_RIBBON_TABS`, which has no File or Help tab and includes Draw and Automate.

- Its Home tab is laid out like the desktop Mac ribbon, with icon-and-text Cut, Copy, and Format Painter rows and large Insert, Delete, and Format tiles. Both Home ribbons put Phonetic Settings in the font group.
- Mac commands use IDs in the `mac.` namespace, such as `mac.data.whatIf`, `mac.insert.sparkline`, `mac.review.stats`, and `mac.formulas.insertFunction`. Many of them reuse the default command behind them.
- `execute()` takes any ribbon command ID as a string, and `instance.commands.execute()` takes a `CommandId`, which includes the `mac.` IDs of the Mac ribbon's buttons.

```ts
instance.commands.execute('mac.data.whatIf')
```

The Mac Draw tab keeps its ink in the mounted session; the `drawing` hook applies to the default platform's Draw tab, whose Pen and Eraser stay greyed out while the host supplies no `drawing.setInkMode`. [Platform and Mac UI](/cell/platform#mac-ribbon-dialogs) lists the Mac dialogs, their command IDs, and their limits.

## Styling {#styling}

`@libraz/formulon-cell/styles.css` imports the ribbon stylesheet along with the grid and themes, so most applications need nothing else. `@libraz/formulon-cell/styles/toolbar.css` is the ribbon stylesheet alone.

The ribbon reads its own `--fc-tb-*` tokens. Under `.fc-host`, which covers the inline ribbon, `--fc-tb-accent` and `--fc-tb-accent-strong` follow the grid's `--fc-accent` and `--fc-accent-strong`, so one brand override themes both. `--fc-tb-on-accent`, the color of text and icons on accent fills, follows `--fc-accent-fg` in the same way. A separate toolbar keeps the toolbar defaults; set the tokens on its wrapper:

```css
.app-toolbar {
  --fc-tb-accent: #0f766e;
  --fc-tb-accent-strong: #115e59;
  --fc-tb-ribbon-bg: #ffffff;
  --fc-tb-ribbon-hover: #f0fdfa;
}
```

The `ink` and `contrast` themes supply their own `--fc-tb-*` values through `data-fc-theme`. [Theming](/cell/theming) covers the grid tokens.

## Related pages

- [Options](/cell/options) — when the ribbon appears, and how a policy restricts it.
- [Platform and Mac UI](/cell/platform) — the Mac ribbon, its dialogs, and their limits.
- [React and Vue adapters](/cell/frameworks) — the `Spreadsheet` component props.
- [Embedding](/cell/embedding) — host-owned controls without the ribbon.
- [Theming](/cell/theming) — themes and grid tokens.
