---
title: Modals and dialogs
description: Place formulon-cell overlays in native dialogs, framework modals, and fullscreen surfaces.
---

# Modals and dialogs

`formulon-cell` places floating UI in an overlay portal. The portal keeps menus, tooltips, and built-in dialogs inside the presentation boundary chosen by the host. This matters when the spreadsheet is inside a native `<dialog>`, a framework modal, or fullscreen content.

<CellEmbedDemo scenario="overlay" />

## Native `<dialog>`

Mount the spreadsheet after opening the native dialog and pass the dialog as the overlay root:

```html
<dialog id="sheet-dialog">
  <div data-sheet-host style="height: 520px"></div>
</dialog>
<button id="open-sheet">Open workbook</button>
```

```ts
import { mount, type SpreadsheetInstance } from '@libraz/formulon-cell'
import '@libraz/formulon-cell/styles.css'

const dialog = document.querySelector<HTMLDialogElement>('#sheet-dialog')!
const host = dialog.querySelector<HTMLElement>('[data-sheet-host]')!
let opening = false

async function openSheet() {
  if (opening || dialog.open) return
  opening = true
  dialog.showModal()
  const controller = new AbortController()
  let instance: SpreadsheetInstance | undefined
  dialog.addEventListener(
    'close',
    () => {
      controller.abort()
      instance?.dispose()
      instance = undefined
    },
    { once: true }
  )

  try {
    // Without `workbook`, the instance creates one and disposes it with itself.
    instance = await mount(host, {
      ui: { profile: 'standard' },
      overlays: { root: dialog },
      signal: controller.signal
    })
  } catch (error) {
    if (!controller.signal.aborted) {
      dialog.close()
      showSpreadsheetError(error)
    }
  } finally {
    opening = false
  }
}

document.querySelector('#open-sheet')!.addEventListener('click', () => {
  void openSheet()
})
```

The explicit root makes the boundary clear. When a mounted host is already inside an open native dialog, the default portal resolution also follows that dialog; `overlays.root` is useful when the host is created by a modal manager or is moved during the view lifetime.

## Framework modal

Framework modal components usually expose a surface element that stays in the same document as the spreadsheet host. Pass that element directly or use a resolver when the modal surface is recreated:

```ts
const instance = await mount(sheetHost, {
  workbook,
  overlays: {
    root: () => modalSurfaceElement
  }
})
```

Update the root when the modal changes:

```ts
instance.update({ overlays: { root: nextModalSurface } })
```

The root must be an `HTMLElement` from the mounted host's `ownerDocument`. Keep the overlay root attached while a built-in dialog or menu is open.

## Fullscreen

When the sheet enters fullscreen, point the portal at the fullscreen element:

```ts
await fullscreenSurface.requestFullscreen()
instance.update({ overlays: { root: fullscreenSurface } })
```

The portal can also follow a changing boundary with a resolver:

```ts
instance.update({
  overlays: {
    root: () => {
      const current = document.fullscreenElement
      return current instanceof HTMLElement ? current : fullscreenSurface
    }
  }
})
```

Call `instance.update({ overlays: null })` when the host returns to its normal page layout and should use the default portal placement.

## Open a built-in dialog from host UI {#open-a-built-in-dialog-from-host-ui}

`instance.dialogs` opens and closes the built-in dialogs by id, on the current selection:

```ts
openFormatButton.addEventListener('click', () => {
  instance.dialogs.open('format', { tab: 'number' })
})

findButton.addEventListener('click', () => {
  instance.dialogs.open('findReplace', { tab: 'find' })
})

commentButton.addEventListener('click', () => {
  instance.dialogs.open('comment')
})

namesButton.addEventListener('click', () => {
  if (instance.dialogs.canOpen('namedRange')) instance.dialogs.open('namedRange')
})
```

`open(id, options?)` throws `feature-disabled` when the dialog's feature is off, `unsupported-platform` when the platform profile has no such dialog, and `policy-denied` or `protected` when the interaction policy or sheet protection blocks it, deciding it as the ribbon decides the command that opens the same dialog. `canOpen(id)` answers first, and `close(id)` closes a dialog and does nothing when it is not open.

| Dialog id | Options | Feature that must be on |
| --- | --- | --- |
| `format`, `dataValidation` | `format`: `{ tab? }`, one of `number`, `align`, `font`, `border`, `fill`, `protection`, `more` | `formatDialog` |
| `findReplace` | `{ tab? }`: `find` or `replace` | `findReplace` |
| `comment` | `{ mode? }`: `note` or `thread` | `commentDialog` (`ui.features.comments`) |
| `namedRange`, `defineName` | None | `namedRanges` |
| `hyperlink` | None | `hyperlink` |
| `conditional` | `{ mode?, editIndex?, kind?, cellValueOp?, topBottomMode?, topBottomPercent?, averageMode?, text?, datePeriod? }`; `mode` is `manage`, `new`, or `edit` | `conditional` (`ui.features.conditionalFormatting`) |
| `pasteSpecial` | `{ snapshot? }`: the clipboard snapshot to paste from, in place of the one the grid captured | `pasteSpecial` |
| `pageSetup` | `{ tab? }`: `page`, `margins`, `headerFooter`, or `sheet` | `pageSetup` |
| `goTo`, `goToSpecial` | None | `gotoSpecial` |
| `iterative` | None | `iterative` |
| `functionArguments` | `{ name?, category? }` | `fxDialog` |
| `quickAnalysis` | None | `quickAnalysis` |
| `chartSettings` | `{ tab? }`: `elements`, `styles`, `filters`, or `selectData`. Does nothing when no chart is selected. | `charts` |
| `workbookObjects`, `pivotFieldList`, `activePivotFieldList`, `pivotFieldSettings`, `pivotOptions` | `pivotFieldList` and `pivotOptions`: `{ sheet?, pivotIndex? }` | `workbookObjects` |
| `pivotTable` | `{ placement? }`: `new` or `existing` | `pivotTableDialog` (`ui.features.pivotTable`) |
| `spelling`, `autoCorrect`, `insertCopiedCells`, `evaluateFormula`, `externalLinks`, `cfRules`, `cellStylesGallery`, `filterDropdown`, `watchWindow`, `accessibilityChecker` | `filterDropdown`: `{ range?, col? }` | None. |
| `preferences` | `{ pane? }`: `view`, `autoCorrect`, `calculation`, or `errorChecking`; Show All when omitted | None. Mac platform only. |

`pivotFieldList` with `sheet` and `pivotIndex` opens the field list for that PivotTable; without them, and as `activePivotFieldList`, it looks for a PivotTable under the active cell. The Mac ribbon also opens Goal Seek, Consolidate, Subtotal, Sparkline, Slicer, and Workbook Statistics; [Platform and Mac UI](/cell/platform#mac-ribbon-dialogs) lists their command IDs for `instance.commands.execute()`.

If the matching feature is disabled, enable it in the profile or with its `ui.features` switch:

```ts
const instance = await mount(host, {
  workbook,
  ui: {
    profile: 'embedded',
    features: {
      formatDialog: true,
      comments: true
    }
  }
})
```

Host-owned dialogs can use the same overlay root. Open them from a context-menu action, a ribbon hook, or an application command, and dispose the spreadsheet instance when the surrounding view closes.

When a dialog is replaced through `extensions`, `dialogs.open()` keeps targeting the built-in for most ids; [Extensions](/cell/extensions#replace-a-built-in-surface) lists the exceptions and how to open a replacement.

## Dialog behavior {#dialog-behavior}

A dialog hands focus to the sheet when it closes, not to the control that opened it, whether it was opened from the ribbon, a context menu, or `dialogs.open()`. The Mac Formula Builder pane does the same when it closes, unless a suspended cell or formula-bar edit takes focus back. `Shift+F3` opens Insert Function, as the ribbon's Insert Function button does (the Formula Builder pane on the Mac platform), when the interaction policy allows it; closing it by Cancel, `Escape`, or inserting a function also returns focus to the sheet, and focus the user moved outside the dialog stays where it is.

A list outside the grid is one Tab stop, and the arrow keys, `Home`, and `End` move inside it: the Mac Formula Builder function list, the Watch Window, the Find All results, the Go To list, and the name box dropdown. `Tab` or `Shift+Tab` in the name box dropdown closes it and moves on from the name box. `Delete` on a Watch Window row removes that watch and moves focus to the next row.

Behavior of the built-in dialogs that affect workbook data:

- **Name Manager** (`dialogs.open('namedRange')`): names may contain Japanese and other non-ASCII text, and full-width ASCII is folded before the cell-reference, `TRUE`/`FALSE`, and punctuation checks. New Name refuses a name that already exists in its scope and words invalid and duplicate names differently. Renaming in Edit is one undo step, and the scope is read-only while editing. New Name pre-fills the selection as an absolute sheet reference. `dialogs.open('defineName')` opens New Name alone. The Name Box accepts sheet-qualified and multi-area references, and formula autocomplete offers defined and table names next to functions.
- **Go To** (`dialogs.open('goTo')`): lists range names and the last four jumps, and accepts names, sheet-qualified references, and multi-area references. Its Special button opens Go To Special.
- **Go To Special** (`dialogs.open('goToSpecial')`): offers the desktop options, including current region, current array, row and column differences, precedents and dependents, last cell, visible cells, and the All/Same choices for conditional formats and data validation. A single selected cell searches the used range; a multi-cell selection searches only inside it. Matches merge into rectangles. No match, or more than 100,000 cells, raises an alert and leaves the selection unchanged. The ribbon's quick actions use the same search.
- **Phonetic Settings**: in the Home font group of both ribbons. The guide's kana form (hiragana, full-width katakana, or half-width katakana) and alignment (left, centered, or distributed) are stored per cell in the workbook; a cell with none uses full-width katakana aligned left. A guide is drawn, and row height reserved for it, only on cells whose Show Phonetic flag is on.
- **PivotTable**: the dialog edits an existing report from its stored definition (fields, order, data fields, number formats, item visibility, grand totals) and deletes a whole report as one undo step. Captions such as Row Labels and Grand Total follow the UI language, and typing, pasting, clearing, or deleting over a report is refused. A right click on a report cell opens the pivot menu. Creating a report on a new worksheet is one undo step.
- **Allow Edit Ranges** (Review → Protect): lists ranges that stay editable on a protected sheet; the manager is unavailable while the sheet is protected. A range with a password asks for it once per session, on every edit path that can write into it: paste, fill, Clear, sort, Find/Replace, format commands, merge, comments, and the formula bar, among others. An edit that also touches locked cells outside every allowed range is refused before any prompt.
- **Calculation options** (`dialogs.open('iterative')`, feature `iterative`): calculation mode, iteration, R1C1 reference style, precision as displayed, the 1904 date system, and recalculation before saving. These settings are stored in the workbook.
