---
title: Host integration
description: Connect saving, trusted updates, status indicators, printing, and native host actions to formulon-cell.
---

# Host integration

`formulon-cell` supplies the spreadsheet surface. The surrounding application usually owns files, authentication, cloud saves, native printers, and modal layout. The `SpreadsheetInstance` methods, its events, and the `host` providers form the boundary between those responsibilities.

## Load and save a workbook

Load bytes before mounting when the host already has a file. Save the same `Workbook` when the user requests a download or an upload.

```ts
import { mount, SAVE_FORMATS, Workbook } from '@libraz/formulon-cell'

const bytes = new Uint8Array(await file.arrayBuffer())
const workbook = await Workbook.load(bytes, { locale: 'en', platform: 'default' })
const instance = await mount(host, { workbook, locale: 'en' })

function downloadWorkbook() {
  const { bytes, format } = instance.workbook.save()
  download(new Blob([bytes], { type: SAVE_FORMATS[format].mimeType }), `workbook${SAVE_FORMATS[format].extension}`)
}
```

`Workbook.load(bytes, options?)` opens the file under the calculation profile of the `locale` and `platform` it is given (defaults `'en'` and `'default'`), so pass the same values the spreadsheet mounts with; a loaded file keeps its own defaults.

For a new workbook, omit `workbook` and let `mount()` create one, or create it explicitly with `Workbook.createDefault()` when the host needs to seed data first.

`instance.update({ workbook: next })` swaps the workbook without rebuilding the host element and emits `workbook` once the swap is made. [Install](/cell/install#host-sizing) explains which workbooks the instance disposes.

A manually calculated workbook keeps the stale values its file carries, and opening it under another platform or locale profile does not recalculate it; an automatically calculated workbook recalculates. With Format Stale Values on (the default), a formula whose value is stale is drawn struck through with the error-check triangle.

## What a saved file keeps {#saved-state}

The cell layer writes its workbook objects through the engine when the file is saved, so a file reopens as it was left:

- Tables with their style, header and total rows, banded rows and columns, first and last column flags, per-column totals, and their own AutoFilter; custom table and PivotTable styles.
- PivotTables, including edits made from the stored definition.
- Charts, shapes, pictures, sparklines, and slicers.
- Sheet protection, workbook structure protection, and allowed edit ranges, with salted password hashes.
- Each sheet's view: the active sheet, selection, scroll position, frozen and split panes, zoom, view mode, Show Formulas, outline symbols and collapsed groups.
- Calculation options: mode, recalculate before saving, R1C1 reference style, precision as displayed, and the 1904 date system.
- Notes with their shown state, hyperlinks, validation sources, filter colors and sorts, named styles, and tab colors.

- Column filter conditions: comparisons as comparisons, relative date periods as dynamic filters, the dates kept in the checklist as date-group items, and a second comparison joined by And or Or as a two-condition custom filter; all read back as the same conditions. A custom-list sort level is saved with its list.

Draw ink, watches, and Show All Notes are views of the spreadsheet and are not saved.

In Manual calculation mode, `save()` recalculates first unless the workbook turns off recalculate-before-save. `F9` and `Shift+F9` recalculate what changed. On the default platform `Ctrl+Alt+F9` and `Ctrl+Alt+Shift+F9` recalculate every formula, the cached values a file opened with included; the `mac` platform has no such key, as in the Mac app.

## Load and save loss reports {#file-loss-reports}

The engine counts what it could not read or write.

- `workbook.loadLosses` lists what the reader dropped or deferred when the file was loaded: undecoded formulas, defined names, and parts; skipped features; unknown content types.
- The result of `workbook.save()` carries `losses` for that save: downgraded formulas, deferred features, dropped parts and relationships, renumbered parts.

Both are empty for a lossless file.

```ts
for (const { id, phase, count } of workbook.loadLosses) {
  console.warn(`${phase}: ${id} x${count}`)
}

const { losses } = workbook.save()
if (losses.length > 0) warnBeforeUpload(losses)
```

Each counter is its own entry and entries are never summed, because dropped parts and dropped relationships overlap.

## Save as `.xlsb` {#save-as-xlsb}

`workbook.save({ format: 'xlsb' })` writes the binary format; `format` defaults to the format the workbook was loaded from, `xlsx` for a new workbook. `SAVE_FORMATS` gives each format's extension and MIME type. The stub engine cannot write `.xlsb` and throws.

The built-in Save As prompts are exported from `@libraz/formulon-cell/toolbar` for a host-owned save flow:

```ts
import { SAVE_FORMATS } from '@libraz/formulon-cell'
import { saveWithPrompts } from '@libraz/formulon-cell/toolbar'

const saved = await saveWithPrompts(instance)
if (saved) download(saved.bytes, `workbook${SAVE_FORMATS[saved.format].extension}`)
```

Without `format`, `saveWithPrompts(instance, { format?, host? })` first asks for the file type in the Save As dialog. It writes the file and, when the file leaves content out, asks the user to confirm before resolving; the confirmation lists what the save leaves out.

The binary writer keeps pictures, charts, shapes, notes, threaded comments, AutoFilters and page setup, and writes a default size or sheet view the format cannot hold as the default.

Content it cannot write at all, such as a protected range whose security descriptor the binary format cannot encode or a data bar with a formula threshold, refuses the `.xlsb` save: the prompt names the feature and its sheet and offers `.xlsx` instead, and `saveWithPrompts` resolves with the `.xlsx` bytes, or `null` when the user cancels.

## Live workbook name in Watch Window {#live-workbook-name}

Pass `host.workbookName` when the Watch Window should show a host-owned filename. The provider is called when the panel renders, so the host can change the name without remounting the spreadsheet:

```ts
let currentFilename: string | null = 'report.xlsx'
const instance = await mount(host, {
  workbook,
  host: { workbookName: () => currentFilename },
})

function renameWorkbook(name: string | null) {
  currentFilename = name
  instance.dialogs.close('watchWindow')
  instance.dialogs.open('watchWindow')
}
```

`instance.watches` reads and changes the cells the Watch Window shows.

## Status bar {#status-bar}

Use `cell` for individual cell changes and `change` for applied batches. `recalc` is useful when the host displays a derived status after formulas are recalculated. The `cell` events of one applied batch arrive after its calculation, so a listener reads calculated values.

```ts
const offBatch = instance.on('change', (event) => {
  if (event.status === 'applied') queueSave()
})

const offCell = instance.on('cell', ({ sheet, at, value }) => {
  draftStore.update({ sheet, at }, value)
})

const offRecalc = instance.on('recalc', () => updateCalculatedSummary())

function disposeHostBindings() {
  offBatch()
  offCell()
  offRecalc()
  instance.dispose()
  workbook.dispose()
}
```

The optional `uploadStatus` option (a prop in React and Vue) lets the status bar reflect a host save state. The host decides when a save starts and whether it succeeded.

```ts
const instance = await mount(host, { uploadStatus: 'saved' })

async function saveToCloud() {
  instance.update({ uploadStatus: 'saving' })
  try {
    await api.save(instance.workbook.save().bytes)
    instance.update({ uploadStatus: 'saved' })
  } catch (error) {
    instance.update({ uploadStatus: 'error' })
    throw error
  }
}
```

`'saved'`, `'saving'`, and `'error'` show a host-controlled state. `null` hides the indicator. `macroRecording` follows the same boundary: `true` means recording, `false` means available but stopped, and `null` hides the indicator. Change it with `update({ macroRecording })` or the matching React/Vue prop.

## Write changes from the host

The host has two write paths. Writes through the `Workbook` and `Sheet` facade are host code that the interaction policy and sheet protection do not gate; use them for prefilled values, server patches, and restored drafts the host has already authorized:

```ts
instance.workbook.batch(() => {
  const sheet = instance.workbook.sheet(0)
  sheet.setValue('B3', 'Approved')
  sheet.setFormula('C3', '=B3&" / "&TEXT(TODAY(),"yyyy-mm-dd")')
})
```

`workbook.batch()` calculates once and records one undo step on a mounted workbook. A batch that writes nothing calculates nothing.

When a write should be decided the way a user edit is, use `applyChanges()`. Each change names a cell as A1 text or a `{ row, col }` address (on `sheet`, the active sheet when omitted) and carries either `input` text or a typed engine `Value` with an optional `formula`. The second argument is required: `history` is `'record'` or `'reset'`, and `origin` is optional and takes `host:` followed by a label:

```ts
const result = instance.applyChanges(
  [
    { at: 'B3', input: 'Approved' },
    { at: 'C3', input: '=B3&" / "&TEXT(TODAY(),"yyyy-mm-dd")' },
  ],
  { history: 'record', origin: 'host:server-sync' },
)

if (result.status === 'refused') reportRefusal(result.rejections)
```

Use `history: 'record'` when the update belongs in the user's undo flow, and `history: 'reset'` for a fresh snapshot that clears the undo history. The batch is all or nothing in every history mode. An applied batch also emits `change`. [Embedding](/cell/embedding#host-owned-updates-and-user-commands) compares the two paths.

The result carries these fields:

- `status` is `'applied'` or `'refused'`.
- `applied` lists the cells whose content changed.
- `rejections` holds the refusal that decided a refused batch.
- `range` is the rectangle written: the target of a paste or fill (whole rows or columns included) or the bounding box of a sparse batch, and `null` when the batch is refused or spans sheets. A cell written with the content it already had lies inside `range` but is not in `applied`.

## Follow the user's role

Keep the interaction policy in application state and call `instance.update({ policy })` when the user's role changes, for example `viewerPolicy()` for a reviewer and `fixedFormPolicy(ranges)` for an editor. The helpers and the `InteractionPolicy` fields are described in [Options](/cell/options#interaction-policy).

<CellEmbedDemo scenario="host-sync" />

## Printer profiles {#printer-profiles}

Browser print APIs do not expose a physical printer's printable area. A desktop or Electron host can pass the printer profiles it knows about through `host`, and refresh them when the user changes printers.

```ts
const host = {
  printerProfiles: [
    {
      id: 'office-a4',
      name: 'Office printer',
      paperSize: 'A4',
      orientation: 'portrait',
      printableBounds: { top: 0.17, right: 0.17, bottom: 0.17, left: 0.17 },
    },
  ],
  printerProfileId: 'office-a4',
  refreshPrinterProfiles: () => window.desktopPrinters.list(),
} as const

const instance = await mount(sheetHost, { host })

await instance.refreshPrinterProfiles()
instance.print('pdf')
```

`PrinterProfile.printableBounds` is expressed in inches. `printerProfileId` selects the active profile; when it is omitted, the best match for the page setup is used. See the exported `PrinterProfile` type for the accepted paper sizes and orientation values.

`instance.refreshPrinterProfiles()` calls `host.refreshPrinterProfiles` and resolves with a copy of the list in effect: the host's new list, the previous one when the host returns none, or `null` when no list was ever supplied. `printerProfilesFromHostDevices(devices)` converts a native API's device list into profiles: one per paper option, or one for a device without paper options. The list is required.

To change the profile list or the active profile later, pass a new `host` to `update()`; it replaces the whole provider set. The host remains responsible for discovering printers and deciding when to refresh the list.

## Native screen capture {#native-screen-capture}

The Insert > Screenshot > Screen Clipping action calls `host.captureScreenClip`. A browser host can omit it; a native shell can return an image URL or `{ src, alt }`.

```ts
const instance = await mount(host, {
  host: {
    captureScreenClip: async () => {
      const image = await window.desktopCapture.selectRegion()
      return image ? { src: image.dataUrl, alt: image.description } : null
    },
  },
})

const image = await instance.captureScreenClip()
```

Return `null` when the user cancels. The host owns the permission prompt and the capture implementation.

## Print and host layout

Call `instance.print()` for the built-in print flow or `instance.print('pdf')` for PDF output. `instance.printDocument()` returns the print document for the active sheet's page setup as `{ html, cssVars }`: a self-contained HTML document whose `@page` rules carry the page setup, and the resolved setup values. It throws an error with code `PRINT_RESOURCE_LIMIT` when the print range is too large to build.

Open Page Setup with `instance.dialogs.open('pageSetup')` when the host supplies its own print button.

Keep the spreadsheet's parent large enough to display the grid and give the parent modal or fullscreen element to `overlays.root` when floating dialogs must stay inside that boundary. The [Embedding guide](/cell/embedding) and [Modal and overlay guide](/cell/modals) show the surrounding layout.

## Read next

- [Hooks and composables](/cell/hooks) — selection, edit notifications, and shared language controls.
- [API surface](/cell/api) — the instance and workbook entry points.
- [React and Vue adapters](/cell/frameworks) — host props and events in each framework.
- [Theming](/cell/theming) — coordinate the grid and host controls.
