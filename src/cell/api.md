---
title: formulon-cell API surface
description: Choose the package entry point, mount a spreadsheet, and connect the live instance to your application.
---

# API surface

Most applications use three pieces from `@libraz/formulon-cell`: `Workbook` for file and workbook data, `mount()` for the UI, and the `SpreadsheetInstance` it resolves with for host actions. React and Vue add framework components and hooks over the same instance.

## Import map

| Need | Import |
| --- | --- |
| Mount the vanilla DOM component | `@libraz/formulon-cell` → `mount` |
| Load, edit, or save workbook data | `@libraz/formulon-cell` → `Workbook`, `Sheet`, `SAVE_FORMATS` |
| Resolve a platform | `@libraz/formulon-cell` → `resolveSpreadsheetPlatform` |
| Read what a UI profile turns on | `@libraz/formulon-cell/extensions` → `resolveSpreadsheetUiOptions`, `isFeatureDefaultOff` |
| Mount a ribbon or read its model | `@libraz/formulon-cell/toolbar` → `ribbon`, `mountToolbar`, `buildRibbonModel`; the `InstanceRibbon` type is also exported from the root. See [Ribbon toolbar](/cell/toolbar) |
| Restrict a viewer or form | `@libraz/formulon-cell` → `viewerPolicy`, `fixedFormPolicy` |
| Add or replace optional UI | `@libraz/formulon-cell/extensions` → extension factories and the `Extension` types |
| Tell a formulon-cell refusal from other errors | `@libraz/formulon-cell` → `spreadsheetFailureOf` |
| Load one locale dictionary | `@libraz/formulon-cell/i18n/en` (also `ja`, `de`, `fr`, `zh`, `ko`, `th`) |
| Lay out chart drawing elements without a spreadsheet | `@libraz/formulon-cell/charts` → `layoutChart`; see [Charts](#charts) |
| Bind the spreadsheet to another framework's components | `@libraz/formulon-cell/adapter` → `SPREADSHEET_OPTION_KEYS`, `optionsFromProps`, `patchFromOptions`, `propsPatch`, `reconcileProps`, `sameProp`, `ribbonHooksKey`, `forwardRibbonHooks`, `isLiveSpreadsheet`, `subscribeToSpreadsheet`, `subscribeToSelection`, `subscribeToLocale`, and the `SpreadsheetSubscriber` type; the helpers the React and Vue packages are built on |
| React component and hooks | `@libraz/formulon-cell-react` |
| Vue component and composables | `@libraz/formulon-cell-vue` |
| Styles | `@libraz/formulon-cell/styles.css` (grid, dialogs, ribbon, all themes) |

The root entry point exports `mount`, the `Workbook` facade, the policy helpers, and the types their signatures use. It does not export internal modules or re-export the engine's types. Import those from `@libraz/formulon`, listed as a direct dependency at the engine version the cell release uses.

The published type declarations carry the doc comments of every exported symbol, so an editor shows them on hover, and they are the complete symbol list. No declaration maps ship, so go-to-definition lands in the `.d.ts` files.

This page explains how the main pieces fit together.

## Workbook {#workbook}

`Workbook` is the object shared by the file layer and the spreadsheet UI.

```ts
import { mount, Workbook } from '@libraz/formulon-cell'

const workbook = await Workbook.createDefault()
const instance = await mount(host, { workbook })

const { bytes } = instance.workbook.save()
const loaded = await Workbook.load(new Uint8Array(fileBytes))
instance.update({ workbook: loaded })
workbook.dispose()

function closeView() {
  instance.dispose()
  loaded.dispose()
}
```

Use `Workbook.createDefault()` for a new workbook and `Workbook.load()` for `.xlsx` or `.xlsb` bytes obtained from a file or an API. Pass the workbook to `mount()` when the host must prepare or load data first.

`save()` returns `{ bytes, format, losses }`, written in the format the workbook was loaded from unless `format` says otherwise. [Host integration](/cell/host-integration#saved-state) lists what the file keeps, how to read load and save losses, and how to write `.xlsb`.

`createDefault({ locale, platform })` creates a workbook with the defaults of the `default` or `mac` platform, and `load(bytes, { locale, platform })` opens a file under that host profile. See [Platform and Mac UI](/cell/platform#sheet-geometry).

`workbook.sheet(ref)` returns a `Sheet` by position, name, or facade. Its cell members take A1 text, as in `sheet.setValue('B4', 100)` and `sheet.getValue('B4')`, and are the engine's `Sheet` members of the same name. The workbook also registers [host functions](/cell/custom-cells#host-functions).

Wrap a multi-cell write in `workbook.batch(() => { … })` to calculate once and record one undo step instead of one per cell. A user action, such as a paste or a fill, is one calculation in the same way, and so is an `applyChanges()` call; in a workbook with a circular reference, an iterating cycle advances once per batch, not once per cell. A batch that writes nothing calculates nothing.

`workbook.on('change', listener)` reports the cells and other parts each operation changed, with the `origin` of its writes. One event carries one origin.

- A `Workbook` or `Sheet` setter and `batch()` report it synchronously, before they return.
- A write made outside them, by `instance.applyChanges()` or an edit in the grid, is reported one microtask later, after the write's own values and the instance's synchronous `cell` and `change` events.

The instance's `cell` events for the writes of one batch or user action come after its calculation, in write order, and carry the calculated values. In a workbook set to manual calculation they come as the writes happen.

A `Workbook` or `Sheet` setter whose calculation fails after the write keeps the write, records it for undo and announces it, then throws the engine error, whose `context` includes `edit=applied`. On the user's write path (`applyChanges()`, edits in the grid), a write the engine refuses returns the whole batch refused with nothing written. A calculation that fails after every write landed leaves the batch applied as one undo step and is reported afterwards as an `error` event with `source: 'engine'`.

`workbook.engineVersion` is the version of the calc engine the workbook runs on, and `workbook.engine` is `'wasm'`, or `'stub'` for the opt-in stub engine, whose `engineVersion` is `'stub'`. [Install](/cell/install#host-sizing) explains which workbook the instance disposes.

Sheet and table names resolve with the engine's name rules. `sheet.copy({ insertBefore, newName })` copies a sheet with its cells, formats and objects.

`sheet.findAll({ query, matchCase, matchEntireCell, matchByte, lookIn, searchBy, range })` lists the cells a query finds in values, formulas, notes or threaded comments, comparing as the Find dialog does. `sheet.replaceAll({ ..., replacement })` replaces in constants or formulas as one undo step. Like the other `Sheet` writes, it is not gated by the interaction policy.

`workbook.getCalcMode()` / `setCalcMode()` and `getIterative()` / `updateIterative()` read and change the calculation settings. Leaving Manual recalculates what the edits made under it left dirty, a mounted ribbon shows the new mode, and `workbook.on('change')` reports the `'calc'` part.

An engine failure throws a `FormulonError`. A read of an optional list (merges, hyperlinks, conditional formats, tables, external links, passthrough parts) returns an empty list when the engine cannot provide one.

Sheet protection has three members. Like the other `Sheet` writes, they are not gated by the interaction policy.

| Member | Behaviour |
| --- | --- |
| `sheet.protect(options?)` | Returns a promise and protects the sheet with the `allow*` flags of `ProtectOptions`. Its `password` is hashed with Web Crypto (SHA-512, salted, 100,000 spins, as Excel writes it) and only the hash reaches the workbook. Without Web Crypto, a call with a `password` rejects with a `FormulonError` of status `NotImplemented` |
| `sheet.unprotect(password?)` | Also returns a promise. It removes the protection, leaves an unprotected sheet as it is, and rejects with a failure of kind `protected` when the sheet has a password and the one given does not match |
| `sheet.getSheetProtection()` | Returns the current protection record, or `null` |

## Mounting and the live instance

```ts
import { mount } from '@libraz/formulon-cell'

const instance = await mount(host, {
  ui: {
    profile: 'standard',
    features: { comments: true },
  },
  locale: 'en',
})

instance.update({ theme: 'ink' })
instance.dialogs.open('findReplace', { tab: 'find' })
instance.dispose()
```

The host element's children are replaced by the mount. Give it a height in the surrounding layout and import `@libraz/formulon-cell/styles.css`. The options cover the UI profile and feature switches, policies, the viewport, context menus, overlay roots, locale, extensions, the ribbon, and host providers; [Options](/cell/options) lists them, and the [Embedding guide](/cell/embedding) shows them in application-shaped examples.

The `SpreadsheetInstance` is the main host API:

| Member | Use it for |
| --- | --- |
| `host`, `workbook`, `options` | The mounted element, the workbook shown, and the current effective options. |
| `update(patch)` | Change any option except `seed` and `signal`; see [Options](/cell/options#runtime-changes). |
| `applyChanges(changes, { history })` | Write cells as a user edit would: decided by the policy and sheet protection, all or nothing. |
| `importCsv(text, { at })` | Import CSV as the user's import does, decided by the policy, one undo step. |
| `selection` | `get()` the current selection, `set(ref)` or `extend(ref)` it with A1 text, and `on('change')`. Setting or extending the selection releases a selected chart, shape, or picture, as clicking a cell does. |
| `viewport` | `scrollTo(ref)`, which makes `ref` the active cell and releases a selected object, the active sheet's `zoomPercent`, and the current `options`. |
| `history` | `undo()`, `redo()`, `repeat()` (F4), `clear()`, the `canUndo` / `canRedo` / `canRepeat` flags, and `on('change')`. Facade writes on the workbook land here too. |
| `commands` | `execute(id)` a ribbon or cell command, and `can(id)` or `can(intent)` to ask whether it, a selection, a copy, or an edit would be allowed. |
| `dialogs` | `open(id, options?)`, `close(id)`, and `canOpen(id)` for the built-in dialogs; see [Modals and dialogs](/cell/modals#open-a-built-in-dialog-from-host-ui). |
| `audit` | `tracePrecedents(at)`, `traceDependents(at)`, `clear()`, and `list()` for formula trace arrows. |
| `watches` | The Watch Window's cells: `add`, `remove`, `has`, `list`, `clear`, and `on('change')`. Watches are a view of the spreadsheet and are not saved. |
| `extensions` | `add(extension)`, `remove(id)`, `get(id)`, and `list()`; see [Extensions](/cell/extensions). |
| `i18n` | The UI `locale` and `strings`, `override(locale, strings)`, and `on('change')`; see [Internationalization](/cell/i18n). |
| `cells`, `formulaHints` | Display formatters and the extra names autocomplete offers, beside built-in, LAMBDA and host functions; see [Custom cells and formula hints](/cell/custom-cells). |
| `clipboard`, `formatPainter`, `borderDraw` | The copy and paste, Format Painter, and Draw Borders handles; `null` when the matching feature is off. `clipboard.pasteSpecial(options)` returns a `ChangeBatchResult`. |
| `toolbar` | The ribbon `update({ toolbar: ribbon() })` placed above the grid, or `null`; see [Ribbon toolbar](/cell/toolbar#toolbarinstance). |
| `measureColumnWidths(range)`, `measureRowHeights(range)` | Fitted sizes of the columns or rows of an A1 range, in pixels, without resizing the sheet. |
| `focus()` | Move keyboard focus to the sheet's grid, the sheet's one Tab stop. |
| `print(mode?)`, `printDocument()`, `refreshPrinterProfiles()`, `captureScreenClip()` | Host-facing print and capture actions; see [Host integration](/cell/host-integration). |
| `on(event, listener)` | Subscribe to instance events; the returned function unsubscribes. |
| `disposed`, `dispose()` | Release the mounted UI; after `dispose()` every other member throws `disposed`. The instance also implements `Symbol.dispose`. |

A refused call throws a `FormulonError`; `spreadsheetFailureOf(error)` returns its kind: `feature-disabled` when the feature the call needs is off, `policy-denied` or `protected` when the policy or protection blocks it, `unsupported-platform` when the platform profile has no such dialog, `limit-exceeded`, `workbook-in-use`, or `disposed`.

Spreadsheets mounted on the same page share one paste-delimiter memory: after a delimited Text to Columns run in any of them, plain text pasted into any of them splits on that run's delimiters, as it does across open workbooks in the desktop application.

## Extensions {#extensions}

`ui.profile` chooses the starting set of built-in features and `ui.features` switches individual ones; [Options](/cell/options#ui-profile-and-feature-switches) lists what each profile turns on. [Extensions](/cell/extensions) covers the factories, custom extensions, and replacing a built-in.

## Events

`instance.on(name, listener)` returns an unsubscribe function. The event payloads are typed in TypeScript.

| Event | Payload | Use it for |
| --- | --- | --- |
| `change` | `ChangeBatchResult` (`status`, `applied`, `rejections`, `range`) plus `origin` | React to an applied batch of user edits or `applyChanges()` writes. A refused `applyChanges()` call reports its refusal in the returned result instead. Facade writes are reported by `workbook.on('change')`. |
| `cell` | `{ sheet, at, value, origin }` | Mirror one changed value. |
| `workbook` | `{ workbook }` | React to a workbook swap. |
| `recalc` | `{ cells }`: the writes the recalculation answered | Refresh host content that depends on calculated cells. Recomputed dependents are not listed. |
| `update` | `{ keys, source }` | Persist an option the API or the user changed; `source` is `'api'` or `'user'`. From `update()`, `keys` lists every key the patch passed, including one set to its current value; a `'user'` update lists a key only when its value changed. |
| `error` | `{ error, source }` | Report a failure no call could throw: `'extension'`, `'host'`, `'engine'`, or `'workbook'`. |

Selection and language changes have their own subscriptions:

```ts
const offSelection = instance.selection.on('change', ({ sheet, active, ranges }) => {
  inspector.show({ sheet, active, ranges })
})
const offLocale = instance.i18n.on('change', ({ locale }) => savePreference(locale))

offSelection()
offLocale()
```

The selection state carries the active sheet index, the `active` cell, the `range` it is in, and every selected range in `ranges`, the active one first. Ranges are `CellRect` objects (`firstRow`, `firstCol`, `lastRow`, `lastCol`).

For save flows and trusted updates, see [Host integration](/cell/host-integration).

## Commands and dialogs {#commands}

`instance.commands.execute(id)` runs a ribbon command, or a cell command such as `openHyperlink`, on the current selection. A command keeps a selected chart, shape, or picture, as the ribbon does, so a command that acts on the object runs on it. It throws `policy-denied` or `protected` when the command may not run; `commands.can(id)` answers first.

`commands.can()` also takes an intent: `{ kind: 'select' }`, `{ kind: 'copy' }`, or `{ kind: 'edit', operation, sheet?, at }`, decided as `applyChanges()` decides a batch over the same cells. The answer follows the policy, the protection, and the selection, so ask again after an `update`, a `change`, or a selection change.

`buildRibbonModel()` from `@libraz/formulon-cell/toolbar` lists the command IDs; see [Ribbon toolbar](/cell/toolbar#tabs-and-display).

Use `instance.dialogs.open(id, options?)` when the action opens one of the built-in dialogs, for example `'format'` or `'pageSetup'`. On Mac, `dialogs.open('functionArguments', { name?, category? })` opens the nonmodal picker; `category` is ignored when `name` names a function.

```ts
instance.dialogs.open('functionArguments')
instance.dialogs.open('functionArguments', { category: 'math' })
instance.dialogs.open('functionArguments', { name: 'SUM', category: 'text' }) // category is ignored
```

Formatting commands include every selected area. Named styles apply their `includedGroups` across all selected areas. The Format Cells dialog exposes the underline style selector. Policy authorization checks every area before applying the formatting action; a denial aborts the whole action. Cell protection can separately limit which cells receive formatting.

Ribbon AutoFit commands use every selected area. Each area keeps its own cross-axis span. When a row or column appears in more than one area, the largest measured size wins, and the complete command is one undo step.

`formatA1Cell(row, col, absolute?)` formats a zero-based row and column for host labels:

```ts
import { formatA1Cell } from '@libraz/formulon-cell'

const label = formatA1Cell(3, 1) // B4
const pinned = formatA1Cell(3, 1, true) // $B$4
```

## Units for cell and sheet layout

`instance.measureColumnWidths()`, `measureRowHeights()`, and AutoFit results use CSS pixels. Column measurement reserves width for filter and table-header controls.

Font sizes in the ribbon and in the workbook are typographic points; the conversion is `px = pt * 96 / 72`. Formulon stores row heights in points and column widths in characters; the cell layer converts those values at the engine boundary, using the workbook platform's column-width model (`default` or `mac`).

Pixels here are canonical sheet pixels. On screen they are multiplied by the sheet zoom (10% to 400%) and the platform's screen scale; see [Platform and Mac UI](/cell/platform#sheet-geometry). The ribbon's Row Height and Column Width commands take points and characters.

## CSV import and export

`Sheet.exportCsv()` and `Sheet.importCsv()` read and write CSV text on one sheet:

```ts
const sheet = instance.workbook.sheet(0)
const csv = sheet.exportCsv({ locale: 'de-DE', delimiter: ';' })
sheet.importCsv(csv, { at: 'A1', locale: 'de-DE', delimiter: ';' })
```

`delimiter` accepts `,` or `;` and defaults to `,`.

- Export writes the sheet's used range unless `range` names another, and defaults to the workbook's locale. Pass a locale to format numbers and booleans for a regional CSV file.
- Import reads from `at` the way typing each field would, in `locale` or the workbook's locale.
- `Sheet.importCsv()` is host code and writes every field, protected sheet or not, and throws `limit-exceeded` above 100,000 cells.
- `instance.importCsv(text, { at })` is the import the user's policy and protection decide. It returns a `ChangeBatchResult` and reports a refusal, or more than 100,000 cells, in `rejections` instead of throwing.

To export what the user has selected, pass `instance.selection.get().range` as `range`.

## Language and strings {#i18n-controller}

```ts
try {
  instance.update({ locale: 'ja' })
} catch {
  showLanguageError()
}
instance.i18n.override('ja', {
  contextMenu: { copy: 'コピー' },
})
```

`instance.i18n.locale` is the committed locale, and `instance.i18n.strings` the resolved labels.

- `update({ locale })` is the runtime path. It synchronizes the workbook profile and throws a `FormulonError` when the change is rejected, keeping the current locale.
- `i18n.override(locale, strings)` layers label overrides over a locale's dictionary.
- `i18n.on('change')` reports every locale or label change.

See [Language switching](/cell/language-switching) for the selector, formula text, edit commit, and rejection behavior, and [Internationalization](/cell/i18n) for overrides and subscriptions.

## Theme {#theme-controller}

```ts
instance.update({ theme: 'paper' })
instance.update({ theme: 'ink' })
instance.update({ theme: 'contrast' })
instance.update({ theme: 'brand' }) // requires a full custom palette
```

Built-in themes are `paper`, `ink`, and `contrast`. A custom name selects host CSS rules scoped to `data-fc-theme`; it requires a complete custom palette and does not inherit a built-in theme. See [Theming](/cell/theming) for token overrides.

## Charts {#charts}

Formulon-cell reads chart series from workbook cells and renders supported chart families. The workbook stores chart settings and data references; formulon-cell provides the browser UI. For a hands-on example, open the [full spreadsheet demo](/cell/demo), select `A1:C9`, then choose a chart from the Insert ribbon. The [Charts guide](/cell/charts) covers the data layout, chart settings, and implementation limits.

## Drawings {#drawings}

`sheet.listDrawings()` lists every object of a sheet's drawing in stacking order. `sheet.listShapes()`, `sheet.shape(ref)` and `sheet.addShape(spec)` reach its shapes, and `listPictures()`, `picture(ref)`, `addPicture()`, `listSlicers()`, `slicer(ref)` and `addSlicer()` its pictures and slicers. A `Shape` has the engine `Shape` members of the same name. `getProperties()` returns the shape's own properties, including the text-frame keys `textAnchor`, `textAlign`, `textInsetLeftPt`, `textInsetTopPt`, `textInsetRightPt`, `textInsetBottomPt`, `fontSizePt` and `fontColor`. `getEffectiveStyle()` returns the fill, outline, font scheme, font colour and font size the shape is drawn with once its style is resolved against the theme. [Shapes](/workbook/shapes) describes both records.

A shape, text box, picture or chart inserted from the ribbon takes the name the engine gives it: the word for its kind in the workbook profile's language and the object id less one. A rectangle, a text box and a picture inserted in that order are `Rectangle 1`, `TextBox 2` and `Picture 3`. The word follows the workbook profile, not the UI language, and ink objects take the engine's picture name. Code that looks a drawing up by name reads the name from the object instead of assuming one ([Default names](/workbook/shapes#default-names)).

A shape inserted from the ribbon is drawn and saved with the theme style the engine gives it: the accent fill, a darker outline and light text. A text box takes the engine's white fill and grey outline. A fill or outline the user sets is written as the shape's own and replaces only that part; clearing it returns the shape to its style.

Shape text is drawn with the shape's text anchor, alignment and insets, in the font colour, size and theme font (heading or body) the shape draws with. The in-place text editor uses the same box, insets, anchor and line height, so text stays where it is when editing starts and ends.

### Known limitations {#drawing-limitations}

- A shape text anchor of justify (`just`) is drawn as top.
- A shape text anchor of distributed (`dist`) is drawn as top.
- A shape text alignment of distributed (`dist`) is drawn as left.
- A shape text alignment of Thai distributed (`thaiDist`) is drawn as left.
- A shape text alignment of justify (`just`) is drawn as left.
- A shape text alignment of low justify (`justLow`) is drawn as left.
- A shape's line spacing is drawn as a fixed 1.2 em line height.
- A shape's second and later paragraphs are drawn with the first paragraph's alignment, size and colour.

## Read next

- [Hooks and composables](/cell/hooks) — selection, edit notifications, and shared language controls.
- [Language switching](/cell/language-switching) — the selector, runtime host API, workbook profiles, formulas, and rejection cases.
- [Embedding](/cell/embedding) — choose options for a full, minimal, or embedded surface.
- [Platform and Mac UI](/cell/platform) — platform resolution, Mac dialogs, and argument help.
- [Ribbon toolbar](/cell/toolbar) — the inline and separate ribbon, tab sets, and command dispatch.
- [Custom cells and formula hints](/cell/custom-cells) — display formatters and autocomplete names.
- [React and Vue adapters](/cell/frameworks) — component props, events, hooks, and composables.
- [Host integration](/cell/host-integration) — files, save state, printing, and native hooks.
- [Extensions](/cell/extensions) — add, replace, and remove optional UI.
- [Theming](/cell/theming) — built-in themes and CSS token overrides.
- [Internationalization](/cell/i18n) — locale dictionaries and label overrides.
- [Modals and dialogs](/cell/modals) — overlay placement and dialog entry points.
