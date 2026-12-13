---
title: Install formulon-cell
description: 'Install formulon-cell and mount an Excel-like spreadsheet in a browser page: packages, styles, a first mount, sizing, and disposal.'
---

# Install

The cell packages depend on `@libraz/formulon` and require Node.js 22 or later.

Install the core package:

```sh
npm install @libraz/formulon-cell
```

For framework applications, install one adapter as well, at the same version as the core package:

```sh
npm install @libraz/formulon-cell-react react react-dom
npm install @libraz/formulon-cell-vue vue
```

Import the core stylesheet once in the browser entry point. `@libraz/formulon-cell/styles.css` covers the grid, dialogs, overlays, the ribbon, and all three built-in themes. The individual files under `@libraz/formulon-cell/styles/` (`tokens.css`, `paper.css`, `ink.css`, `contrast.css`, `toolbar.css`) exist for setups that assemble the stylesheet themselves.

```ts
import '@libraz/formulon-cell/styles.css'
```

## Quick start

Give the spreadsheet a host with a defined height. `mount()` replaces the host's children and resolves with a `SpreadsheetInstance` that the host owns.

```html
<div id="sheet" style="height: 480px; min-height: 320px"></div>
```

```ts
import { mount, Workbook, type SpreadsheetInstance } from '@libraz/formulon-cell'
import '@libraz/formulon-cell/styles.css'

const host = document.querySelector<HTMLElement>('#sheet')!
let instance: SpreadsheetInstance | undefined

try {
  const workbook = await Workbook.createDefault({ locale: 'en' })
  instance = await mount(host, {
    workbook,
    ui: { profile: 'standard' },
    locale: 'en'
  })
} catch (error) {
  showSpreadsheetError(error)
}

// Register this with the surrounding view's cleanup hook.
function disposeView() {
  instance?.dispose()
  instance?.workbook.dispose()
  instance = undefined
}
```

::: tip Two locale arguments
The `locale` passed to `Workbook.createDefault()` sets locale-dependent defaults for the new workbook, including its font and default row height. With `platform: 'mac'`, it creates the workbook from the matching measured Mac profile, which also sets the first sheet name and other workbook defaults. The `locale` passed to `mount()` selects the UI language and Excel profile (number formats, separators, and localized function names). Both default to `en`.

A new workbook takes the engine's defaults for its language: font 0 is the profile's theme-linked minor font (Aptos Narrow 11 for English, German and French; 游ゴシック 11 for Japanese; 等线 11 for Chinese; 맑은 고딕 11 for Korean; Tahoma 11 for Thai) and the row height is 18.75 pt for Japanese and 15 pt otherwise, on added sheets too. `Workbook.createDefault` rejects when the profile cannot load.
:::

`Workbook.load(bytes, { locale, platform })` takes the same two options and opens the file under that profile; a file keeps its own defaults. A mount without `workbook` creates one itself, using the mount's `locale` and an explicit `ui.platform` (`mac` or `default`), and disposes it with the instance.

## Errors and cancellation {#errors-and-cancellation}

`Workbook.createDefault()` loads the default Formulon WASM package. The default loader does not require `SharedArrayBuffer` or COOP/COEP headers. A failed WASM or WebAssembly initialization rejects the promise; there is no silent fallback to another engine. `mount()` rejects as well when it cannot mount, so handle both at the host boundary instead of leaving an empty surface. React and Vue report a rejected mount through `onError` and the `error` event and can render a fallback; see [React and Vue adapters](/cell/frameworks#mount-errors-and-framework-fallbacks).

`mount()` also rejects with a `TypeError` when both `workbook` and `seed` are given, and with a `workbook-in-use` failure when another live instance already shows the workbook. `spreadsheetFailureOf(error)` returns the failure kind (`disposed`, `feature-disabled`, `unsupported-platform`, `policy-denied`, `protected`, `limit-exceeded`, or `workbook-in-use`), or `null` for any other error.

Pass `signal` to cancel a mount, for example when the view closes before it finishes. An aborted signal rejects the mount with the signal's reason and releases anything the mount created:

```ts
const controller = new AbortController()
onViewClose(() => controller.abort())

const instance = await mount(host, { workbook, signal: controller.signal })
```

After mount, failures that no call could throw (an extension's setup, a host provider's rejection, a deferred engine failure, or a workbook swap that could not be made) are reported through the instance's `error` event with a `source` of `'extension'`, `'host'`, `'engine'`, or `'workbook'`.

## Host sizing {#host-sizing}

The grid fills the mounted element. Set a height on the host or on a containing layout with a definite height. A flex layout commonly needs `min-height: 0` on the panel that contains the host:

```css
.sheet-panel {
  display: flex;
  min-height: 0;
  height: 100%;
}

.sheet-host {
  flex: 1 1 auto;
  min-height: 320px;
}
```

Call `instance.dispose()` when the host leaves the page. After `dispose()` every other member of the instance throws `disposed`; `dispose()` itself is idempotent and never throws. React and Vue adapters perform the mount and disposal as part of their component lifecycle.

A workbook passed to `mount()` remains caller-owned: dispose it when the application no longer needs it. A workbook the instance created is disposed with the instance. `update({ workbook })` swaps in another caller-owned workbook; when the instance created the previous one, the swap disposes it. A workbook can be shown by only one live instance at a time. The caller may dispose its workbook while it is still mounted, but user input on the grid then throws from the event handler, so dispose the instance or pass the next workbook with `update({ workbook })` before returning to the event loop.

## Optional stub engine

`Workbook.createDefault({ engine: 'stub' })` is an explicit in-memory engine choice for tests and small demos. It is useful when the host does not want to load WASM, but it does not provide the same workbook surface as the default engine; `workbook.engine` reports `'stub'`. Keep the choice visible in test or demo code rather than making it an automatic fallback. A member the stub engine lacks throws a `FormulonError` with `StatusCode.NotImplemented`. The stub has no workbook profiles, so a stub workbook carries no locale font.

## Type declarations

The published declaration files carry the doc comments of the exported symbols, so an editor shows them on hover. No declaration maps ship; go-to-definition opens the `.d.ts` file.

See [Options](/cell/options) for the UI profile and feature choices, and [Bundler setup](/cell/bundler) for a small Vite configuration.
