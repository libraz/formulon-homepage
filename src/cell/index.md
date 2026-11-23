---
title: 'formulon-cell: Excel-like Spreadsheet Component'
description: formulon-cell embeds an Excel-like spreadsheet in a web page, with formula bar, ribbon and dialogs, for React, Vue or plain DOM, powered by Formulon.
---

# formulon-cell

`@libraz/formulon-cell` puts a spreadsheet inside a web page: a canvas-rendered grid with a formula bar, ribbon, sheet tabs, and dialogs, calculated by the Formulon WASM engine. The core package is framework-free DOM code; the React and Vue packages are thin adapters over the same mount call.

::: warning Compatibility status
formulon-cell targets desktop-spreadsheet behavior, but it is still beta. Basic workbook workflows work; dialogs, detailed control behavior, keyboard interaction, and accessibility are not yet guaranteed to match a desktop spreadsheet, and bugs may remain. Treat it as an integration surface to evaluate, not as a drop-in replacement or a finished end-user product.
:::

Install the core and adapter packages at the same version. The packages depend on `@libraz/formulon` and require Node.js 22 or later. See [Install](/cell/install) for the commands and a first mount.

## Packages

| Package | Use it when |
| --- | --- |
| `@libraz/formulon-cell` | The host owns the DOM and lifecycle. |
| `@libraz/formulon-cell-react` | The host application uses React 18 or later. |
| `@libraz/formulon-cell-vue` | The host application uses Vue 3.3 or later. |

<DiagramLayers
  label="The WASM engine @libraz/formulon sits under the formulon-cell core package, which also ships the toolbar and extensions subpaths. The React and Vue adapters and a plain DOM host mount the core."
  caption="Adapters re-export only their own components; Workbook, policy helpers, and types come from the core."
  :layers="[
  { title: 'Engine', nodes: [{ label: '@libraz/formulon', note: 'WASM calculation engine' }] },
  { title: 'Core', nodes: [
    { label: '@libraz/formulon-cell', note: 'Workbook, mount, policy helpers, types' },
    { label: '/toolbar', note: 'Ribbon pieces' },
    { label: '/extensions', note: 'Extension factories' }
  ] },
  { title: 'Host', nodes: [
    { label: '@libraz/formulon-cell-react', note: 'React 18 or later' },
    { label: '@libraz/formulon-cell-vue', note: 'Vue 3.3 or later' },
    { label: 'Plain DOM host', note: 'Calls mount() directly', tone: 'alt' }
  ] }
]" />

The adapters install the core package as a dependency and export only their components, hooks, composables, and the types of their props. Import `Workbook`, the policy helpers, and the types from `@libraz/formulon-cell`, ribbon pieces from `/toolbar`, and extension factories from `/extensions`.

## Choose a starting point

The three demos below configure the same grid differently. The UI controls, the cells a user may edit, and the visible area are independent options.

### Read-only workbook viewer

Use the embedded UI profile with `viewerPolicy()` when the application displays a workbook and lets readers select or copy cells:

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
  contextMenu: { mode: 'disabled' }
})
```

Add a fixed `viewport` when the page shows one bounded report area, such as `{ mode: 'fixed', range: 'A1:I41' }`; see [Options](/cell/options#viewport).

<CellEmbedDemo scenario="viewer" />

### Fixed-input form

Use `fixedFormPolicy()` when an application pre-fills a sheet and accepts values only in declared cells:

```ts
const instance = await mount(host, {
  workbook,
  ui: {
    profile: 'embedded',
    features: { clipboard: true, shortcuts: true }
  },
  policy: fixedFormPolicy(['B3:D21']),
  viewport: { mode: 'fixed', range: 'A1:F25', tabNavigation: 'editable' }
})
```

The host fills initial values through the `Workbook` and `Sheet` facade, which the policy does not gate, while user editing stays under the policy. See [Embedding](/cell/embedding#host-owned-updates-and-user-commands) for the distinction between host writes and policy-checked changes.

<CellEmbedDemo scenario="form" />

### Application-owned controls

Use the `minimal` or `embedded` profile when the surrounding application already has its own toolbar and menus. The host can add a context menu, run a command, or open a built-in dialog from an application button; see [Embedding](/cell/embedding#host-owned-toolbar).

<CellEmbedDemo scenario="profiles" />

## Documentation map

- [Install](/cell/install) — packages, styles, a first mount, sizing, errors, and disposal.
- [Bundler setup](/cell/bundler) — Vite configuration and WASM asset checks.
- [Options](/cell/options) — UI profiles, feature switches, policies, viewport, menus, and runtime changes.
- [Platform and Mac UI](/cell/platform) — choose `default`, `mac`, or `auto` and use Mac-specific surfaces.
- [Language switching](/cell/language-switching) — coordinate UI dictionaries, workbook profiles, formula text, and host controls.
- [Embedding](/cell/embedding) — viewer, form, host-owned controls, and host-owned updates.
- [Modals and dialogs](/cell/modals) — overlay placement and direct dialog entry points.
- [Ribbon toolbar](/cell/toolbar) — the inline or separate ribbon, tab sets, host hooks, and commands.
- [Charts](/cell/charts) — create charts, map workbook cells to series, and configure supported settings.
- [Custom cells and formula hints](/cell/custom-cells) — display formatters and the names autocomplete offers.
- [Framework adapters](/cell/frameworks) — React and Vue component usage.
- [Hooks and composables](/cell/hooks) — host controls that follow selection, edits, and locale.
- [API surface](/cell/api) — public exports and events.
- [Upgrading](/cell/upgrading) — what to change when moving to a new release.
- [Demo](/cell/demo) — an interactive example.
- [Extensions](/cell/extensions) — add, replace, and remove optional UI.
- [Theming](/cell/theming) — built-in themes and CSS token overrides.
- [Internationalization](/cell/i18n) — locale dictionaries and label overrides.
- [Host integration](/cell/host-integration) — files, status, printing, and host callbacks.
- Related: [Formulon](/) is the calculation engine behind the grid, and [formulon-mcp](/mcp/) is the MCP server for AI agents that edit workbooks without a UI.
