---
title: Theming
description: Apply the built-in themes and override the public CSS tokens used by formulon-cell and its floating UI.
---

# Theming

Import `@libraz/formulon-cell/styles.css` once, then choose a built-in theme or provide a small set of CSS variable overrides. The same theme follows the grid, formula bar, menus, and dialogs mounted for that spreadsheet.

## Built-in themes

| Theme | Use it for |
| --- | --- |
| `paper` | Light application layouts; this is the default. |
| `ink` | Dark application layouts. |
| `contrast` | High-contrast layouts with stronger boundaries. |

```ts
instance.update({ theme: 'paper' })
instance.update({ theme: 'ink' })
instance.update({ theme: 'contrast' })
```

`update()` emits `update` with `keys: ['theme']`. When the user picks a theme from the UI, `instance.options.theme` follows and `update` fires with `source: 'user'`; persist the name in the host when the user's choice should survive the next mount, and pass it as the `theme` option.

<CellEmbedDemo scenario="theme-locale" />

## Application and workbook themes

`paper`, `ink`, and `contrast` are application themes. `update({ theme })` changes the grid, ribbon, formula bar, menus, and dialogs for the mounted surface; it does not edit workbook metadata.

The Page Layout ribbon has separate workbook theme presets, `office` and `gray`. They edit the workbook's theme colors and major/minor fonts, persist through workbook save, and each preset action has its own undo/redo entry. A workbook theme therefore can change while the application remains on `paper`, `ink`, or `contrast`.

<DiagramLayers
  label="Two independent themes: the application theme, set with update({ theme }) and not saved in the workbook, and the workbook theme preset, applied from the Page Layout ribbon, saved with the workbook, and undoable."
  caption="Changing one never changes the other."
  :layers="[
  { title: 'Two themes', nodes: [
    { label: 'Application theme', note: 'paper, ink, contrast; update({ theme }); not saved' },
    { label: 'Workbook theme preset', note: 'office, gray; Page Layout ribbon; saved, one undo step', tone: 'alt' }
  ] }
]" />

## Use a brand theme

Any string can be used as a theme name. A custom name requires a complete CSS palette; it does not inherit `paper`, `ink`, or `contrast`. The common recipe keeps the built-in `paper` theme and scopes brand overrides to a host-owned wrapper:

```css
.report-editor .fc-host[data-fc-theme="paper"],
.report-editor .fc-overlay-portal[data-fc-theme="paper"] {
  --fc-accent: #7c3aed;
  --fc-accent-strong: #6d28d9;
  --fc-accent-soft: color-mix(in srgb, var(--fc-accent) 12%, transparent);
  --fc-bg-rail: #f5f3ff;
  --fc-rule: #ddd6fe;
}
```

```ts
const instance = await mount(host, {
  workbook,
  theme: 'paper',
  overlays: { root: overlayPortal },
})
```

Place `overlayPortal` inside the same `.report-editor` wrapper. This applies the overrides to menus and dialogs outside the grid subtree while keeping them scoped to this spreadsheet.

## Public grid tokens {#public-grid-tokens}

The supported token names are declared in `styles/tokens.css`. Common groups are:

| Group | Example tokens | Affects |
| --- | --- | --- |
| Surfaces | `--fc-bg`, `--fc-bg-elev`, `--fc-bg-rail`, `--fc-bg-header`, `--fc-bg-hover` | Grid and surrounding control backgrounds. |
| Text | `--fc-fg`, `--fc-fg-strong`, `--fc-fg-mute`, `--fc-fg-faint` | Cell and supporting text. |
| Lines | `--fc-rule`, `--fc-rule-strong`, `--fc-rule-soft` | Gridlines and separators. |
| Headers | `--fc-header-bg`, `--fc-header-rule`, `--fc-header-fg`, `--fc-header-fg-active`, `--fc-header-fg-filtered`, `--fc-header-fg-active-weight`, `--fc-header-strip-outer`, `--fc-header-strip-inner`, `--fc-header-rule-outer`, `--fc-header-active-bar` | Row and column header fill, the rule between header cells, and their text. `--fc-header-fg-active` colors a selected header and `--fc-header-fg-active-weight` sets its weight (600 by default); `--fc-header-fg-filtered` colors the row numbers a filter lets through. The strip tokens set the gradient from the outer edge to the grid side and both default to `--fc-header-bg`. `--fc-header-rule-outer` is the rule at the strip's outer edge and defaults to `--fc-header-rule`. `--fc-header-active-bar` is the bar under a selected header: it defaults to the accent, and `transparent` removes it. `--fc-header-bg` and `--fc-header-rule` default to `--fc-bg-rail` and `--fc-rule`; the Mac platform sets its own values. |
| Selection | `--fc-accent`, `--fc-accent-strong`, `--fc-accent-soft`, `--fc-selection-fill` | Focus and selected ranges. |
| Cell values | `--fc-cell-auto-fg`, `--fc-cell-error-fg`, `--fc-cell-formula-fg`, `--fc-cell-bool-fg`, `--fc-cell-num-fg` | Value-specific text colors. `--fc-cell-auto-fg` is the automatic color for cell text without an explicit color: pure black in `paper` and `contrast`, and `--fc-fg` in `ink`. In `paper`, the other four value tokens default to it. |
| Typography | `--fc-font-ui`, `--fc-font-mono`, `--fc-text-cell`, `--fc-cell-text-size`, `--fc-text-header` | Fonts and cell sizing. `--fc-cell-text-size` is the size the grid and the in-cell editor actually use and defaults to `--fc-text-cell`; the Mac platform sets it to 16px (12 pt), so override it there. |
| Dialog surfaces | `--fc-radius-md`, `--fc-shadow-8`, `--fc-shadow-16` | Floating controls and dialogs. |

<CellTokenCascade :labels='{
  paperNote: `.fc-host[data-fc-theme="paper"] — the default`,
  attrNote: `selected by data-fc-theme, written by update({ theme })`
}' />

Override tokens directly on `.fc-host`. Apply the same overrides to its `.fc-overlay-portal` when controls are outside the host subtree; the portal copies the theme name and the `--fc-*` custom properties set inline on the host element, such as `host.style.setProperty('--fc-accent', '#0f766e')`, and drops one when it is removed from the host. Variables declared in a stylesheet are not copied, so give them the `.fc-overlay-portal` selector as in the example below. An ancestor selector can scope those rules, but setting only ancestor variables does not override the bundled host declarations.

```css
.report-editor .fc-host,
.report-editor .fc-overlay-portal {
  --fc-font-ui: "Inter", system-ui, sans-serif;
  --fc-text-cell: 14px;
  --fc-bg-rail: #f8fafc;
  --fc-accent: #0f766e;
}
```

The page view tokens (`--fc-page-*`), menu icon tokens, motion tokens, and full token list are available in `styles/tokens.css`. Token names outside that file are implementation details.

## Coordinate a separate ribbon

The ribbon reads its own `--fc-tb-*` tokens; [Ribbon toolbar](/cell/toolbar#styling) explains which follow the grid accent and how to theme a separate toolbar.

## Host pages with an element reset {#element-reset}

Every package rule, the ribbon included, sits in a cascade layer (`fc.reset` through `fc.chrome`), so unlayered host CSS wins without `!important`. The same holds for an unlayered element reset such as `button { padding: 0 }` from a docs theme, Tailwind preflight, or a normalize-style sheet. Hand those elements back with a rule at the reset's own specificity, loaded after it, listing the elements the reset touches:

```css
:where(.fc-host, .fc-overlay-portal) :is(button, input, select, textarea) {
  all: revert-layer;
}
```

`:where()` keeps the specificity equal to the reset's, so the host's own class-level overrides still win.

## Overlay and modal colors

Dialogs and menus receive the theme name and the host element's inline `--fc-*` custom properties through their overlay root. Variables declared in a stylesheet on `.fc-host` do not reach the portal; select `.fc-overlay-portal` as well. If the spreadsheet is inside a native `<dialog>`, a fullscreen element, or an application modal, set `overlays.root` to that element so the floating UI stays inside the same visual boundary. The [Modal and overlay guide](/cell/modals) covers placement; the token names remain the same.

## Read next

- [API surface](/cell/api#theme-controller) — switch themes from application code.
- [React and Vue adapters](/cell/frameworks) — import and size framework components.
- [Extensions](/cell/extensions) — choose the feature surface before styling it.
