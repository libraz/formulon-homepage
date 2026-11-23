---
title: Language switching
description: Keep formulon-cell labels, formula syntax, workbook profiles, and host controls in sync when the user changes language.
---

# Language switching

`formulon-cell` changes more than the labels around the grid. A built-in locale selects the UI dictionary and the matching Formulon workbook profile, so number formats, dates, booleans, separators, and formula-bar text follow the same choice.

Function names are localized only where the profile provides aliases; Japanese renames only a few, and Simplified Chinese, Korean, and Thai keep the canonical English function names.

Use the mounted `SpreadsheetInstance` as the host-facing control point. `instance.i18n.locale` reports the committed locale, and `instance.update({ locale })` either completes the whole change or throws and keeps the current locale.

## Try the complete flow

<LocaleSwitchDemo />

The demo keeps one workbook mounted while it changes the selector, UI labels, workbook profile, calculated value, and localized input. It compares the localized display with the canonical formula preserved in the workbook. The failure behavior for an open modal, Find/Replace panel, comment editor, filter menu, Mac Function Arguments palette, or rejected profile write is documented below.

## Mount with a locale and an optional selector

Pass a short built-in id or a valid language-region tag at mount time. The native selector is opt-in because many hosts already have a language menu of their own:

```ts
import { mount, Workbook } from '@libraz/formulon-cell'
import '@libraz/formulon-cell/styles.css'

const workbook = await Workbook.createDefault({ locale: 'de-DE' })
const instance = await mount(host, {
  workbook,
  locale: 'de-DE',
  ui: {
    profile: 'full',
    features: { localeSwitcher: true },
  },
})

console.log(instance.i18n.locale) // 'de-DE'
console.log(instance.workbook.getProfileId()) // 'win-365-de_DE'
```

The built-in dictionaries are `en`, `ja`, `de`, `fr`, `zh`, `ko`, and `th`. Their matching profile suffixes are `en_US`, `ja_JP`, `de_DE`, `fr_FR`, `zh_CN`, `ko_KR`, and `th_TH`; Traditional Chinese tags add `zh_TW`. A `default` UI platform uses the `win-365-*` profiles and `mac` uses `mac-365-*`.

| UI locale | Dictionary | Default platform | Mac platform |
| --- | --- | --- | --- |
| `en` or `en-US` | English | `win-365-en_US` | `mac-365-en_US` |
| `ja` or `ja-JP` | 日本語 | `win-365-ja_JP` | `mac-365-ja_JP` |
| `de` or `de-DE` | Deutsch | `win-365-de_DE` | `mac-365-de_DE` |
| `fr` or `fr-FR` | Français | `win-365-fr_FR` | `mac-365-fr_FR` |
| `zh` or `zh-CN` | 中文 | `win-365-zh_CN` | `mac-365-zh_CN` |
| `zh-TW`, `zh-HK`, `zh-MO`, or `zh-Hant` | 中文 (the `zh` dictionary) | `win-365-zh_TW` | `mac-365-zh_TW` |
| `ko` or `ko-KR` | 한국어 | `win-365-ko_KR` | `mac-365-ko_KR` |
| `th` or `th-TH` | ไทย | `win-365-th_TH` | `mac-365-th_TH` |

The profile follows the tag's language subtag. A tag with one of these built-in languages selects that language's profile whatever its region, script, variant, or private-use subtags: `en-GB` uses the English `win-365-en_US` or `mac-365-en_US` profile, and `de-Latn-DE`, `de-DE-posix`, and `de-brand` use `de_DE`.

`mount()` on both platforms and `update({ locale })` resolve a tag the same way. The tag remains the committed `instance.i18n.locale`; the built-in selector represents `en-GB` with the short `en` option.

A tag whose language has no profile, such as `x-private`, keeps the workbook's current profile on `update()`, and `mount()` gives it the default `en_US` profile.

The one exception is Chinese, where the region or script decides between two profiles: `zh-TW`, `zh-HK`, `zh-MO`, and the `Hant` script (`zh-Hant`) select the Traditional Chinese profile (`zh_TW`, with its own Mac default font) instead of `zh_CN`. A script wins over a region, so `zh-Hans-HK` selects `zh_CN`.

The UI labels still come from the `zh` dictionary, which is Simplified Chinese. For Traditional labels, add a complete dictionary under the same tag with `instance.i18n.override('zh-TW', dictionary)`; the profile follows the tag.

`Workbook.createDefault({ locale })` reads a tag the same way, and a locale outside the built-in languages falls back to `en_US` defaults.

`localeSwitcher` is off by default in every profile. Enable it with `ui.features.localeSwitcher: true` at mount or through `update({ ui })`. A host that owns its language menu leaves it off and calls `instance.update({ locale })` from its own control.

## Change language from the host {#change-language-from-the-host}

```ts
function changeLanguage(next: string) {
  try {
    instance.update({ locale: next })
  } catch {
    showLanguageError('The spreadsheet kept its current language.')
    return
  }

  savePreference(instance.i18n.locale)
  renderProfile(instance.workbook.getProfileId())
}

const off = instance.i18n.on('change', ({ locale }) => {
  languageMenu.value = locale
})
```

`update({ locale })` is atomic from the mounted instance's point of view. Before changing the profile, it commits an open inline or formula-bar edit using the old locale. The workbook profile is then changed, read back, and recalculated once.

The call fails in these cases:

- A visible modal, Find/Replace panel, comment editor, or filter menu blocks the request: `update()` throws a `FormulonError` and keeps the surface, its draft, and the current locale intact.
- The edit cannot be committed, the engine rejects the profile, the readback is unexpected, or recalculation fails: the mount restores the previous profile and UI locale and throws.

A call with the current locale succeeds and does not recalculate again.

A successful change emits `update` with `keys: ['locale']`, and `i18n.on('change')` reports the new strings. A change the user makes in the built-in selector emits `update` with `source: 'user'`.

Label overrides and subscriptions are covered in [Internationalization](/cell/i18n).

### Theme fonts {#theme-fonts}

A locale switch changes the face theme fonts draw in, as the spreadsheet does. The engine names a font linked to the theme's major or minor font from the workbook theme and the current profile, so a sheet opened under the Japanese profile draws its theme-linked cells in the theme's Japanese face, and, as soon as the UI switches to English, in the theme's Latin face, without reopening the workbook.

A font's charset does not select the face. Shape text, which has no font record, takes the theme's minor face for the profile's script.

### Function Arguments palette on Mac {#function-arguments-palette-on-mac}

On Mac, an open Function Arguments palette owns a formula draft that cannot be translated in place. `update({ locale })` throws, keeps the palette and its draft open, and leaves the old locale active. Close or commit the palette, then retry the change.

## Custom ids and regional tags {#custom-ids-and-regional-tags}

The dictionary resolver uses the base language of a BCP 47 or underscore tag. `en-US`, `en_US`, and `en` therefore use the English dictionary.

A custom id such as `de-brand` can carry a complete host dictionary added with `i18n.override()`, or it falls back to the built-in German dictionary because its base language is `de`. The base language also selects the workbook profile, so `de-brand` gives German formula semantics, as `de` does.

An id with no built-in base language and no host dictionary resolves to the default English dictionary, and `update()` keeps the workbook's profile for it.

```ts
import { type Strings } from '@libraz/formulon-cell'

const brandStrings: Strings = loadBrandDictionary()
instance.i18n.override('de-brand', brandStrings)

// Labels use the host dictionary; the workbook takes the German
// profile because the tag's language is de.
instance.update({ locale: 'de-brand' })
```

To change the UI text without moving the formula profile, leave `locale` as it is and pass the text through the `strings` option or `instance.i18n.override()` for the current locale. See [Workbook language and formula profiles](/workbook/language) for the engine-side profile facts and conversion rules.

## Formula, value, and input behavior {#formula-value-and-input-behavior}

The UI uses the active profile for editing and display. A German editor accepts `=SUMME(1,5;2)`, stores the portable canonical formula `=SUM(1.5,2)`, and displays the localized spelling again after the locale changes. The calculated value remains `3,5` while German is active and follows the new number format after a switch.

```ts
const sheet = instance.workbook.sheet(0)

// Formula-bar, inline-editor, and clipboard input take the active profile.
// The UI canonicalizes the full localized formula before writing it.
typeIntoSpreadsheet('=SUMME(1,5;2)')
console.log(sheet.getFormula('A1')) // '=SUM(1.5,2)'
console.log(sheet.getValue('A1')) // 3.5
```

`Sheet.setFormula()` is a programmatic boundary and takes canonical formula text. Convert localized text explicitly when it came from an external form or file:

```ts
const localized = '=SUMME(1,5;2)'
const canonical = instance.workbook.canonicalizeFormula(localized)

sheet.setFormula('A1', canonical)
console.log(canonical) // '=SUM(1.5,2)'
```

Use the matching read methods for other host surfaces:

```ts
const display = instance.workbook.localizeFormula('=SUM(1.5,2)')
const facts = instance.workbook.getLocaleFacts()
// the active profile's separators and scalar names
```

`localizeFormula()` and `canonicalizeFormula()` convert the full text under the active profile: function names, separators, decimal literals, booleans, and error names. `localizeFunctionName()` and `canonicalizeFunctionName()` convert a single function name.

## React, Vue, extensions, and host hooks

The adapters forward `locale`, `strings`, and `ui.features.localeSwitcher` to the same mount, and apply a changed `locale` prop with `update()`, reporting a refusal through `onError` / `error`. A host-owned control can also store the instance from `onReady` / `ready` and call `update({ locale })` itself:

::: code-group

```tsx [React]
import { useState } from 'react'
import type { SpreadsheetInstance, SpreadsheetUiOptions } from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-react'

const ui: SpreadsheetUiOptions = { profile: 'embedded' }

export function LanguageControl() {
  const [spreadsheet, setSpreadsheet] = useState<SpreadsheetInstance | null>(null)

  return (
    <>
      <Spreadsheet
        locale="en"
        ui={ui}
        onReady={setSpreadsheet}
        onLocaleChange={({ locale }) => savePreference(locale)}
      />

      <button disabled={!spreadsheet} onClick={() => switchTo(spreadsheet, 'ja')}>
        日本語
      </button>
    </>
  )
}

function switchTo(spreadsheet: SpreadsheetInstance | null, locale: string) {
  try {
    spreadsheet?.update({ locale })
  } catch {
    showLanguageError()
  }
}
```

```vue [Vue]
<script setup lang="ts">
import { shallowRef } from 'vue'
import type { SpreadsheetInstance, SpreadsheetUiOptions } from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-vue'

const ui: SpreadsheetUiOptions = { profile: 'embedded' }
const spreadsheet = shallowRef<SpreadsheetInstance | null>(null)

function switchTo(locale: string) {
  try {
    spreadsheet.value?.update({ locale })
  } catch {
    showLanguageError()
  }
}
</script>

<template>
  <Spreadsheet
    locale="en"
    :ui="ui"
    @ready="spreadsheet = $event"
    @locale-change="({ locale }) => savePreference(locale)"
  />
  <button :disabled="!spreadsheet" @click="switchTo('ja')">日本語</button>
</template>
```

:::

`useI18n()` (or the Vue composable) keeps host controls reactive. An extension can read the current `strings` through its context's `i18n` and update its labels when `i18n.on('change')` notifies it.

Use `update` events with `source: 'user'` for persistence, and keep the unsubscription returned by `instance.i18n.on()` or `instance.on()` for services outside a component. The [Hooks and composables](/cell/hooks) and [React and Vue adapters](/cell/frameworks) pages show the subscription boundaries.

