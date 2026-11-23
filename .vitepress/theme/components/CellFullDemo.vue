<script setup lang="ts">
import type {
  FunctionArgumentHelpProvider,
  SpreadsheetInstance,
  SpreadsheetPlatform,
  Workbook
} from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, nextTick, onBeforeUnmount, ref, watch } from 'vue'

const { lang, isDark } = useData()
const isJa = computed(() => lang.value === 'ja')
const open = ref(false)
const instance = ref<SpreadsheetInstance | null>(null)
const dialogHost = ref<HTMLDialogElement | null>(null)
const windowHost = ref<HTMLDivElement | null>(null)
const failure = ref('')
const busy = ref(false)
const fullscreen = ref(false)
const platform = ref<SpreadsheetPlatform>('default')
let token = 0
let returnFocus: HTMLElement | null = null
const sheetHost = ref<HTMLDivElement | null>(null)

let spreadsheet: SpreadsheetInstance | null = null
let cellApi: Awaited<typeof import('@libraz/formulon-cell')> | null = null

const regions = [
  ['Tokyo', 12800, 7400],
  ['Osaka', 9420, 5810],
  ['Nagoya', 7860, 4920],
  ['Yokohama', 8730, 5260],
  ['Fukuoka', 5640, 3380],
  ['Sapporo', 4220, 2710],
  ['Sendai', 3580, 2440],
  ['Hiroshima', 4910, 3070]
] as const

// A1 row numbers: the header is row 1, the regions follow.
const lastDataRow = regions.length + 1
const totalRow = lastDataRow + 1
const avgRow = totalRow + 1
const marginRow = avgRow + 1
const statusRow = marginRow + 1

const seedSheet = (wb: Workbook) => {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Revenue', 'Cost', 'Margin']])
  regions.forEach(([name, revenue, cost], i) => {
    const row = i + 2
    ws.setValues(`A${row}`, [[name, revenue, cost]])
    ws.setFormula(`D${row}`, `=B${row}-C${row}`)
  })

  ws.setValue(`A${totalRow}`, 'Total')
  ws.setValue(`A${avgRow}`, 'Average')
  for (const col of ['B', 'C', 'D']) {
    ws.setFormula(`${col}${totalRow}`, `=SUM(${col}2:${col}${lastDataRow})`)
    ws.setFormula(`${col}${avgRow}`, `=AVERAGE(${col}2:${col}${lastDataRow})`)
  }

  ws.setValue(`A${marginRow}`, 'Margin %')
  // A cell number format follows the language switch; a TEXT() format string would not.
  ws.setFormula(`B${marginRow}`, `=D${totalRow}/B${totalRow}`)
  ws.updateCellFormat(`B${marginRow}`, { numberFormat: '0.0%' })

  ws.setValue(`A${statusRow}`, 'Status')
  ws.setFormula(`B${statusRow}`, `=IF(D${totalRow}>30000,"On plan","Off plan")`)

  wb.recalc()
}

// `ui` is replaced as a whole on update, so the opt-in selector is restated on every call.
const demoUi = (nextPlatform: SpreadsheetPlatform) => ({
  platform: nextPlatform,
  features: { localeSwitcher: true }
})

const copy = computed(() =>
  isJa.value
    ? {
        title: 'formulon-cell フルデモ',
        body: 'formulon-cell を埋め込んだ表計算デモです。リボン、セル編集、数式入力、UI プラットフォームと表示言語の切り替えを試せます。',
        open: 'フルデモを開く',
        close: 'フルデモを閉じる',
        label: 'formulon-cell',
        expand: '全画面表示',
        shrink: '全画面を終了',
        platform: 'UI プラットフォーム',
        platformDefault: '既定',
        platformMac: 'Mac',
        platformAuto: '自動'
      }
    : {
        title: 'formulon-cell full demo',
        body: 'A spreadsheet demo embedded with formulon-cell. Try the ribbon, cell editing, formula entry, and the UI platform and language switches.',
        open: 'Open full demo',
        close: 'Close full demo',
        label: 'formulon-cell',
        expand: 'Enter fullscreen',
        shrink: 'Exit fullscreen',
        platform: 'UI platform',
        platformDefault: 'Default',
        platformMac: 'Mac',
        platformAuto: 'Auto'
      }
)

const functionArgumentHelp: FunctionArgumentHelpProvider = (
  functionName,
  argumentIndex,
  locale
) => {
  if (argumentIndex !== 0) return null
  const isJapanese = locale.toLowerCase().startsWith('ja')
  const helpUrl = isJapanese
    ? 'https://formulon.libraz.net/ja/workbook/formula-engine'
    : 'https://formulon.libraz.net/workbook/formula-engine'
  switch (functionName.toUpperCase()) {
    case 'SUM':
      return isJapanese
        ? { label: '数値', description: '合計する値または範囲。', url: helpUrl }
        : { label: 'numbers', description: 'The values or range to add.', url: helpUrl }
    case 'AVERAGE':
      return isJapanese
        ? { label: '数値1', description: '平均する最初の値または範囲。', url: helpUrl }
        : { label: 'number1', description: 'The first value or range to average.', url: helpUrl }
    default:
      return null
  }
}

const openDemo = async () => {
  if (open.value) return
  returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
  open.value = true
  await nextTick()
  if (!open.value) return
  dialogHost.value?.showModal()
  document.documentElement.classList.add('cell-demo-overlay-open')
  document.addEventListener('fullscreenchange', syncFullscreen)
  void mountDemo()
}

const toggleFullscreen = async () => {
  const surface = windowHost.value
  if (!surface) return
  try {
    if (document.fullscreenElement) await document.exitFullscreen()
    else await surface.requestFullscreen()
    fullscreen.value = document.fullscreenElement === surface
  } catch (error) {
    failure.value = String(error)
  }
}

const syncFullscreen = () => {
  fullscreen.value = Boolean(windowHost.value && document.fullscreenElement === windowHost.value)
}

// The native <dialog> treats Escape as cancel; let an open find panel or Mac
// Formula Builder take it first so Escape closes that rather than the demo.
const onDialogEscape = (event: KeyboardEvent) => {
  if (event.key !== 'Escape' || !spreadsheet) return
  const find = dialogHost.value?.querySelector<HTMLElement>('.fc-find')
  if (find?.getClientRects().length) {
    event.preventDefault()
    spreadsheet.dialogs.close('findReplace')
    return
  }
  if (dialogHost.value?.querySelector('.fc-mac-formula-palette:not([hidden])')) {
    event.preventDefault()
    spreadsheet.dialogs.close('functionArguments')
  }
}

const closeDemo = () => {
  if (!open.value) return
  token += 1
  if (document.fullscreenElement && document.fullscreenElement === windowHost.value) {
    void document.exitFullscreen().catch(() => {})
  }
  document.removeEventListener('fullscreenchange', syncFullscreen)
  fullscreen.value = false
  dialogHost.value?.close()
  open.value = false
  spreadsheet?.dispose()
  spreadsheet = null
  instance.value = null
  document.documentElement.classList.remove('cell-demo-overlay-open')
  returnFocus?.focus()
}

const mountDemo = async () => {
  const mine = ++token
  busy.value = true
  failure.value = ''
  try {
    await nextTick()
    const sheetEl = sheetHost.value
    const root = dialogHost.value
    if (!open.value || !sheetEl || !root || mine !== token) return
    cellApi ??= await import('@libraz/formulon-cell')
    if (!open.value || mine !== token) return
    spreadsheet?.dispose()
    spreadsheet = null
    instance.value = null
    const requestedPlatform = platform.value
    const requestedTheme = isDark.value ? 'ink' : 'paper'
    const requestedLocale = isJa.value ? 'ja' : 'en'
    // The ribbon is mounted by `toolbar`, not by the `ui` profile.
    const { ribbon } = await import('@libraz/formulon-cell/toolbar')
    const mounted = await cellApi.mount(sheetEl, {
      ui: demoUi(requestedPlatform),
      toolbar: ribbon(),
      theme: requestedTheme,
      locale: requestedLocale,
      host: { functionArgumentHelp },
      overlays: {
        root: () => {
          const surface = windowHost.value
          return surface && document.fullscreenElement === surface ? surface : root
        }
      },
      seed: seedSheet
    })
    if (!open.value || mine !== token) {
      mounted.dispose()
      return
    }
    spreadsheet = mounted
    instance.value = mounted
    if (platform.value !== requestedPlatform) mounted.update({ ui: demoUi(platform.value) })
    const currentTheme = isDark.value ? 'ink' : 'paper'
    if (currentTheme !== requestedTheme) mounted.update({ theme: currentTheme })
    const currentLocale = isJa.value ? 'ja' : 'en'
    if (currentLocale !== requestedLocale) setLocale(mounted, currentLocale)
  } catch (error) {
    if (mine === token) failure.value = String(error)
  } finally {
    if (mine === token) busy.value = false
  }
}

// update({ locale }) throws and keeps the current language while an edit or dialog
// blocks the switch; the site language then applies on the next mount.
const setLocale = (sheet: SpreadsheetInstance, locale: 'ja' | 'en') => {
  try {
    sheet.update({ locale })
  } catch {}
}

watch(isDark, (dark) => {
  spreadsheet?.update({ theme: dark ? 'ink' : 'paper' })
})

watch(platform, (nextPlatform) => {
  spreadsheet?.update({ ui: demoUi(nextPlatform) })
})

watch(isJa, (ja) => {
  if (spreadsheet) setLocale(spreadsheet, ja ? 'ja' : 'en')
})

onBeforeUnmount(() => {
  document.removeEventListener('fullscreenchange', syncFullscreen)
  if (document.fullscreenElement && document.fullscreenElement === windowHost.value) {
    void document.exitFullscreen().catch(() => {})
  }
  token += 1
  spreadsheet?.dispose()
  document.documentElement.classList.remove('cell-demo-overlay-open')
})
</script>

<template>
  <section class="cell-full-demo" aria-labelledby="cell-full-demo-title">
    <div class="cell-full-demo__intro">
      <div>
        <span class="cell-full-demo__tag">{{ copy.label }}</span>
        <h2 id="cell-full-demo-title">{{ copy.title }}</h2>
        <p>{{ copy.body }}</p>
      </div>
      <button type="button" @click="openDemo">{{ copy.open }}</button>
    </div>

    <Teleport to="body">
      <dialog
        v-if="open"
        ref="dialogHost"
        class="cell-full-demo__overlay"
        :aria-label="copy.title"
        @click.self="closeDemo"
        @keydown.capture="onDialogEscape"
        @cancel.prevent="closeDemo"
        @close="closeDemo"
      >
        <div ref="windowHost" class="cell-full-demo__window">
          <header class="cell-full-demo__bar">
            <strong><a :href="isJa ? '/ja/cell/' : '/cell/'">{{ copy.label }}</a></strong>
            <div class="cell-full-demo__window-actions">
              <label class="cell-full-demo__platform">
                <span class="cell-full-demo__platform-label">{{ copy.platform }}</span>
                <select v-model="platform" :aria-label="copy.platform">
                  <option value="default">{{ copy.platformDefault }}</option>
                  <option value="mac">{{ copy.platformMac }}</option>
                  <option value="auto">{{ copy.platformAuto }}</option>
                </select>
              </label>
              <button type="button" @click="toggleFullscreen">{{ fullscreen ? copy.shrink : copy.expand }}</button>
            <button type="button" class="cell-full-demo__close" autofocus :aria-label="copy.close" @click="closeDemo">
              <span aria-hidden="true">×</span>
            </button>
            </div>
          </header>
          <ClientOnly>
            <div class="cell-full-demo__content">
              <p v-if="busy" role="status" class="cell-full-demo__notice">{{ isJa ? 'シートを読み込み中…' : 'Loading workbook…' }}</p>
              <p v-if="failure" role="alert" class="cell-full-demo__notice">{{ failure }}</p>
              <div ref="sheetHost" class="cell-full-demo__sheet"></div>
            </div>
          </ClientOnly>
        </div>
      </dialog>
    </Teleport>
  </section>
</template>
