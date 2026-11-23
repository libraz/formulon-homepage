<script setup lang="ts">
/**
 * LocaleSwitchDemo — a live locale/profile round trip on one workbook.
 *
 * The grid's own selector and the host selector both switch the language through
 * `SpreadsheetInstance.update({ locale })`. The readout is subscribed to the
 * instance's `update` event, so it shows the profile and formula/value
 * effects of the switch without remounting or copying state into a second
 * workbook.
 */
import type { SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, nextTick, onBeforeUnmount, ref, watch } from 'vue'
import DemoFrame from './DemoFrame.vue'
import { getCellApi, setDemoLocale } from './engine'

const { lang, isDark } = useData()
const isJa = computed(() => lang.value === 'ja')

const LOCALES = ['en', 'ja', 'de', 'fr', 'zh', 'ko', 'th'] as const
type DemoLocale = (typeof LOCALES)[number]

const LOCALE_NAMES: Record<DemoLocale, string> = {
  en: 'English',
  ja: '日本語',
  de: 'Deutsch',
  fr: 'Français',
  zh: '中文',
  ko: '한국어',
  th: 'ไทย'
}

const LOCALE_TAGS: Record<DemoLocale, string> = {
  en: 'en-US',
  ja: 'ja-JP',
  de: 'de-DE',
  fr: 'fr-FR',
  zh: 'zh-CN',
  ko: 'ko-KR',
  th: 'th-TH'
}

const NUMERIC_ADDR = 'B2'
const DATE_ADDR = 'C2'
const BOOL_ADDR = 'D2'
const TOTAL_ADDR = 'E2'
const EDITABLE_ADDR = 'B3'
const CURRENCY_ADDR = 'E3'

/** `LocaleFacts.dateOrder` is the engine's `LocaleDateOrder` ordinal: Mdy, Ymd, Dmy. */
const DATE_ORDER_NAMES = ['mdy', 'ymd', 'dmy'] as const

/** This is the formula kept in the cell; it never changes when the UI locale does. */
const CANONICAL_FORMULA = '=SUM(B2,B3)+IF(D2,1,0)'

type DemoState = 'idle' | 'loading' | 'ready' | 'error'

interface LocaleReadout {
  locale: string
  profile: string
  decimalSeparator: string
  listSeparator: string
  dateOrder: string
  trueName: string
  falseName: string
  canonicalFormula: string
  localizedFormula: string
  numericValue: string
  dateValue: string
  boolValue: string
  editableValue: string
  currencyValue: string
}

const initialLocale = (): DemoLocale => (isJa.value ? 'ja' : 'en')

const emptyReadout = (): LocaleReadout => ({
  locale: initialLocale(),
  profile: '—',
  decimalSeparator: '—',
  listSeparator: '—',
  dateOrder: '—',
  trueName: '—',
  falseName: '—',
  canonicalFormula: CANONICAL_FORMULA,
  localizedFormula: CANONICAL_FORMULA,
  numericValue: '—',
  dateValue: '—',
  boolValue: '—',
  editableValue: '—',
  currencyValue: '—'
})

const state = ref<DemoState>('idle')
const failure = ref('')
const version = ref('')
const selectedLocale = ref<DemoLocale>(initialLocale())
const hostLocale = ref<DemoLocale>(initialLocale())
const hostSetResult = ref('—')
const readout = ref<LocaleReadout>(emptyReadout())
const host = ref<HTMLDivElement | null>(null)

let cellApi: Awaited<ReturnType<typeof getCellApi>> | null = null
let instance: SpreadsheetInstance | null = null
let stops: Array<() => void> = []
let token = 0

const copy = computed(() =>
  isJa.value
    ? {
        title: 'ロケールを実行時に切り替える',
        description:
          '同じワークブックを保持したまま、組み込みの 7 言語セレクターとホスト側の update({ locale }) を試せます。UI、計算プロファイル、式の表示、値の表記が同時に切り替わります。',
        hostSelect: 'ホスト側の言語',
        hostResult: 'update({ locale }) の結果',
        hostHint: 'ホスト側からも同じインスタンスを切り替えます。',
        currentLocale: 'instance.i18n.locale',
        profile: '計算プロファイル',
        facts: 'getLocaleFacts()',
        separators: '区切り',
        decimal: '小数',
        list: 'リスト',
        order: '日付順',
        booleans: '真偽値',
        values: '計算結果',
        numeric: '数値',
        date: 'ホスト側で整形した日付',
        bool: '真偽値',
        editable: '編集したセル B3',
        currency: 'エンジンの DOLLAR 結果',
        formula: '式の変換',
        stored: '保存される式 (canonical)',
        localized: '入力欄の表示式',
        gridHint:
          '数式バーは選択中の式を現在の言語で受け付けます。B3 は編集でき、言語を変えても同じワークブックとセルの値が残ります。',
        failed: 'このロケールへの切り替えに失敗しました。',
        noEngine: 'ワークブックを準備できません。'
      }
    : {
        title: 'Switch locales at runtime',
        description:
          'Keep one workbook while trying the built-in seven-language selector and a host-owned update({ locale }) control. The UI, calculation profile, formula display and values move together.',
        hostSelect: 'Host language',
        hostResult: 'update({ locale }) result',
        hostHint: 'The host control calls the same live instance.',
        currentLocale: 'instance.i18n.locale',
        profile: 'Calculation profile',
        facts: 'getLocaleFacts()',
        separators: 'Separators',
        decimal: 'decimal',
        list: 'list',
        order: 'date order',
        booleans: 'Boolean names',
        values: 'Calculated values',
        numeric: 'number',
        date: 'host-formatted date',
        bool: 'boolean',
        editable: 'Edited cell B3',
        currency: 'Engine DOLLAR result',
        formula: 'Formula conversion',
        stored: 'Stored formula (canonical)',
        localized: 'Localized input formula',
        gridHint:
          'The formula bar accepts the selected formula in the active language. B3 is editable, and the same workbook keeps its value across a switch.',
        failed: 'The locale switch was rejected.',
        noEngine: 'The workbook could not be prepared.'
      }
)

const localeFromValue = (value: string): DemoLocale | null =>
  (LOCALES as readonly string[]).includes(value) ? (value as DemoLocale) : null

const dateFromExcelSerial = (serial: number): Date =>
  new Date(Date.UTC(1899, 11, 30) + serial * 86_400_000)

const formatDate = (value: unknown, locale: DemoLocale): string => {
  if (typeof value !== 'number' || !Number.isFinite(value)) return '—'
  return new Intl.DateTimeFormat(LOCALE_TAGS[locale], {
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    timeZone: 'UTC'
  }).format(dateFromExcelSerial(value))
}

const seedWorkbook = (workbook: Workbook): void => {
  const ws = workbook.sheet(0)
  ws.setValues('A1', [['Sample', 'Number', 'Date', 'Boolean', 'Total']])
  ws.setValue('A2', 'Locale sample')
  ws.setValue(NUMERIC_ADDR, 1234.5)
  ws.setFormula(DATE_ADDR, '=DATE(2026,1,2)')
  ws.setFormula(BOOL_ADDR, '=TRUE()')
  ws.setFormula(TOTAL_ADDR, CANONICAL_FORMULA)
  ws.setValue('A3', 'Editable')
  ws.setValue(EDITABLE_ADDR, 12)
  ws.setFormula(CURRENCY_ADDR, '=DOLLAR(B2)')
  ws.setValues('A4', [['Profile', 'Mac 365']])
  // Keep the date and localized currency visible instead of clipping them. Widths are
  // stored in characters, so the pixel figures go through the sheet's width model.
  ;[110, 95, 120, 85, 120].forEach((px, column) => {
    ws.setColumnWidth(column, column, ws.convertColumnPtToChars((px * 3) / 4))
  })

  // Give the date cell a real date format so the mounted grid also reads as a date.
  ws.updateCellFormat(DATE_ADDR, { numberFormat: 'yyyy-mm-dd' })
  workbook.recalc()
}

const clearSubscriptions = (): void => {
  for (const stop of stops) stop()
  stops = []
}

const disposeCurrent = (): void => {
  clearSubscriptions()
  instance?.dispose()
  instance = null
}

const resetReadout = (): void => {
  selectedLocale.value = initialLocale()
  hostLocale.value = initialLocale()
  hostSetResult.value = '—'
  readout.value = emptyReadout()
}

const readCell = (a1: string): string => {
  if (!instance) return '—'
  return instance.workbook.sheet(0).getDisplayText(a1).text || '—'
}

const refreshReadout = (): void => {
  if (!instance || !cellApi) return
  try {
    const workbook = instance.workbook
    const sheet = workbook.sheet(0)
    const current = localeFromValue(instance.i18n.locale) ?? selectedLocale.value
    const facts = workbook.getLocaleFacts()
    const dateCell = sheet.getValue(DATE_ADDR)
    const dateNumber = typeof dateCell === 'number' ? dateCell : null
    const storedFormula = sheet.getFormula(TOTAL_ADDR) ?? ''
    selectedLocale.value = current
    hostLocale.value = current
    readout.value = {
      locale: instance.i18n.locale,
      profile: workbook.getProfileId() ?? '—',
      decimalSeparator: facts.decimalSeparator,
      listSeparator: facts.listSeparator,
      dateOrder: DATE_ORDER_NAMES[facts.dateOrder],
      trueName: facts.trueName,
      falseName: facts.falseName,
      canonicalFormula: storedFormula || '—',
      localizedFormula: storedFormula ? workbook.localizeFormula(storedFormula) : '—',
      numericValue: readCell(NUMERIC_ADDR),
      dateValue: formatDate(dateNumber, current),
      boolValue: readCell(BOOL_ADDR),
      editableValue: readCell(EDITABLE_ADDR),
      currencyValue: readCell(CURRENCY_ADDR)
    }
  } catch (error) {
    failure.value = String(error)
  }
}

watch(lang, (siteLocale) => {
  if (!instance) return
  const requested = siteLocale === 'ja' ? 'ja' : 'en'
  if (instance.i18n.locale === requested) return
  failure.value = setDemoLocale(instance, requested) ? '' : copy.value.failed
})

watch(isDark, (dark) => {
  if (!instance) return
  try {
    instance.update({ theme: dark ? 'ink' : 'paper' })
  } catch (error) {
    failure.value = String(error)
  }
})

const attachEvents = (mounted: SpreadsheetInstance): void => {
  clearSubscriptions()
  stops.push(
    mounted.on('update', (event) => {
      if (event.keys.includes('locale')) refreshReadout()
    })
  )
  stops.push(
    mounted.on('cell', () => {
      refreshReadout()
    })
  )
  stops.push(
    mounted.on('change', () => {
      refreshReadout()
    })
  )
  refreshReadout()
}

const mountInstance = async (mine: number, target: HTMLDivElement): Promise<void> => {
  if (!cellApi || mine !== token) return
  const mounted = await cellApi.mount(target, {
    locale: selectedLocale.value,
    seed: seedWorkbook,
    viewport: { mode: 'fixed', range: 'A1:E5', tabBoundary: 'stop' },
    theme: isDark.value ? 'ink' : 'paper',
    ui: {
      profile: 'embedded',
      platform: 'mac',
      features: {
        formulaBar: true,
        statusBar: true,
        localeSwitcher: true,
        clipboard: true,
        shortcuts: true,
        wheel: false
      }
    }
  })
  if (mine !== token) {
    mounted.dispose()
    return
  }
  instance = mounted
  version.value = mounted.workbook.engineVersion
  mounted.selection.set(TOTAL_ADDR)
  attachEvents(mounted)
}

const start = async (): Promise<void> => {
  const mine = ++token
  disposeCurrent()
  resetReadout()
  state.value = 'loading'
  failure.value = ''
  try {
    cellApi ??= await getCellApi()
    if (mine !== token) return
    state.value = 'ready'
    await nextTick()
    if (mine !== token) return
    if (!host.value) throw new Error(copy.value.noEngine)
    await mountInstance(mine, host.value)
  } catch (error) {
    if (mine === token) {
      disposeCurrent()
      failure.value = String(error)
      state.value = 'error'
    }
  }
}

const reset = (): void => {
  token += 1
  disposeCurrent()
  resetReadout()
  version.value = ''
  failure.value = ''
  state.value = 'idle'
}

const onHostLocaleChange = (event: Event): void => {
  const requested = localeFromValue((event.target as HTMLSelectElement).value)
  if (!requested || !instance) return
  const accepted = setDemoLocale(instance, requested)
  hostSetResult.value = String(accepted)
  if (accepted) {
    failure.value = ''
  } else {
    hostLocale.value = localeFromValue(instance.i18n.locale) ?? hostLocale.value
    failure.value = copy.value.failed
  }
}

onBeforeUnmount(() => {
  token += 1
  disposeCurrent()
})
</script>

<template>
  <DemoFrame
    :title="copy.title"
    :description="copy.description"
    :state="state"
    :error="failure"
    :version="version"
    :reserve="720"
    @run="start"
    @reset="reset"
  >
    <div class="locale-switch-demo__controls">
      <label class="demo-field locale-switch-demo__host-control">
        <span class="demo-label">{{ copy.hostSelect }}</span>
        <select
          class="demo-select"
          :value="hostLocale"
          :aria-label="copy.hostSelect"
          data-host-locale
          @change="onHostLocaleChange"
        >
          <option v-for="locale in LOCALES" :key="locale" :value="locale">
            {{ LOCALE_NAMES[locale] }} ({{ locale }})
          </option>
        </select>
      </label>
      <p class="demo-hint locale-switch-demo__host-hint">
        {{ copy.hostHint }} {{ copy.hostResult }}:
        <span class="is-formula" data-host-set-result>{{ hostSetResult }}</span>
      </p>
    </div>

    <p v-if="failure" class="demo-hint is-error" role="alert">{{ failure }}</p>

    <div
      ref="host"
      class="locale-switch-demo__host demo-sheet__host"
      data-locale-demo-host
    ></div>

    <p class="demo-hint" role="status">{{ copy.gridHint }}</p>

    <dl class="demo-result locale-switch-demo__readout">
      <div>
        <dt>{{ copy.currentLocale }}</dt>
        <dd class="is-formula" data-readout="locale">{{ readout.locale }}</dd>
      </div>
      <div>
        <dt>{{ copy.profile }}</dt>
        <dd class="is-formula" data-readout="profile">{{ readout.profile }}</dd>
      </div>
      <div class="is-wide">
        <dt>{{ copy.facts }}</dt>
        <dd data-readout="facts">
          {{ copy.decimal }} <code>{{ readout.decimalSeparator }}</code> ·
          {{ copy.list }} <code>{{ readout.listSeparator }}</code> ·
          {{ copy.order }} <code>{{ readout.dateOrder }}</code> ·
          {{ copy.booleans }} <code>{{ readout.trueName }}/{{ readout.falseName }}</code>
        </dd>
      </div>
      <div>
        <dt>{{ copy.values }}</dt>
        <dd data-readout="values">
          {{ copy.numeric }} <code>{{ readout.numericValue }}</code> ·
          {{ copy.date }} <code>{{ readout.dateValue }}</code> ·
          {{ copy.bool }} <code>{{ readout.boolValue }}</code> ·
          {{ copy.editable }} <code>{{ readout.editableValue }}</code> ·
          {{ copy.currency }} <code data-readout="currency">{{ readout.currencyValue }}</code>
        </dd>
      </div>
      <div class="is-wide">
        <dt>{{ copy.formula }}</dt>
        <dd data-readout="formula">
          <span>{{ copy.stored }}: </span><code>{{ readout.canonicalFormula }}</code><br />
          <span>{{ copy.localized }}: </span><code>{{ readout.localizedFormula }}</code>
        </dd>
      </div>
    </dl>
  </DemoFrame>
</template>
