<script setup lang="ts">
/**
 * DemoSheet — a live formulon-cell grid embedded inside a doc demo.
 *
 * Wraps the parts of a mount that every embedded sheet repeats: the dynamic
 * import (`@libraz/formulon-cell` touches `document` at module scope, so it
 * must never be evaluated during the SSR pass), disposal of the previous
 * instance when the source workbook changes, and keeping the grid in step
 * with the site's dark mode and language.
 *
 * The mount uses an embedded grid with a formula bar and no ribbon.
 * The wheel handler consumes the event, so
 * leaving it enabled would trap the reader's scroll over every embedded sheet.
 * The sheets here are sized to their content, so nothing is lost.
 */
import type { SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import type { RibbonTab } from '@libraz/formulon-cell/toolbar'
import { useData } from 'vitepress'
import { computed, nextTick, onBeforeUnmount, ref, watch } from 'vue'
import { getCellApi, setDemoLocale } from './engine'

const props = withDefaults(
  defineProps<{
    /** Workbook to render, as the bytes of a saved .xlsx / .xlsb. */
    bytes?: Uint8Array | null
    /** Seeds a fresh workbook instead; ignored when `bytes` is set. */
    seed?: (wb: Workbook) => void | Promise<void>
    /** Grid height in pixels, capped against the viewport by the stylesheet. */
    height?: number
    /** Uses a viewer policy, so the reader can select but not type. */
    readOnly?: boolean
    /** Replaces the default hint when the demo has something specific to say
     *  about what the reader should do with this sheet. */
    hint?: string
    /** Mounts the full UI with the ribbon open on this tab, so the reader
     *  runs the feature through the ribbon and context menu as in Excel. */
    ribbonTab?: RibbonTab
    /** Renders only the grid; the host component shows the credit and hints itself. */
    bare?: boolean
  }>(),
  {
    bytes: null,
    seed: undefined,
    height: 300,
    readOnly: false,
    hint: undefined,
    ribbonTab: undefined,
    bare: false
  }
)

const emit = defineEmits<{ ready: [SpreadsheetInstance] }>()

const { lang, isDark } = useData()
const isJa = computed(() => lang.value === 'ja')

const host = ref<HTMLDivElement | null>(null)
const failure = ref('')
const busy = ref(true)
const engineVersion = ref('')
// Rows of a ja book are taller (Excel-ja default font), so heights sized against an en book
// are stretched by the ratio of the book's default row height to the en one.
const EN_ROW_PT = 102 / 7
const rowScale = ref(1)

let instance: SpreadsheetInstance | null = null
let workbook: Workbook | null = null
// Mounting is async, so a second source arriving mid-flight must be able to
// abandon the first: only the newest token is allowed to publish its mount.
let token = 0

const copy = computed(() =>
  isJa.value
    ? {
        failed: 'シートを表示できませんでした。',
        engine: 'グリッドのエンジン',
        hint: 'セルを選ぶと数式バーに式が出ます。値を書き換えると、その場で参照先が再計算されます。',
        hintReadOnly: 'セルを選ぶと、数式バーにそのセルが持つ式が表示されます。'
      }
    : {
        failed: 'The sheet could not be displayed.',
        engine: 'Grid engine',
        hint: 'Select a cell to see its formula, or edit a value and watch what depends on it recalculate.',
        hintReadOnly: 'Select a cell to see the formula behind it in the formula bar.'
      }
)

const teardown = () => {
  instance?.dispose()
  instance = null
  workbook?.dispose()
  workbook = null
}

const mount = async () => {
  const mine = ++token
  teardown()
  failure.value = ''
  engineVersion.value = ''
  if (!props.bytes && !props.seed) return

  busy.value = true
  let wb: Workbook | null = null
  try {
    const cell = await getCellApi()
    // A seeded book is created under the locale it mounts with, so text the engine writes
    // while seeding (pivot captions, for one) is already in the page language.
    wb = props.bytes
      ? await cell.Workbook.load(props.bytes)
      : await cell.Workbook.createDefault({ locale: isJa.value ? 'ja' : 'en' })
    if (mine !== token) {
      wb.dispose()
      return
    }
    if (!props.bytes) await props.seed?.(wb)
    rowScale.value = Math.max(
      1,
      wb.sheet(0).getFormatDefaults().effectiveDefaultRowHeightPt / EN_ROW_PT
    )
    await nextTick()

    const el = host.value
    if (!el) {
      wb.dispose()
      return
    }
    // The ribbon is mounted by `toolbar`, not by the `ui` profile.
    const toolbar = props.ribbonTab
      ? (await import('@libraz/formulon-cell/toolbar')).ribbon({ activeTab: props.ribbonTab })
      : undefined
    const mounted = await cell.mount(el, {
      workbook: wb,
      ui: props.ribbonTab
        ? { features: { wheel: false, slicer: true } }
        : {
            profile: 'embedded',
            // charts, illustrations and hoverComment draw the workbook's charts,
            // shapes, pictures and notes, which the embedded profile leaves off.
            features: {
              formulaBar: true,
              clipboard: true,
              shortcuts: true,
              wheel: false,
              charts: true,
              illustrations: true,
              hoverComment: true
            }
          },
      toolbar,
      policy: props.readOnly ? cell.viewerPolicy() : undefined,
      contextMenu: props.readOnly ? { mode: 'disabled' } : undefined,
      locale: isJa.value ? 'ja' : 'en',
      theme: isDark.value ? 'ink' : 'paper'
    })
    if (mine !== token) {
      mounted.dispose()
      wb.dispose()
      return
    }
    workbook = wb
    instance = mounted
    busy.value = false
    emit('ready', mounted)
    engineVersion.value = wb.engineVersion
  } catch (error) {
    wb?.dispose()
    if (mine !== token) return
    failure.value = String(error)
    busy.value = false
  }
}

watch(() => [props.bytes, props.seed, props.ribbonTab], mount, { immediate: true, flush: 'post' })

watch(
  () => props.readOnly,
  async (readOnly) => {
    const cell = await getCellApi()
    if (!instance || readOnly !== props.readOnly) return
    // null resets a key to its default, which lifts the viewer restrictions.
    instance.update({
      policy: readOnly ? cell.viewerPolicy() : null,
      contextMenu: readOnly ? { mode: 'disabled' } : null
    })
  }
)

watch(isDark, (dark) => {
  instance?.update({ theme: dark ? 'ink' : 'paper' })
})

watch(isJa, (ja) => {
  if (instance) setDemoLocale(instance, ja ? 'ja' : 'en')
})

onBeforeUnmount(() => {
  token += 1
  teardown()
})
</script>

<template>
  <div class="demo-sheet">
    <p v-if="!bare" class="demo-hint">
      {{ isJa ? 'このシートの UI は' : 'Spreadsheet UI powered by' }}
      <a :href="isJa ? '/ja/cell/' : '/cell/'">formulon-cell</a>
      {{ isJa ? 'を使用しています。' : '' }}
    </p>
    <p v-if="engineVersion && !bare" class="demo-hint">{{ copy.engine }} · {{ engineVersion }}</p>
    <div
      ref="host"
      class="demo-sheet__host"
      :data-busy="busy"
      :style="{ '--demo-sheet-height': `${Math.round(height * rowScale)}px` }"
    ></div>
    <p v-if="failure" class="demo-hint is-error">{{ copy.failed }} {{ failure }}</p>
    <p v-else-if="!bare" class="demo-hint">{{ hint || (readOnly ? copy.hintReadOnly : copy.hint) }}</p>
  </div>
</template>
