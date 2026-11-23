<script setup lang="ts">
/**
 * SpillDemo — dynamic arrays, previewed and then committed.
 *
 * The top panel calls `Sheet.evaluateTypedFormulaArray()`, which returns the whole
 * `rows x cols` result without touching the workbook, so the spill *shape* is
 * visible before anything is written. The formula is then written into a real
 * cell of the embedded sheet and recalculated, and `getSpill()` reports the
 * region the engine engaged — including the `#SPILL!` case, where an occupied
 * cell inside the region blocks the whole array.
 *
 * Both halves run against the one workbook the grid is mounted on, so the
 * preview is provably non-mutating: the sheet next to it does not move.
 */
import type { Value } from '@libraz/formulon'
import type { SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import DemoSheet from './DemoSheet.vue'
import { cellAddress, type Engine, errorText, formatValue, getEngine, isErrorValue } from './engine'
import FormulaInput from './FormulaInput.vue'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

/** Seed list the array formulas read from, laid out from A1. */
const SEED = [
  ['Fruit', 'Qty'],
  ['pear', 4],
  ['apple', 9],
  ['pear', 2],
  ['fig', 7],
  ['apple', 5]
] as const

/** A 0-based cell position on sheet 0. */
interface Addr {
  row: number
  col: number
}

/** Where the committed formula is written (D2). */
const ANCHOR: Addr = { row: 1, col: 3 }
/** Rectangle blanked before each commit, so a shrinking result never leaves
 *  cells from the previous one standing. */
const CLEAR_ROWS = 8
const CLEAR_COLS = 8

const PRESETS = [
  '=SEQUENCE(3,4)',
  '=SORT(A2:B6,2,-1)',
  '=UNIQUE(A2:A6)',
  '=FILTER(A2:B6,B2:B6>4)',
  '=TRANSPOSE(A2:A6)'
]

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const formula = ref(PRESETS[0])

interface PreviewCell {
  text: string
  isError: boolean
}
const preview = ref<{ rows: number; cols: number; cells: PreviewCell[][]; status: string } | null>(
  null
)

const region = ref<{ rows: number; cols: number } | null>(null)
const committed = ref('')
const blockedCell = ref<Addr | null>(null)

let engine: Engine | null = null
let instance: SpreadsheetInstance | null = null
let unsubscribe: (() => void) | null = null

const copy = computed(() =>
  isJa.value
    ? {
        title: 'ダイナミック配列とスピル',
        description:
          '配列を返す数式を、まず evaluateTypedFormulaArray() でワークブックを書き換えずに形のまま取得し、次に下のシートの実際のセルへ書き込んで getSpill() でスピル範囲を確認します。',
        formulaLabel: '配列数式',
        inputHint:
          'A2:A6 は果物名、B2:B6 は数量です。SEQUENCE や FILTER の結果を D2 から展開します。',
        presets: 'サンプル',
        previewTitle: 'プレビュー (書き込みなし)',
        shape: '形状',
        commitTitle: `コミット — ${cellAddress(ANCHOR.row, ANCHOR.col)} に書き込んで再計算`,
        commit: 'セルに書き込む',
        block: 'スピル先を塞ぐ',
        unblock: '塞いだセルを空にする',
        blockedNote: 'スピル範囲内に値があるとき、アンカーは #SPILL! を返します。',
        regionLabel: 'スピル範囲',
        none: 'スピルしていません',
        blockHint: '1×1 の結果はスピルしないため、塞ぐセルがありません。'
      }
    : {
        title: 'Dynamic arrays and spilling',
        description:
          'An array formula is first read back with evaluateTypedFormulaArray(), which returns the whole shape without mutating the workbook, then written into a real cell of the sheet below so getSpill() can report the region the engine engaged.',
        formulaLabel: 'Array formula',
        inputHint:
          'A2:A6 contains fruit names and B2:B6 quantities. Results from SEQUENCE or FILTER spill from D2.',
        presets: 'Presets',
        previewTitle: 'Preview (nothing is written)',
        shape: 'Shape',
        commitTitle: `Committed — written to ${cellAddress(ANCHOR.row, ANCHOR.col)} and recalculated`,
        commit: 'Write to the cell',
        block: 'Block the spill range',
        unblock: 'Clear the blocking cell',
        blockedNote: 'With a value sitting inside the spill range, the anchor returns #SPILL!.',
        regionLabel: 'Spill region',
        none: 'No spill region engaged',
        blockHint: 'A 1x1 result does not spill, so there is nothing to block.'
      }
)

const seed = (wb: Workbook) => {
  wb.sheet(0).setValues(
    'A1',
    SEED.map((row) => [...row])
  )
  wb.recalc()
}

const toPreviewCell = (value: Value): PreviewCell => ({
  text: formatValue(engine as Engine, value) || '',
  isError: isErrorValue(engine as Engine, value)
})

const runPreview = () => {
  if (!engine || !instance) return
  try {
    const rows = instance.workbook
      .sheet(0)
      .evaluateTypedFormulaArray(cellAddress(ANCHOR.row, ANCHOR.col), formula.value.trim())
    preview.value = {
      rows: rows.length,
      cols: rows[0]?.length ?? 0,
      cells: rows.map((row) => row.map(toPreviewCell)),
      status: ''
    }
  } catch (error) {
    // A formula that does not parse throws; the preview shows the message and no shape.
    preview.value = { rows: 0, cols: 0, cells: [], status: errorText(engine, error) }
  }
}

/** The region the engine engaged at the anchor, or `null` when the anchor spilled nothing.
 *  A blocked anchor (`#SPILL!`) reports the rectangle it attempted; that is not an engaged region. */
const readRegion = (): { rows: number; cols: number } | null => {
  const spill = instance?.workbook.sheet(0).getSpill(ANCHOR.row, ANCHOR.col)
  if (!spill || spill.blocked) return null
  const { firstRow, firstCol, lastRow, lastCol } = spill.range
  return { rows: lastRow - firstRow + 1, cols: lastCol - firstCol + 1 }
}

/** Selects the engaged region so the grid shows its extent, or just the
 *  anchor when nothing spilled. */
const highlightRegion = (info: { rows: number; cols: number } | null) => {
  if (!instance) return
  const anchor = cellAddress(ANCHOR.row, ANCHOR.col)
  if (!info || (info.rows === 1 && info.cols === 1)) {
    instance.selection.set(anchor)
    return
  }
  instance.selection.set(
    `${anchor}:${cellAddress(ANCHOR.row + info.rows - 1, ANCHOR.col + info.cols - 1)}`
  )
}

/** Blanks the write area, then writes formula + optional blocker. */
const commit = () => {
  if (!instance) return
  const wb = instance.workbook
  const ws = wb.sheet(0)
  for (let row = 0; row < CLEAR_ROWS; row += 1) {
    for (let col = 0; col < CLEAR_COLS; col += 1) {
      ws.setBlank(cellAddress(ANCHOR.row + row, ANCHOR.col + col))
    }
  }
  ws.setFormula(cellAddress(ANCHOR.row, ANCHOR.col), formula.value.trim())
  const blocker = blockedCell.value
  if (blocker) ws.setValue(cellAddress(blocker.row, blocker.col), 'x')
  wb.recalc()
  committed.value = formula.value.trim()

  region.value = readRegion()
  highlightRegion(region.value)
}

/** The far corner of the engaged region: occupying it is enough to trip
 *  `#SPILL!`, and it is never the anchor itself. */
const blockTarget = computed<Addr | null>(() => {
  const info = region.value
  if (!info || (info.rows === 1 && info.cols === 1)) return null
  return {
    row: ANCHOR.row + info.rows - 1,
    col: ANCHOR.col + info.cols - 1
  }
})

const toggleBlock = () => {
  blockedCell.value = blockedCell.value ? null : blockTarget.value
  commit()
}

const apply = () => {
  blockedCell.value = null
  runPreview()
  commit()
}

const usePreset = (preset: string) => {
  formula.value = preset
  apply()
}

/** Re-reads what an edit changed. Editing the source list (A2:B6) changes what
 *  the array returns, so both the preview and the engaged region move with it —
 *  but the formula is not re-committed, or every keystroke would fight the
 *  reader for the selection. */
const refreshAfterEdit = () => {
  if (!instance) return
  runPreview()
  region.value = readRegion()
}

const onSheetReady = (mounted: SpreadsheetInstance) => {
  unsubscribe?.()
  instance = mounted
  unsubscribe = mounted.on('cell', refreshAfterEdit)
  apply()
}

const start = async () => {
  state.value = 'loading'
  failure.value = ''
  try {
    engine = await getEngine()
    version.value = engine.formulon.getVersion()
    state.value = 'ready'
  } catch (error) {
    failure.value = String(error)
    state.value = 'error'
  }
}

const reset = () => {
  unsubscribe?.()
  unsubscribe = null
  instance = null
  engine = null
  preview.value = null
  region.value = null
  blockedCell.value = null
  committed.value = ''
  formula.value = PRESETS[0]
  state.value = 'idle'
}

onBeforeUnmount(() => {
  unsubscribe?.()
  unsubscribe = null
  instance = null
})
</script>

<template>
  <DemoFrame
    :title="copy.title"
    :description="copy.description"
    :state="state"
    :error="failure"
    :version="version"
    :reserve="810"
    @run="start"
    @reset="reset"
  >
    <FormulaInput
      v-model="formula"
      :label="copy.formulaLabel"
      :action-label="copy.commit"
      :placeholder="'=FILTER(A2:B6, B2:B6>4)'"
      :context-hint="copy.inputHint"
      @submit="apply"
    />

    <div class="demo-row">
      <span class="demo-label">{{ copy.presets }}</span>
      <button
        v-for="preset in PRESETS"
        :key="preset"
        type="button"
        class="demo-chip"
        :class="{ 'is-active': preset === formula }"
        @click="usePreset(preset)"
      >
        {{ preset }}
      </button>
    </div>

    <div v-if="preview" class="demo-subpanel">
      <span class="demo-label">
        {{ copy.previewTitle }} · {{ copy.shape }} {{ preview.rows }} × {{ preview.cols }}
      </span>
      <table class="demo-grid demo-grid--array">
        <tbody>
          <tr v-for="(row, r) in preview.cells" :key="r">
            <td v-for="(cell, c) in row" :key="c" :class="{ 'is-error': cell.isError }">
              {{ cell.text }}
            </td>
          </tr>
        </tbody>
      </table>
      <p v-if="preview.status" class="demo-hint is-error">{{ preview.status }}</p>
    </div>

    <div class="demo-subpanel">
      <span class="demo-label">{{ copy.commitTitle }}</span>
      <DemoSheet :seed="seed" :height="300" @ready="onSheetReady" />

      <div class="demo-row">
        <span class="demo-status">
          {{ copy.regionLabel }}:
          <strong v-if="region">
            {{ cellAddress(ANCHOR.row, ANCHOR.col) }} · {{ region.rows }} × {{ region.cols }}
          </strong>
          <strong v-else>{{ copy.none }}</strong>
        </span>
        <button
          type="button"
          class="demo-button demo-button--ghost"
          :disabled="!blockedCell && !blockTarget"
          @click="toggleBlock"
        >
          {{ blockedCell ? copy.unblock : copy.block }}
        </button>
      </div>
      <p v-if="blockedCell" class="demo-hint">
        {{ copy.blockedNote }} ({{ cellAddress(blockedCell.row, blockedCell.col) }} = "x")
      </p>
      <p v-else-if="!blockTarget && committed" class="demo-hint">{{ copy.blockHint }}</p>
    </div>
  </DemoFrame>
</template>
