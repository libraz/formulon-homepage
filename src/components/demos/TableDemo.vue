<script setup lang="ts">
/**
 * TableDemo — a live worksheet table driven the way Excel's Table Design tab
 * drives one: header-row and total-row checkboxes, and Insert Table Row Above
 * on the selected cell.
 *
 * The grid is a formulon-cell sheet, so the table is painted in its table style
 * and every call goes through the workbook facade, which repaints the grid. The
 * facade `Table` has no `insertRows`; the row is inserted with `Sheet.insertCells`
 * shifting the table's columns down, which is what the engine documents for the
 * table row insert. Readouts are read back from the engine after each call. The
 * structured references are evaluated with `evaluateFormula()` instead of being
 * stored, so they follow the table without pinning the totals row (a stored
 * formula that reads `[#Totals]` makes the engine refuse to turn that row off).
 */
import type { SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import DemoSheet from './DemoSheet.vue'
import { cellAddress, type Engine, errorText, formatValue, getEngine } from './engine'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

const TABLE_NAME = 'Sales'
const TABLE_RANGE = 'A1:B4'
/** The structured references re-evaluated after every call. */
const TOTALS_FORMULA = `=${TABLE_NAME}[[#Totals],[Sales]]`
const SUM_FORMULA = `=SUM(${TABLE_NAME}[Sales])`
/** Cell the ad-hoc formulas are anchored at (outside the table). */
const PROBE_ANCHOR = 'D1'

const SEED: Array<[string, number]> = [
  ['East', 120],
  ['West', 90],
  ['North', 75]
]

interface Snapshot {
  range: string
  headerRow: boolean
  totalsRow: boolean
  totals: string
  sum: string
  /** Whether the selected cell is in a data row, so a row can go above it. */
  canInsert: boolean
}

interface TableRect {
  firstRow: number
  firstCol: number
  lastRow: number
  lastCol: number
}

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const snapshot = ref<Snapshot | null>(null)
const lastCall = ref('')
const callError = ref('')
/** Bumped to remount the sheet with a fresh table: an inserted row has no undo on the facade. */
const generation = ref(0)

let engine: Engine | null = null
let instance: SpreadsheetInstance | null = null
let unsubscribe: (() => void) | null = null

const copy = computed(() =>
  isJa.value
    ? {
        title: 'テーブルの行と集計',
        description: `A1:B4 のテーブル ${TABLE_NAME} を、Excel の「テーブル デザイン」と同じ操作で変えます。ヘッダー行と集計行を切り替え、データ行を選んで上にテーブルの行を挿入できます。範囲と ${TABLE_NAME}[[#Totals],[Sales]] の値は、操作のたびにエンジンから読み直しています。`,
        header: 'ヘッダー行',
        totals: '集計行',
        insert: 'テーブルの行を上に挿入',
        insertHint: 'テーブルのデータ行のセルを選ぶと挿入できます。',
        range: 'テーブルの範囲',
        call: '直前の呼び出し',
        none: 'まだありません',
        refused: 'エンジンが操作を拒否しました:',
        sheetHint:
          'データ行のセルを選んで「テーブルの行を上に挿入」を押します。値を書き換えると、合計がその場で変わります。',
        note: `集計行を出すと、テーブルの範囲が 1 行広がり、${TABLE_NAME}[[#Totals],[Sales]] に値が入ります。集計行がない間は #REF! です。`
      }
    : {
        title: 'Table rows and totals',
        description: `Change the table ${TABLE_NAME} in A1:B4 the way Excel's Table Design tab does: turn the header row and the total row on or off, and insert a table row above the selected data row. The range and the value of ${TABLE_NAME}[[#Totals],[Sales]] are read back from the engine after each call.`,
        header: 'Header row',
        totals: 'Total row',
        insert: 'Insert table row above',
        insertHint: 'Select a cell in a data row of the table to insert above it.',
        range: 'Table range',
        call: 'Last call',
        none: 'none yet',
        refused: 'The engine refused the call:',
        sheetHint:
          'Select a cell in a data row and press Insert table row above. Edit a value and the sum follows.',
        note: `Turning the total row on grows the table range by one row and gives ${TABLE_NAME}[[#Totals],[Sales]] a value. While the row is off, the reference is #REF!.`
      }
)

const a1Range = (rect: TableRect) =>
  `${cellAddress(rect.firstRow, rect.firstCol)}:${cellAddress(rect.lastRow, rect.lastCol)}`

const seed = (wb: Workbook) => {
  const ws = wb.sheet(0)
  ws.setValue('A1', 'Region')
  ws.setValue('B1', 'Sales')
  SEED.forEach(([region, sales], index) => {
    ws.setValue(cellAddress(index + 1, 0), region)
    ws.setValue(cellAddress(index + 1, 1), sales)
  })
  // Wide enough for the header text next to its filter button.
  ws.setColumnWidth('A:B', 14)
  ws.addTable({ range: TABLE_RANGE, name: TABLE_NAME })
  wb.recalc()
}

/** Evaluates a formula without storing it; a failure reads as its error text. */
const probe = (current: Engine, wb: Workbook, formula: string) => {
  try {
    return formatValue(current, wb.sheet(0).evaluateFormula(PROBE_ANCHOR, formula))
  } catch (error) {
    return errorText(current, error)
  }
}

const tableOf = (wb: Workbook) => wb.table(TABLE_NAME)

const read = (current: Engine, mounted: SpreadsheetInstance): Snapshot => {
  const wb = mounted.workbook
  const props = tableOf(wb).getProperties()
  const rect = props.range.rect
  const dataFirst = rect.firstRow + (props.headerRow ? 1 : 0)
  const dataLast = rect.lastRow - (props.totalsRow ? 1 : 0)
  const { active } = mounted.selection.get()
  return {
    range: a1Range(rect),
    headerRow: props.headerRow,
    totalsRow: props.totalsRow,
    totals: probe(current, wb, TOTALS_FORMULA),
    sum: probe(current, wb, SUM_FORMULA),
    canInsert:
      active.row >= dataFirst &&
      active.row <= dataLast &&
      active.col >= rect.firstCol &&
      active.col <= rect.lastCol
  }
}

const refresh = () => {
  if (!engine || !instance) return
  instance.workbook.recalc()
  snapshot.value = read(engine, instance)
}

/** Runs one engine call, records it, and reads the sheet back whether or not it threw. */
const run = (label: string, call: (wb: Workbook) => void) => {
  if (!engine || !instance) return
  lastCall.value = label
  callError.value = ''
  try {
    call(instance.workbook)
  } catch (error) {
    callError.value = errorText(engine, error)
  }
  refresh()
}

const toggle = (key: 'headerRow' | 'totalsRow', event: Event) => {
  const input = event.target as HTMLInputElement
  const next = input.checked
  run(`update({ ${key}: ${next} })`, (wb) => {
    tableOf(wb).update({ [key]: next })
  })
  // A refused update leaves the state as it was; put the box back in step.
  input.checked = snapshot.value?.[key] ?? false
}

const insertRow = () => {
  const mounted = instance
  const current = snapshot.value
  if (!mounted || !current?.canInsert) return
  const { row } = mounted.selection.get().active
  const { firstCol, lastCol } = tableOf(mounted.workbook).getProperties().range.rect
  const band = `${cellAddress(row, firstCol)}:${cellAddress(row, lastCol)}`
  run(`insertCells('${band}', CellShift.Down)`, (wb) => {
    wb.sheet(0).insertCells(band, engine?.formulon.CellShift.Down ?? 0)
  })
}

const onSheetReady = (mounted: SpreadsheetInstance) => {
  unsubscribe?.()
  instance = mounted
  refresh()
  const stopSelection = mounted.selection.on('change', refresh)
  const stopEdits = mounted.on('cell', refresh)
  unsubscribe = () => {
    stopSelection()
    stopEdits()
  }
}

const start = async () => {
  state.value = 'loading'
  failure.value = ''
  try {
    engine = await getEngine()
    version.value = engine.formulon.getVersion()
    generation.value += 1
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
  snapshot.value = null
  lastCall.value = ''
  callError.value = ''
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
    :reserve="640"
    @run="start"
    @reset="reset"
  >
    <DemoSheet :key="generation" :seed="seed" :height="220" :hint="copy.sheetHint" @ready="onSheetReady" />

    <div class="demo-row">
      <label class="demo-chip table-demo__check">
        <input
          type="checkbox"
          data-testid="toggle-header"
          :checked="snapshot?.headerRow ?? false"
          :disabled="!snapshot"
          @change="toggle('headerRow', $event)"
        />
        {{ copy.header }}
      </label>
      <label class="demo-chip table-demo__check">
        <input
          type="checkbox"
          data-testid="toggle-totals"
          :checked="snapshot?.totalsRow ?? false"
          :disabled="!snapshot"
          @change="toggle('totalsRow', $event)"
        />
        {{ copy.totals }}
      </label>
      <button
        type="button"
        class="demo-button demo-button--ghost table-demo__insert"
        data-testid="insert"
        :disabled="!snapshot?.canInsert"
        @click="insertRow"
      >
        {{ copy.insert }}
      </button>
      <span v-if="snapshot && !snapshot.canInsert" class="demo-hint" data-testid="insert-hint">
        {{ copy.insertHint }}
      </span>
    </div>

    <p v-if="callError" class="demo-hint is-error" data-testid="call-error">
      {{ copy.refused }} {{ callError }}
    </p>

    <dl v-if="snapshot" class="demo-result">
      <div>
        <dt>{{ copy.range }}</dt>
        <dd class="is-formula" data-testid="table-range">{{ snapshot.range }}</dd>
      </div>
      <div>
        <dt class="table-demo__label">{{ TABLE_NAME }}[[#Totals],[Sales]]</dt>
        <dd
          class="is-formula"
          data-testid="totals-value"
          :class="{ 'is-error': snapshot.totals.startsWith('#') }"
        >
          {{ snapshot.totals }}
        </dd>
      </div>
      <div>
        <dt class="table-demo__label">SUM({{ TABLE_NAME }}[Sales])</dt>
        <dd class="is-formula" data-testid="sum-value">{{ snapshot.sum }}</dd>
      </div>
      <div class="is-wide">
        <dt>{{ copy.call }}</dt>
        <dd class="is-formula" data-testid="last-call">{{ lastCall || copy.none }}</dd>
      </div>
    </dl>

    <p v-if="snapshot" class="demo-hint">{{ copy.note }}</p>
  </DemoFrame>
</template>

<style scoped>
.table-demo__check {
  display: inline-flex;
  align-items: center;
  gap: 0.4rem;
  min-height: 2.1rem;
  box-sizing: border-box;
  padding: 0 0.7rem;
  font-family: var(--font-reading);
  font-size: var(--demo-fs-body);
  cursor: pointer;
}

.table-demo__check input {
  margin: 0;
  accent-color: var(--vp-c-brand-1);
}

.table-demo__check.is-disabled {
  opacity: 0.45;
  cursor: not-allowed;
}

.table-demo__insert {
  min-height: 2.1rem;
  box-sizing: border-box;
}

.demo-frame .demo-result dt.table-demo__label {
  letter-spacing: 0;
  text-transform: none;
}
</style>
