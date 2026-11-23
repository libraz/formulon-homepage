<script setup lang="ts">
/**
 * TableDemo — a worksheet table whose header row, totals row and rows change
 * under the reader's hand, with its range and a `[#Totals]` reference read
 * back after every call.
 *
 * Runs on the raw engine: `Table.insertRows()` is an engine member, and the grid
 * is a plain readout of cells A1:D8. The structured reference is evaluated with
 * `evaluateFormula()` instead of being stored, so it follows the table without
 * pinning the totals row (a stored formula that reads `[#Totals]` makes the
 * engine refuse to turn that row off). The one stored formula, `=B4`, sits
 * outside the table and shows a plain reference moving with an inserted row.
 */
import type { Table, Workbook } from '@libraz/formulon'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import { cellAddress, columnLabel, type Engine, errorText, formatValue, getEngine } from './engine'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

const TABLE_NAME = 'Sales'
const TABLE_RANGE = 'A1:B4'
/** The structured references re-evaluated after every call. */
const TOTALS_FORMULA = `=${TABLE_NAME}[[#Totals],[Sales]]`
const SUM_FORMULA = `=SUM(${TABLE_NAME}[Sales])`
/** Cell the ad-hoc formulas are anchored at (outside the table). */
const PROBE_ANCHOR = 'D1'
/** The stored plain reference, outside the table's columns. */
const REFERENCE_CELL = 'D2'
const REFERENCE_FORMULA = '=B4'

const GRID_ROWS = 8
const GRID_COLS = 4

const SEED: Array<[string, number]> = [
  ['East', 120],
  ['West', 90],
  ['North', 75]
]

type CellRole = 'outside' | 'header' | 'data' | 'totals'

interface GridCell {
  row: number
  col: number
  text: string
  formula: string
  role: CellRole
  editable: boolean
}

interface Snapshot {
  range: string
  headerRow: boolean
  totalsRow: boolean
  dataRows: number
  totals: string
  sum: string
  reference: string
  cells: GridCell[][]
}

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const snapshot = ref<Snapshot | null>(null)
const lastCall = ref('')
const callError = ref('')
const insertAt = ref(1)

let engine: Engine | null = null
let workbook: Workbook | null = null
let table: Table | null = null

const copy = computed(() =>
  isJa.value
    ? {
        title: 'テーブルの作成と行の挿入',
        description: `A1:B4 の値からテーブル ${TABLE_NAME} を作り、ヘッダー行と集計行を切り替え、テーブルの途中に行を挿入します。テーブルの範囲と ${TABLE_NAME}[[#Totals],[Sales]] の値は、呼び出しのたびにエンジンから読み直しています。`,
        create: 'テーブルを作成',
        headerOn: 'ヘッダー行を表示',
        headerOff: 'ヘッダー行を非表示',
        totalsOn: '集計行を表示',
        totalsOff: '集計行を非表示',
        insert: '行を挿入',
        before: '挿入位置',
        position: (n: number) => `${n} 行目の前`,
        append: '末尾',
        range: 'テーブルの範囲',
        headerState: 'ヘッダー行',
        totalsState: '集計行',
        on: 'あり',
        off: 'なし',
        call: '直前の呼び出し',
        none: 'まだありません',
        totalsValue: `${TABLE_NAME}[[#Totals],[Sales]]`,
        sumValue: `SUM(${TABLE_NAME}[Sales])`,
        reference: `${REFERENCE_CELL} の式`,
        refused: 'エンジンが操作を拒否しました:',
        noTable: 'テーブルはまだありません。「テーブルを作成」を押すと A1:B4 に作成されます。',
        gridHint:
          'テーブル内のデータ行は書き換えられます。ヘッダー行と集計行、式のセルは読み取り専用です。',
        note: `集計行を出すと、テーブルの範囲が 1 行広がり、${TABLE_NAME}[[#Totals],[Sales]] に値が入ります。集計行がない間は #REF! です。`
      }
    : {
        title: 'Create a table and insert rows',
        description: `Build the table ${TABLE_NAME} from the values in A1:B4, switch its header row and totals row, and insert a row inside it. The table range and the value of ${TABLE_NAME}[[#Totals],[Sales]] are read back from the engine after each call.`,
        create: 'Create the table',
        headerOn: 'Turn the header row on',
        headerOff: 'Turn the header row off',
        totalsOn: 'Turn the totals row on',
        totalsOff: 'Turn the totals row off',
        insert: 'Insert a row',
        before: 'Insert before',
        position: (n: number) => `Row ${n}`,
        append: 'End',
        range: 'Table range',
        headerState: 'Header row',
        totalsState: 'Totals row',
        on: 'on',
        off: 'off',
        call: 'Last call',
        none: 'none yet',
        totalsValue: `${TABLE_NAME}[[#Totals],[Sales]]`,
        sumValue: `SUM(${TABLE_NAME}[Sales])`,
        reference: `Formula in ${REFERENCE_CELL}`,
        refused: 'The engine refused the call:',
        noTable: 'There is no table yet. Create the table to turn A1:B4 into one.',
        gridHint:
          'Data rows inside the table are editable. The header row, the totals row and formula cells are read-only.',
        note: `Turning the totals row on grows the table range by one row and gives ${TABLE_NAME}[[#Totals],[Sales]] a value. While the row is off, the reference is #REF!.`
      }
)

const a1Range = (rect: { firstRow: number; firstCol: number; lastRow: number; lastCol: number }) =>
  `${cellAddress(rect.firstRow, rect.firstCol)}:${cellAddress(rect.lastRow, rect.lastCol)}`

/** Evaluates a formula without storing it; a failure reads as its error text. */
const probe = (current: Engine, ws: ReturnType<Workbook['sheet']>, formula: string) => {
  try {
    return formatValue(current, ws.evaluateFormula(PROBE_ANCHOR, formula))
  } catch (error) {
    return errorText(current, error)
  }
}

const read = (current: Engine, wb: Workbook, handle: Table | null): Snapshot => {
  const ws = wb.sheet(0)
  const props = handle?.getProperties() ?? null
  const rect = props?.range.rect ?? null
  const dataFirst = rect && props ? rect.firstRow + (props.headerRow ? 1 : 0) : 0
  const dataLast = rect && props ? rect.lastRow - (props.totalsRow ? 1 : 0) : -1

  const roleOf = (row: number, col: number): CellRole => {
    if (!rect || !props) return 'outside'
    if (col < rect.firstCol || col > rect.lastCol || row < rect.firstRow || row > rect.lastRow) {
      return 'outside'
    }
    if (props.headerRow && row === rect.firstRow) return 'header'
    if (props.totalsRow && row === rect.lastRow) return 'totals'
    return 'data'
  }

  const cells: GridCell[][] = []
  for (let row = 0; row < GRID_ROWS; row += 1) {
    const line: GridCell[] = []
    for (let col = 0; col < GRID_COLS; col += 1) {
      const formula = ws.getFormula(row, col) ?? ''
      const role = roleOf(row, col)
      line.push({
        row,
        col,
        text: ws.getDisplayText(row, col).text,
        formula,
        role,
        editable: role === 'data' && !formula && row >= dataFirst && row <= dataLast
      })
    }
    cells.push(line)
  }

  return {
    range: rect ? a1Range(rect) : '',
    headerRow: props?.headerRow ?? false,
    totalsRow: props?.totalsRow ?? false,
    dataRows: Math.max(0, dataLast - dataFirst + 1),
    totals: props ? probe(current, ws, TOTALS_FORMULA) : '',
    sum: props ? probe(current, ws, SUM_FORMULA) : '',
    reference: ws.getFormula(REFERENCE_CELL) ?? '',
    cells
  }
}

const refresh = () => {
  if (!engine || !workbook) return
  workbook.recalc()
  snapshot.value = read(engine, workbook, table)
  insertAt.value = Math.min(insertAt.value, snapshot.value.dataRows)
}

/** Runs one engine call, records it, and reads the sheet back whether or not it threw. */
const run = (label: string, call: () => void) => {
  if (!engine || !workbook) return
  lastCall.value = label
  callError.value = ''
  try {
    call()
  } catch (error) {
    callError.value = errorText(engine, error)
  }
  refresh()
}

const createTable = () =>
  run(`addTable({ range: '${TABLE_RANGE}', name: '${TABLE_NAME}' })`, () => {
    if (!workbook || table) return
    table = workbook.sheet(0).addTable({ range: TABLE_RANGE, name: TABLE_NAME })
    insertAt.value = 1
  })

const toggleTotals = () => {
  const handle = table
  if (!handle || !snapshot.value) return
  const next = !snapshot.value.totalsRow
  run(`update({ totalsRow: ${next} })`, () => handle.update({ totalsRow: next }))
}

const toggleHeader = () => {
  const handle = table
  if (!handle || !snapshot.value) return
  const next = !snapshot.value.headerRow
  run(`update({ headerRow: ${next} })`, () => handle.update({ headerRow: next }))
}

const insertRow = () => {
  const handle = table
  if (!handle) return
  const at = insertAt.value
  run(`insertRows(${at})`, () => handle.insertRows(at))
}

const edit = (cell: GridCell, event: Event) => {
  if (!workbook || !cell.editable) return
  const text = (event.target as HTMLInputElement).value.trim()
  const ws = workbook.sheet(0)
  const address = cellAddress(cell.row, cell.col)
  lastCall.value = `setValue('${address}', ${text === '' ? 'null' : JSON.stringify(text)})`
  callError.value = ''
  try {
    const number = Number(text)
    ws.setValue(address, text === '' ? null : Number.isFinite(number) ? number : text)
  } catch (error) {
    if (engine) callError.value = errorText(engine, error)
  }
  refresh()
}

const insertChoices = computed(() => {
  const count = snapshot.value?.dataRows ?? 0
  return Array.from({ length: count + 1 }, (_, index) => index)
})

const start = async () => {
  state.value = 'loading'
  failure.value = ''
  try {
    engine = await getEngine()
    version.value = engine.formulon.getVersion()
    workbook?.dispose()
    workbook = engine.formulon.Workbook.createDefault()
    table = null
    const ws = workbook.sheet(0)
    ws.setValues('A1', [['Region', 'Sales'], ...SEED])
    ws.setFormula(REFERENCE_CELL, REFERENCE_FORMULA)
    insertAt.value = 1
    lastCall.value = ''
    callError.value = ''
    refresh()
    state.value = 'ready'
  } catch (error) {
    failure.value = String(error)
    state.value = 'error'
  }
}

const reset = () => {
  workbook?.dispose()
  workbook = null
  table = null
  engine = null
  snapshot.value = null
  lastCall.value = ''
  callError.value = ''
  state.value = 'idle'
}

onBeforeUnmount(() => {
  workbook?.dispose()
  workbook = null
  table = null
})
</script>

<template>
  <DemoFrame
    :title="copy.title"
    :description="copy.description"
    :state="state"
    :error="failure"
    :version="version"
    :reserve="620"
    @run="start"
    @reset="reset"
  >
    <div class="demo-row">
      <button
        type="button"
        class="demo-button"
        data-testid="create"
        :disabled="!!snapshot?.range"
        @click="createTable"
      >
        {{ copy.create }}
      </button>
      <button
        type="button"
        class="demo-button demo-button--ghost"
        data-testid="toggle-totals"
        :disabled="!snapshot?.range"
        @click="toggleTotals"
      >
        {{ snapshot?.totalsRow ? copy.totalsOff : copy.totalsOn }}
      </button>
      <button
        type="button"
        class="demo-button demo-button--ghost"
        data-testid="toggle-header"
        :disabled="!snapshot?.range"
        @click="toggleHeader"
      >
        {{ snapshot?.headerRow ? copy.headerOff : copy.headerOn }}
      </button>
    </div>

    <div class="demo-row">
      <label class="demo-field demo-field--inline">
        <span class="demo-label">{{ copy.before }}</span>
        <select
          v-model.number="insertAt"
          class="demo-select"
          data-testid="insert-at"
          :disabled="!snapshot?.range"
        >
          <option v-for="index in insertChoices" :key="index" :value="index">
            {{ index === insertChoices.length - 1 ? copy.append : copy.position(index + 1) }}
          </option>
        </select>
      </label>
      <button
        type="button"
        class="demo-button"
        data-testid="insert"
        :disabled="!snapshot?.range"
        @click="insertRow"
      >
        {{ copy.insert }}
      </button>
    </div>

    <p v-if="snapshot && !snapshot.range" class="demo-hint">{{ copy.noTable }}</p>
    <p v-if="callError" class="demo-hint is-error" data-testid="call-error">
      {{ copy.refused }} {{ callError }}
    </p>

    <div v-if="snapshot" class="demo-subpanel">
      <table class="demo-grid demo-grid--sheet table-demo__grid" data-testid="grid">
        <thead>
          <tr>
            <th></th>
            <th v-for="col in GRID_COLS" :key="col">{{ columnLabel(col - 1) }}</th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="(line, row) in snapshot.cells" :key="row">
            <th>{{ row + 1 }}</th>
            <td
              v-for="cell in line"
              :key="cell.col"
              :class="`is-${cell.role}`"
              :data-addr="cellAddress(cell.row, cell.col)"
            >
              <input
                v-if="cell.editable"
                class="demo-input table-demo__input"
                :value="cell.text"
                :aria-label="cellAddress(cell.row, cell.col)"
                @change="edit(cell, $event)"
              />
              <template v-else>
                {{ cell.text }}
                <small v-if="cell.formula" class="table-demo__formula">{{ cell.formula }}</small>
              </template>
            </td>
          </tr>
        </tbody>
      </table>
      <p class="demo-hint">{{ copy.gridHint }}</p>
    </div>

    <dl v-if="snapshot" class="demo-result">
      <div>
        <dt>{{ copy.range }}</dt>
        <dd class="is-formula" data-testid="table-range">{{ snapshot.range || copy.none }}</dd>
      </div>
      <div>
        <dt>{{ copy.headerState }}</dt>
        <dd data-testid="header-state">{{ snapshot.headerRow ? copy.on : copy.off }}</dd>
      </div>
      <div>
        <dt>{{ copy.totalsState }}</dt>
        <dd data-testid="totals-state">{{ snapshot.totalsRow ? copy.on : copy.off }}</dd>
      </div>
      <div>
        <dt>{{ copy.totalsValue }}</dt>
        <dd
          class="is-formula"
          data-testid="totals-value"
          :class="{ 'is-error': snapshot.totals.startsWith('#') }"
        >
          {{ snapshot.totals || copy.none }}
        </dd>
      </div>
      <div>
        <dt>{{ copy.sumValue }}</dt>
        <dd class="is-formula" data-testid="sum-value">{{ snapshot.sum || copy.none }}</dd>
      </div>
      <div>
        <dt>{{ copy.reference }}</dt>
        <dd class="is-formula" data-testid="reference">{{ snapshot.reference || copy.none }}</dd>
      </div>
      <div>
        <dt>{{ copy.call }}</dt>
        <dd class="is-formula" data-testid="last-call">{{ lastCall || copy.none }}</dd>
      </div>
    </dl>

    <p v-if="snapshot" class="demo-hint">{{ copy.note }}</p>
  </DemoFrame>
</template>

<style scoped>
.table-demo__input {
  width: 5.5rem;
  padding: 0.1rem 0.3rem;
}

.table-demo__formula {
  display: block;
  color: var(--color-text-tertiary);
}

.table-demo__grid td.is-header,
.table-demo__grid td.is-totals {
  font-weight: 600;
}

.table-demo__grid td.is-header,
.table-demo__grid td.is-totals,
.table-demo__grid td.is-data {
  background: color-mix(in srgb, var(--vp-c-brand-2) 8%, transparent);
}

.table-demo__grid td.is-header {
  background: color-mix(in srgb, var(--color-text-primary) 8%, transparent);
}
</style>
