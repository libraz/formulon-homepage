<script setup lang="ts">
/**
 * TraceDemo — dependency tracing over a seeded formula chain.
 *
 * The sheet is a real `formulon-cell` grid, so selecting a cell is selecting a
 * cell: the arrows are the grid's own trace overlay and the addresses listed
 * underneath come from `getPrecedents()` / `getDependents()` on the same workbook.
 * The depth control drives both, because the two calls change meaning at
 * `depth <= 1` (one step) versus a bounded breadth-first walk.
 */
import type { Sheet, SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import DemoSheet from './DemoSheet.vue'
import { cellAddress, getEngine, MAX_TRACE_DEPTH } from './engine'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

/** A cell position: the engine's `CellNode`. */
interface Addr {
  sheet: number
  row: number
  col: number
}

/** Seeded chain: literals in column A, one hop per column to the right. */
const SEED: Array<[number, number, string | number]> = [
  [0, 0, 10],
  [1, 0, 20],
  [2, 0, 30],
  [0, 1, '=A1+A2'],
  [1, 1, '=A2*2'],
  [2, 1, '=A3-A1'],
  [0, 2, '=SUM(B1:B3)'],
  [1, 2, '=B2*1.5'],
  [0, 3, '=C1+C2'],
  [1, 3, '=ROUND(D1/3,2)']
]

/** Cell the demo opens on: the deepest formula in the chain. */
const ENTRY: Addr = { sheet: 0, row: 0, col: 3 }

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const depth = ref(1)
const selected = ref<Addr>(ENTRY)
const selectedFormula = ref('')
const selectedValue = ref('')
const precedents = ref<Addr[]>([])
const dependents = ref<Addr[]>([])

let instance: SpreadsheetInstance | null = null
let unsubscribe: (() => void) | null = null

const copy = computed(() =>
  isJa.value
    ? {
        title: '依存関係のトレース',
        description:
          'グリッド上でセルを選ぶと、そのセルを基点に矢印が引かれます。矢印も下の一覧も、エンジンが返した getPrecedents() / getDependents() の結果そのものです。depth が 1 以下なら 1 ステップ、2 以上なら幅優先探索でその深さまで辿ります。',
        selected: '選択セル',
        depth: '深さ (depth)',
        depthHint: `depth <= 1 は 1 ステップ。エンジン側で ${MAX_TRACE_DEPTH} に丸められます。`,
        precedents: '参照元 (precedents)',
        dependents: '参照先 (dependents)',
        value: '値',
        none: 'なし'
      }
    : {
        title: 'Trace dependencies',
        description:
          'Select a cell in the grid and the arrows are drawn from it. Both the arrows and the list below are what getPrecedents() / getDependents() returned. A depth of 1 or less is a single step; higher values walk the graph breadth-first up to that depth.',
        selected: 'Selected cell',
        depth: 'Depth',
        depthHint: `depth <= 1 means one step; the engine caps depth at ${MAX_TRACE_DEPTH}.`,
        precedents: 'Precedents',
        dependents: 'Dependents',
        value: 'Value',
        none: 'none'
      }
)

const seed = (wb: Workbook) => {
  const ws = wb.sheet(0)
  for (const [row, col, content] of SEED) {
    const a1 = cellAddress(row, col)
    if (typeof content === 'number') ws.setValue(a1, content)
    else ws.setFormula(a1, content)
  }
  wb.recalc()
}

const sameCell = (a: Addr, b: Addr) => a.sheet === b.sheet && a.row === b.row && a.col === b.col

const addressList = (nodes: Addr[]) =>
  nodes.length ? nodes.map((node) => cellAddress(node.row, node.col)).join(', ') : copy.value.none

const selectedAddr = computed(() => cellAddress(selected.value.row, selected.value.col))

const nodeKey = (node: Addr) => `${node.sheet}/${node.row}/${node.col}`

const a1Of = (node: Addr) => cellAddress(node.row, node.col)

/** Ceiling on drawn arrows; a deep selection would otherwise bury the grid. A node's own
 *  arrows are drawn together, so the last node can take the total a few past it. */
const MAX_ARROWS = 64

/**
 * Draws the graph hop by hop rather than as a star around the selection.
 *
 * `audit.tracePrecedents(at)` draws one level from the cell it is given, and
 * the arrows of successive calls accumulate. To show what a depth of N actually
 * covers, each level is asked for its own one-step neighbours and traced from
 * there — B1 → C1 → D1, not B1 → D1.
 */
const drawArrows = (ws: Sheet, addr: Addr, step: number) => {
  if (!instance) return
  const audit = instance.audit

  const walk = (kind: 'precedent' | 'dependent') => {
    const visited = new Set<string>([nodeKey(addr)])
    let frontier: Addr[] = [addr]
    for (
      let level = 0;
      level < step && frontier.length && audit.list().length < MAX_ARROWS;
      level += 1
    ) {
      const next: Addr[] = []
      for (const node of frontier) {
        if (audit.list().length >= MAX_ARROWS) break
        if (kind === 'precedent') audit.tracePrecedents(a1Of(node))
        else audit.traceDependents(a1Of(node))
        const neighbours =
          kind === 'precedent' ? ws.getPrecedents(a1Of(node), 1) : ws.getDependents(a1Of(node), 1)
        for (const neighbour of neighbours) {
          if (visited.has(nodeKey(neighbour))) continue
          visited.add(nodeKey(neighbour))
          next.push(neighbour)
        }
      }
      frontier = next
    }
  }

  walk('precedent')
  walk('dependent')
}

/** Refreshes both readings of the same graph: the address lists from the
 *  engine, and the arrows drawn over the grid. */
const trace = () => {
  if (!instance) return
  const ws = instance.workbook.sheet(0)
  const addr = selected.value
  const step = depth.value
  const notSelf = (node: Addr) => !sameCell(node, addr)

  precedents.value = ws.getPrecedents(a1Of(addr), step).filter(notSelf)
  dependents.value = ws.getDependents(a1Of(addr), step).filter(notSelf)

  selectedFormula.value = ws.getFormula(a1Of(addr)) ?? ''
  selectedValue.value = ws.getDisplayText(a1Of(addr)).text

  instance.audit.clear()
  drawArrows(ws, addr, step)
}

const onSheetReady = (mounted: SpreadsheetInstance) => {
  unsubscribe?.()
  instance = mounted
  mounted.selection.set(a1Of(ENTRY))
  selected.value = ENTRY
  const stopSelection = mounted.selection.on('change', (event) => {
    selected.value = { sheet: event.sheet, ...event.active }
    trace()
  })
  // An edit reshapes the graph — a literal turned into a formula gains
  // precedents — so the readout is rebuilt from the workbook, not patched.
  const stopEdits = mounted.on('cell', trace)
  unsubscribe = () => {
    stopSelection()
    stopEdits()
  }
  trace()
}

const start = async () => {
  state.value = 'loading'
  failure.value = ''
  try {
    const engine = await getEngine()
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
  precedents.value = []
  dependents.value = []
  selectedFormula.value = ''
  selectedValue.value = ''
  selected.value = ENTRY
  depth.value = 1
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
    :reserve="515"
    @run="start"
    @reset="reset"
  >
    <DemoSheet :seed="seed" :height="260" @ready="onSheetReady" />

    <div class="demo-row">
      <label class="demo-field demo-field--inline">
        <span class="demo-label">{{ copy.depth }}: {{ depth }}</span>
        <input
          v-model.number="depth"
          type="range"
          min="1"
          :max="8"
          step="1"
          class="demo-range"
          @input="trace"
        />
      </label>
      <span class="demo-hint">{{ copy.depthHint }}</span>
    </div>

    <dl class="demo-result">
      <div class="is-wide">
        <dt>{{ copy.selected }}</dt>
        <dd>
          {{ selectedAddr }}
          <template v-if="selectedFormula"> · {{ selectedFormula }}</template>
          · {{ copy.value }} {{ selectedValue || '—' }}
        </dd>
      </div>
      <div>
        <dt class="is-precedent">{{ copy.precedents }}</dt>
        <dd>{{ addressList(precedents) }}</dd>
      </div>
      <div>
        <dt class="is-dependent">{{ copy.dependents }}</dt>
        <dd>{{ addressList(dependents) }}</dd>
      </div>
    </dl>
  </DemoFrame>
</template>
