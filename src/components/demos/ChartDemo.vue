<script setup lang="ts">
/**
 * ChartDemo — a chart built with `ws.addChart` over A1:B5 and re-typed with
 * `chart.setType`, with the series the chart resolves read back from
 * `chart.getData()` after every call.
 *
 * The grid is a formulon-cell sheet, so the chart is drawn by the grid and the
 * readout comes from the engine, not from the page. Editing a value in column B
 * changes the resolved values because `getData()` reads the current cells.
 */
import type { SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import DemoSheet from './DemoSheet.vue'
import { type Engine, errorText, formatNumber, getEngine } from './engine'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

type Kind = 'Column' | 'Line' | 'Area' | 'Pie'
const KINDS: Kind[] = ['Column', 'Line', 'Area', 'Pie']

const ROWS: Array<[string, number]> = [
  ['Q1', 120],
  ['Q2', 150],
  ['Q3', 90],
  ['Q4', 180]
]
const RANGE = 'A1:B5'
const CHART_ANCHOR = { fromRow: 0, fromCol: 3, toRow: 11, toCol: 8 }

interface Snapshot {
  categories: string[]
  values: string[]
}

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const kind = ref<Kind>('Column')
const snapshot = ref<Snapshot | null>(null)
const lastCall = ref('')
const callError = ref('')

let engine: Engine | null = null
let instance: SpreadsheetInstance | null = null
let unsubscribe: (() => void) | null = null

const copy = computed(() =>
  isJa.value
    ? {
        title: 'グラフの種類と解決されたデータ',
        description: `A1:B5 の範囲から ws.addChart で作ったグラフです。種類を切り替えると chart.setType で最初のプロットグループの種類を置き換えます。系列の参照はそのままです。右の読み取りは chart.getData() の結果です。`,
        type: 'グラフの種類',
        kinds: { Column: '縦棒', Line: '折れ線', Area: '面', Pie: '円' } as Record<Kind, string>,
        call: '直前の呼び出し',
        none: 'addChart({ type: Bar, barDirection: Column, range: A1:B5 })',
        categories: 'categories.labels',
        values: 'series[0].values',
        refused: 'エンジンが操作を拒否しました:',
        sheetHint:
          'B 列の値を書き換えると、getData() の値が現在のセルの値に変わります。グラフの種類は上のボタンで切り替えます。'
      }
    : {
        title: 'Chart type and resolved data',
        description:
          'A chart built over A1:B5 with ws.addChart. Switching the type replaces the type of the first plot group with chart.setType, and the series references stay. The readout is the result of chart.getData().',
        type: 'Chart type',
        kinds: { Column: 'Column', Line: 'Line', Area: 'Area', Pie: 'Pie' } as Record<Kind, string>,
        call: 'Last call',
        none: 'addChart({ type: Bar, barDirection: Column, range: A1:B5 })',
        categories: 'categories.labels',
        values: 'series[0].values',
        refused: 'The engine refused the call:',
        sheetHint:
          'Edit a value in column B and getData() returns the current cell values. Switch the chart type with the buttons above.'
      }
)

const seed = (wb: Workbook) => {
  if (!engine) return
  const { ChartPlotType, ChartBarDirection } = engine.formulon
  const ws = wb.sheet(0)
  ws.setValue('A1', 'Quarter')
  ws.setValue('B1', 'Sales')
  ROWS.forEach(([quarter, sales], index) => {
    ws.setValue(`A${index + 2}`, quarter)
    ws.setValue(`B${index + 2}`, sales)
  })
  ws.setColumnWidth('A:B', 11)
  ws.addChart({
    type: ChartPlotType.Bar,
    barDirection: ChartBarDirection.Column,
    range: RANGE,
    title: 'Sales by quarter',
    anchor: CHART_ANCHOR
  })
  wb.recalc()
}

const chartOf = (wb: Workbook) => wb.sheet(0).listCharts()[0]

const read = (wb: Workbook): Snapshot => {
  const data = chartOf(wb).getData()
  return {
    categories: [...data.categories.labels].map(String),
    values: Array.from(data.series[0].values, (value) => formatNumber(value))
  }
}

const refresh = () => {
  if (!instance) return
  instance.workbook.recalc()
  snapshot.value = read(instance.workbook)
}

const choose = (next: Kind) => {
  if (!engine || !instance || next === kind.value) return
  const { ChartPlotType, ChartBarDirection } = engine.formulon
  const call =
    next === 'Column'
      ? { label: 'setType(0, Bar, { barDirection: Column })', type: ChartPlotType.Bar }
      : { label: `setType(0, ${next})`, type: ChartPlotType[next] }
  lastCall.value = call.label
  callError.value = ''
  try {
    chartOf(instance.workbook).setType(
      0,
      call.type,
      next === 'Column' ? { barDirection: ChartBarDirection.Column } : {}
    )
    kind.value = next
  } catch (error) {
    callError.value = errorText(engine, error)
  }
  refresh()
}

const onSheetReady = (mounted: SpreadsheetInstance) => {
  unsubscribe?.()
  instance = mounted
  refresh()
  unsubscribe = mounted.on('cell', refresh)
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
  snapshot.value = null
  lastCall.value = ''
  callError.value = ''
  kind.value = 'Column'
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
    :reserve="620"
    @run="start"
    @reset="reset"
  >
    <div class="demo-segment" role="tablist" :aria-label="copy.type">
      <button
        v-for="item in KINDS"
        :key="item"
        type="button"
        role="tab"
        class="demo-segment__item"
        :class="{ 'is-active': kind === item }"
        :aria-selected="kind === item"
        :data-testid="`kind-${item}`"
        :disabled="!snapshot"
        @click="choose(item)"
      >
        {{ copy.kinds[item] }}
      </button>
    </div>

    <DemoSheet :seed="seed" :height="300" :hint="copy.sheetHint" @ready="onSheetReady" />

    <p v-if="callError" class="demo-hint is-error" data-testid="call-error">
      {{ copy.refused }} {{ callError }}
    </p>

    <dl v-if="snapshot" class="demo-result">
      <div class="is-wide">
        <dt>{{ copy.call }}</dt>
        <dd class="is-formula" data-testid="last-call">{{ lastCall || copy.none }}</dd>
      </div>
      <div>
        <dt class="chart-demo__label">{{ copy.categories }}</dt>
        <dd class="is-formula" data-testid="categories">{{ snapshot.categories.join(', ') }}</dd>
      </div>
      <div>
        <dt class="chart-demo__label">{{ copy.values }}</dt>
        <dd class="is-formula chart-demo__numbers" data-testid="values">
          {{ snapshot.values.join(', ') }}
        </dd>
      </div>
    </dl>
  </DemoFrame>
</template>

<style scoped>
.chart-demo__numbers {
  font-variant-numeric: tabular-nums;
}

.demo-frame .demo-result dt.chart-demo__label {
  letter-spacing: 0;
  text-transform: none;
}
</style>
