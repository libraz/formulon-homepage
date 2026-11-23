<script setup lang="ts">
/**
 * ConditionalFormatDemo — what `evaluateCfRange()` returns for a range, next to
 * the grid it describes.
 *
 * Two rules sit on the same column: a "greater than 100" cell-is rule that applies
 * a differential format, and a three-colour scale. The grid is the live formulon-cell
 * sheet; the list beside it is read straight back from the engine, so editing a
 * value moves a cell in and out of the cell-is match and shifts every scale colour.
 * The evaluation is a read: the demo never asks the engine to colour anything, it
 * only shows what a host would be told to draw.
 */
import type { CfMatch } from '@libraz/formulon'
import type { SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import DemoSheet from './DemoSheet.vue'
import { cellAddress, type Engine, formatValue, getEngine } from './engine'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

/** The column the rules cover, and the threshold of the cell-is rule. */
const RANGE = 'B2:B7'
const THRESHOLD = 100
const HIGHLIGHT_FILL = '#FFC7CE'
const SCALE_COLORS = ['#F8696B', '#FFEB84', '#63BE7B']

const SEED: Array<[string, number]> = [
  ['East', 120],
  ['West', 90],
  ['North', 75],
  ['South', 140],
  ['Central', 60],
  ['Islands', 105]
]

interface MatchView {
  key: string
  priority: number
  /** Which copy string names the match; `other` shows `detail` alone. */
  kind: 'differential' | 'scale' | 'other'
  detail: string
  /** A fill the match asks for, when it carries one the demo can show. */
  color: string
}

interface HitView {
  addr: string
  value: string
  matches: MatchView[]
}

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const hits = ref<HitView[]>([])
const callFailed = ref('')

let engine: Engine | null = null
let instance: SpreadsheetInstance | null = null
let unsubscribe: (() => void) | null = null

const copy = computed(() =>
  isJa.value
    ? {
        title: '範囲に対する条件付き書式の評価',
        description: `B2:B7 には「${THRESHOLD} より大きい」セルの書式ルールと、3 色スケールが設定されています。値を書き換えると、evaluateCfRange() が返す一致の一覧がその場で変わります。`,
        call: '呼び出し',
        matched: '一致したセル',
        none: '一致したセルはありません。',
        cell: 'セル',
        value: '値',
        matches: '一致したルール(優先順位順)',
        differential: '差分書式',
        scale: 'カラースケール',
        priority: '優先順位',
        failed: '評価できませんでした。',
        sheetHint:
          'B 列の値を書き換えてください。ルールは書き込みではなく評価されるだけで、色づけは一覧の内容にもとづきます。'
      }
    : {
        title: 'Evaluate conditional formats over a range',
        description: `B2:B7 carries a "greater than ${THRESHOLD}" format rule and a three-colour scale. Edit a value and the matches evaluateCfRange() returns change with it.`,
        call: 'Call',
        matched: 'Cells matched',
        none: 'No cell matched.',
        cell: 'Cell',
        value: 'Value',
        matches: 'Matching rules (priority order)',
        differential: 'Differential format',
        scale: 'Color scale',
        priority: 'priority',
        failed: 'The range could not be evaluated.',
        sheetHint:
          'Edit a value in column B. The rules are only evaluated, never written back, and the list shows what a host would be told to draw.'
      }
)

const callText = `evaluateCfRange('${RANGE}')`

/** `0xAARRGGBB` to `#RRGGBB`. */
const hex = (argb: number) => `#${(argb & 0xffffff).toString(16).padStart(6, '0').toUpperCase()}`

const seed = (wb: Workbook) => {
  if (!engine) return
  const { CfRuleType, ComparisonOperator, CfValueObjectType, FillPattern } = engine.formulon
  const ws = wb.sheet(0)
  ws.setValue('A1', 'Region')
  ws.setValue('B1', 'Sales')
  SEED.forEach(([region, sales], index) => {
    ws.setValue(cellAddress(index + 1, 0), region)
    ws.setValue(cellAddress(index + 1, 1), sales)
  })
  ws.addCfRule({
    type: CfRuleType.CellIs,
    ranges: RANGE,
    operator: ComparisonOperator.GreaterThan,
    formula1: String(THRESHOLD),
    format: { fill: { pattern: FillPattern.Solid, foreground: HIGHLIGHT_FILL } },
    priority: 1
  })
  ws.addCfRule({
    type: CfRuleType.ColorScale,
    ranges: RANGE,
    priority: 2,
    colorScale: {
      thresholds: [
        { type: CfValueObjectType.Min },
        { type: CfValueObjectType.Percentile, value: '50' },
        { type: CfValueObjectType.Max }
      ],
      colors: SCALE_COLORS
    }
  })
  wb.recalc()
}

/** One match as a chip: its label, priority and, where the match carries a fill, that fill. */
const describe = (match: CfMatch, { formulon }: Engine): MatchView => {
  const { CfMatchKind } = formulon
  const key = `${match.kind}-${match.priority}`
  const { priority } = match
  if (match.kind === CfMatchKind.DifferentialFormat) {
    const detail = match.dxfIndex === null ? '' : `#${match.dxfIndex}`
    return { key, priority, kind: 'differential', detail, color: HIGHLIGHT_FILL }
  }
  if (match.kind === CfMatchKind.ColorScale) {
    const color = hex(match.color.argb)
    return { key, priority, kind: 'scale', detail: color, color }
  }
  return { key, priority, kind: 'other', detail: String(match.kind), color: '' }
}

// Labelled at render time so a language switch relabels the chips already listed.
const labelOf = (match: MatchView): string => {
  if (match.kind === 'other') return match.detail
  const name = match.kind === 'differential' ? copy.value.differential : copy.value.scale
  return match.detail ? `${name} ${match.detail}` : name
}

const refresh = () => {
  const current = engine
  if (!instance || !current) return
  const ws = instance.workbook.sheet(0)
  try {
    hits.value = ws.evaluateCfRange(RANGE).map((hit) => ({
      addr: cellAddress(hit.row, hit.col),
      value: formatValue(current, ws.getValue(hit.row, hit.col)),
      matches: hit.matches.map((match) => describe(match, current))
    }))
    callFailed.value = ''
  } catch (error) {
    hits.value = []
    callFailed.value = String(error)
  }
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
  hits.value = []
  callFailed.value = ''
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
    :reserve="520"
    @run="start"
    @reset="reset"
  >
    <div class="demo-split cf-demo">
      <div class="demo-subpanel">
        <DemoSheet :seed="seed" :height="250" :hint="copy.sheetHint" @ready="onSheetReady" />
      </div>

      <div class="demo-subpanel">
        <dl class="demo-result">
          <div>
            <dt>{{ copy.call }}</dt>
            <dd class="is-formula" data-testid="cf-call">{{ callText }}</dd>
          </div>
          <div>
            <dt>{{ copy.matched }}</dt>
            <dd data-testid="cf-count">{{ hits.length }}</dd>
          </div>
        </dl>

        <p v-if="callFailed" class="demo-hint is-error">{{ copy.failed }} {{ callFailed }}</p>
        <p v-else-if="!hits.length" class="demo-hint">{{ copy.none }}</p>
        <table v-else class="demo-grid demo-grid--list" data-testid="cf-hits">
          <thead>
            <tr>
              <th>{{ copy.cell }}</th>
              <th>{{ copy.value }}</th>
              <th>{{ copy.matches }}</th>
            </tr>
          </thead>
          <tbody>
            <tr v-for="hit in hits" :key="hit.addr" :data-addr="hit.addr">
              <td>{{ hit.addr }}</td>
              <td class="is-num">{{ hit.value }}</td>
              <td>
                <span v-for="match in hit.matches" :key="match.key" class="cf-demo__match">
                  <span
                    v-if="match.color"
                    class="cf-demo__swatch"
                    :style="{ background: match.color }"
                  ></span>
                  {{ labelOf(match) }}
                  <span class="cf-demo__priority">{{ copy.priority }} {{ match.priority }}</span>
                </span>
              </td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  </DemoFrame>
</template>

<style scoped>
.cf-demo__match {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 0 0.35rem;
}

.cf-demo__match + .cf-demo__match {
  margin-top: 0.25rem;
}

/* The list column wraps instead of scrolling inside a narrow half-panel. */
.cf-demo :deep(.demo-grid--list th) {
  white-space: normal;
}

.cf-demo__swatch {
  width: 0.9rem;
  height: 0.9rem;
  border: 1px solid var(--vp-c-divider);
  border-radius: 2px;
}

.cf-demo__priority {
  color: var(--color-text-tertiary);
}
</style>
