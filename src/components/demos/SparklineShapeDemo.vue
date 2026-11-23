<script setup lang="ts">
/**
 * SparklineShapeDemo — a sparkline group beside its data and a shape, both
 * edited through the sheet facade: the group's type with `updateSparklineGroup`,
 * the shape's preset and text with `shape.update`.
 *
 * Readouts are read back from the engine after each call, so they show what the
 * sheet holds rather than what was requested.
 */
import type { SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import DemoSheet from './DemoSheet.vue'
import { type Engine, errorText, getEngine } from './engine'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

const ROWS: Array<[string, number[]]> = [
  ['North', [12, 18, -6, 24, 9, 30]],
  ['South', [20, -4, 15, 8, -10, 22]],
  ['East', [5, 9, 14, 11, 19, 25]]
]
const TYPES = ['Line', 'Column', 'Stacked'] as const
type TypeName = (typeof TYPES)[number]
const PRESETS = ['roundRect', 'ellipse', 'rect'] as const
const TEXTS = ['Review', 'Approved'] as const

interface Snapshot {
  type: string
  preset: string
  text: string
  count: number
}

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const snapshot = ref<Snapshot | null>(null)
const lastCall = ref('')
const callError = ref('')

let engine: Engine | null = null
let instance: SpreadsheetInstance | null = null
let unsubscribe: (() => void) | null = null

const copy = computed(() =>
  isJa.value
    ? {
        title: 'スパークラインと図形',
        description:
          'B 列から G 列の数値を H2:H4 のスパークライングループが描き、その下に図形が 1 つあります。グループの種類は updateSparklineGroup で、図形のプリセットと文字は shape.update で変えます。',
        type: 'グループの種類',
        preset: '図形のプリセット',
        text: '図形の文字',
        shapePreset: '図形のプリセット',
        shapeText: '図形の文字',
        call: '直前の呼び出し',
        groups: 'スパークライングループ',
        none: 'まだありません',
        refused: 'エンジンが操作を拒否しました:',
        sheetHint: 'B から G 列の値を書き換えると、H 列のスパークラインが描き直されます。'
      }
    : {
        title: 'Sparklines and a shape',
        description:
          'The sparkline group in H2:H4 draws the numbers in B2:G4, and one shape sits below them. The group type changes with updateSparklineGroup; the shape preset and text change with shape.update.',
        type: 'Group type',
        preset: 'Shape preset',
        text: 'Shape text',
        shapePreset: 'Shape preset',
        shapeText: 'Shape text',
        call: 'Last call',
        groups: 'Sparkline groups',
        none: 'none yet',
        refused: 'The engine refused the call:',
        sheetHint: 'Edit a value in B to G and the sparkline in column H is drawn again.'
      }
)

const seed = (wb: Workbook) => {
  const { formulon } = engine as Engine
  const ws = wb.sheet(0)
  ws.setValue('A1', 'Region')
  ws.setValue('H1', 'Trend')
  ROWS.forEach(([region, values], index) => {
    ws.setValue(`A${index + 2}`, region)
    values.forEach((value, col) => {
      ws.setValue(`${String.fromCharCode(66 + col)}${index + 2}`, value)
    })
  })
  ws.setColumnWidth('B:G', 6)
  ws.setColumnWidth('H:H', 16)
  ws.addSparklineGroup({
    type: formulon.SparklineType.Line,
    sparklines: ROWS.map((_, index) => ({
      location: `H${index + 2}`,
      source: `B${index + 2}:G${index + 2}`
    }))
  })
  ws.addShape({
    anchor: { fromRow: 5, fromCol: 1, toRow: 9, toCol: 4 },
    presetGeometry: PRESETS[0],
    text: TEXTS[0],
    fill: { color: '#FFF2CC' }
  })
  wb.recalc()
}

const read = (current: Engine, mounted: SpreadsheetInstance): Snapshot => {
  const ws = mounted.workbook.sheet(0)
  const groups = ws.listSparklineGroups()
  const { SparklineType } = current.formulon
  const type = groups.length
    ? (TYPES.find((name) => SparklineType[name] === groups[0].type) ?? String(groups[0].type))
    : ''
  const props = ws.listShapes()[0]?.getProperties()
  return {
    type,
    preset: props?.presetGeometry ?? '',
    text: props?.text ?? '',
    count: groups.length
  }
}

const refresh = () => {
  if (!engine || !instance) return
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

const setType = (name: TypeName) => {
  const current = engine
  if (!current) return
  run(`updateSparklineGroup(0, { type: SparklineType.${name} })`, (wb) => {
    wb.sheet(0).updateSparklineGroup(0, { type: current.formulon.SparklineType[name] })
  })
}

const updateShape = (key: 'presetGeometry' | 'text', value: string) => {
  run(`shape.update({ ${key}: '${value}' })`, (wb) => {
    wb.sheet(0)
      .listShapes()[0]
      .update({ [key]: value })
  })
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
    :reserve="560"
    @run="start"
    @reset="reset"
  >
    <DemoSheet :seed="seed" :height="250" :hint="copy.sheetHint" @ready="onSheetReady" />

    <div class="demo-row">
      <span class="demo-hint">{{ copy.type }}</span>
      <div class="demo-segment" role="group" :aria-label="copy.type">
        <button
          v-for="name in TYPES"
          :key="name"
          type="button"
          class="demo-segment__item"
          :class="{ 'is-active': snapshot?.type === name }"
          :aria-pressed="snapshot?.type === name"
          :data-testid="`type-${name}`"
          :disabled="!snapshot"
          @click="setType(name)"
        >
          {{ name }}
        </button>
      </div>
    </div>
    <div class="demo-row">
      <span class="demo-hint">{{ copy.preset }}</span>
      <div class="demo-segment" role="group" :aria-label="copy.preset">
        <button
          v-for="name in PRESETS"
          :key="name"
          type="button"
          class="demo-segment__item"
          :class="{ 'is-active': snapshot?.preset === name }"
          :aria-pressed="snapshot?.preset === name"
          :data-testid="`preset-${name}`"
          :disabled="!snapshot"
          @click="updateShape('presetGeometry', name)"
        >
          {{ name }}
        </button>
      </div>
      <span class="demo-hint">{{ copy.text }}</span>
      <div class="demo-segment" role="group" :aria-label="copy.text">
        <button
          v-for="name in TEXTS"
          :key="name"
          type="button"
          class="demo-segment__item"
          :class="{ 'is-active': snapshot?.text === name }"
          :aria-pressed="snapshot?.text === name"
          :data-testid="`text-${name}`"
          :disabled="!snapshot"
          @click="updateShape('text', name)"
        >
          {{ name }}
        </button>
      </div>
    </div>

    <p v-if="callError" class="demo-hint is-error" data-testid="call-error">
      {{ copy.refused }} {{ callError }}
    </p>

    <dl v-if="snapshot" class="demo-result">
      <div>
        <dt>{{ copy.groups }}</dt>
        <dd class="is-formula" data-testid="group-count">{{ snapshot.count }} / type {{ snapshot.type }}</dd>
      </div>
      <div>
        <dt>{{ copy.shapePreset }}</dt>
        <dd class="is-formula" data-testid="shape-preset">{{ snapshot.preset }}</dd>
      </div>
      <div>
        <dt>{{ copy.shapeText }}</dt>
        <dd class="is-formula" data-testid="shape-text">{{ snapshot.text }}</dd>
      </div>
      <div class="is-wide">
        <dt>{{ copy.call }}</dt>
        <dd class="is-formula" data-testid="last-call">{{ lastCall || copy.none }}</dd>
      </div>
    </dl>
  </DemoFrame>
</template>
