<script setup lang="ts">
/**
 * FormulaEvalDemo — type a formula, get the engine's real answer.
 *
 * Two evaluation surfaces are exposed side by side: `evaluateTypedFormula()`
 * on the engine, which evaluates a standalone formula in a throwaway workbook,
 * and `Sheet.evaluateTypedFormula()`, which evaluates against a seeded
 * workbook so cell references resolve. Both report the raw `ValueKind` alongside the formatted
 * result, because the point of the demo is that `#DIV/0!` comes back as an
 * error *value*, not as a thrown exception.
 */
import type { Value, Workbook } from '@libraz/formulon'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import {
  cellAddress,
  type Engine,
  errorText,
  formatValue,
  getEngine,
  isErrorValue,
  kindLabel
} from './engine'
import FormulaInput from './FormulaInput.vue'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

type Mode = 'standalone' | 'workbook'

/** Seed rows for the workbook mode, laid out from A1. */
const SEED_HEADER = ['City', 'Revenue', 'Cost'] as const
const SEED_ROWS = [
  ['Tokyo', 12800, 7400],
  ['Osaka', 9420, 5810],
  ['Nagoya', 7860, 4920]
] as const

/** Anchor cell for `evaluateTypedFormula`, clear of the seeded range. */
const ANCHOR = { row: 5, col: 4 }

const PRESETS: Record<Mode, string[]> = {
  standalone: [
    '=SUM(1,2,3)*2',
    '=ROUND(PI(),4)',
    '=UPPER(LEFT("formulon",7))',
    '=TEXT(DATE(2026,8,11),"yyyy-mm-dd")',
    '=IF(LEN("spill")>3,"long","short")',
    '=1/0'
  ],
  workbook: [
    '=SUM(B2:B4)',
    '=AVERAGE(B2:B4)-AVERAGE(C2:C4)',
    '=VLOOKUP("Osaka",A2:C4,3,FALSE)',
    '=TEXTJOIN(", ",TRUE,A2:A4)',
    '=B2/(C2-C2)'
  ]
}

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const mode = ref<Mode>('standalone')
const formula = ref(PRESETS.standalone[0])

interface EvalOutput {
  formula: string
  kind: string
  text: string
  isError: boolean
  status: string
}
const output = ref<EvalOutput | null>(null)

let engine: Engine | null = null
let workbook: Workbook | null = null

const copy = computed(() =>
  isJa.value
    ? {
        title: '数式を評価する',
        description:
          '入力した数式をブラウザ内の WASM エンジンがそのまま評価します。単体評価は evaluateTypedFormula()、ワークブック評価は Sheet.evaluateTypedFormula() を呼び出しています。',
        modeStandalone: '単体 (evaluateTypedFormula)',
        modeWorkbook: 'ワークブック参照 (Sheet.evaluateTypedFormula)',
        formulaLabel: '数式',
        standaloneHint:
          '単体評価ではセル参照を解決できません。数値・文字列・配列定数を使ってください。',
        workbookHint: 'A2:A4 は都市名、B2:B4 は売上、C2:C4 は費用です。参照範囲を数式に使えます。',
        evaluate: '評価',
        presets: 'サンプル',
        seed: `シードデータ — 数式は ${cellAddress(ANCHOR.row, ANCHOR.col)} に入力したものとして評価されます`,
        seedUnused: 'シードデータ — 単体評価ではこのワークブックは見えません',
        kind: '値の種類',
        value: '結果',
        status: 'ステータス',
        errorNote: 'Excel エラーは例外ではなく値として返ります (kind = Error)。'
      }
    : {
        title: 'Evaluate a formula',
        description:
          'The WASM engine in this page evaluates whatever you type. Standalone evaluation calls evaluateTypedFormula(); workbook evaluation calls Sheet.evaluateTypedFormula() so references resolve.',
        modeStandalone: 'Standalone (evaluateTypedFormula)',
        modeWorkbook: 'With references (Sheet.evaluateTypedFormula)',
        formulaLabel: 'Formula',
        standaloneHint:
          'Use numbers, text or array constants; cell references are unavailable in standalone mode.',
        workbookHint:
          'A2:A4 contains cities, B2:B4 revenue and C2:C4 costs. These ranges are available to your formula.',
        evaluate: 'Evaluate',
        presets: 'Presets',
        seed: `Seed data — the formula is evaluated as if entered at ${cellAddress(ANCHOR.row, ANCHOR.col)}`,
        seedUnused: 'Seed data — standalone evaluation cannot see this workbook',
        kind: 'Value kind',
        value: 'Result',
        status: 'Status',
        errorNote: 'Excel errors come back as values (kind = Error), never as thrown exceptions.'
      }
)

const seedWorkbook = (wb: Workbook) => {
  const ws = wb.sheet(0)
  SEED_HEADER.forEach((label, col) => {
    ws.setText(0, col, label)
  })
  SEED_ROWS.forEach(([city, revenue, cost], i) => {
    ws.setText(i + 1, 0, city as string)
    ws.setNumber(i + 1, 1, revenue as number)
    ws.setNumber(i + 1, 2, cost as number)
  })
  wb.recalc()
}

const start = async () => {
  state.value = 'loading'
  failure.value = ''
  try {
    engine = await getEngine()
    version.value = engine.formulon.getVersion()
    workbook?.dispose()
    workbook = engine.formulon.Workbook.createDefault()
    seedWorkbook(workbook)
    state.value = 'ready'
    evaluate()
  } catch (error) {
    failure.value = String(error)
    state.value = 'error'
  }
}

const evaluate = () => {
  if (!engine || !workbook) return
  const text = formula.value.trim()
  if (!text) return
  let value: Value | undefined
  let status = ''
  try {
    value =
      mode.value === 'standalone'
        ? engine.formulon.evaluateTypedFormula(text)
        : workbook.sheet(0).evaluateTypedFormula(ANCHOR.row, ANCHOR.col, text)
  } catch (error) {
    status = errorText(engine, error)
  }
  output.value = {
    formula: text,
    kind: value ? kindLabel(engine, value.kind) : '',
    text: formatValue(engine, value) || '(blank)',
    isError: isErrorValue(engine, value),
    status
  }
}

const usePreset = (preset: string) => {
  formula.value = preset
  evaluate()
}

const switchMode = (next: Mode) => {
  mode.value = next
  formula.value = PRESETS[next][0]
  evaluate()
}

const reset = () => {
  workbook?.dispose()
  workbook = null
  engine = null
  output.value = null
  mode.value = 'standalone'
  formula.value = PRESETS.standalone[0]
  state.value = 'idle'
}

onBeforeUnmount(() => {
  workbook?.dispose()
  workbook = null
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
    <div class="demo-segment" role="tablist">
      <button
        type="button"
        role="tab"
        class="demo-segment__item"
        :class="{ 'is-active': mode === 'standalone' }"
        :aria-selected="mode === 'standalone'"
        @click="switchMode('standalone')"
      >
        {{ copy.modeStandalone }}
      </button>
      <button
        type="button"
        role="tab"
        class="demo-segment__item"
        :class="{ 'is-active': mode === 'workbook' }"
        :aria-selected="mode === 'workbook'"
        @click="switchMode('workbook')"
      >
        {{ copy.modeWorkbook }}
      </button>
    </div>

    <!-- Shown in both modes: standalone evaluation cannot reach this data, and
         seeing it sit there unreachable is the difference between the two
         surfaces. Keeping it mounted also stops the panel from resizing under
         the reader when the mode changes. -->
    <div class="demo-subpanel" :class="{ 'is-inactive': mode === 'standalone' }">
      <span class="demo-label">{{ mode === 'workbook' ? copy.seed : copy.seedUnused }}</span>
      <table class="demo-grid">
        <thead>
          <tr>
            <th></th>
            <th v-for="(head, col) in SEED_HEADER" :key="head">{{ String.fromCharCode(65 + col) }}</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <th>1</th>
            <td v-for="head in SEED_HEADER" :key="head">{{ head }}</td>
          </tr>
          <tr v-for="(row, i) in SEED_ROWS" :key="row[0]">
            <th>{{ i + 2 }}</th>
            <td v-for="(cell, c) in row" :key="c" :class="{ 'is-num': typeof cell === 'number' }">
              {{ cell }}
            </td>
          </tr>
        </tbody>
      </table>
    </div>

    <FormulaInput
      v-model="formula"
      :label="copy.formulaLabel"
      :action-label="copy.evaluate"
      :placeholder="mode === 'standalone' ? '=ROUND(PI(), 4)' : '=SUM(B2:B4)'"
      :context-hint="mode === 'standalone' ? copy.standaloneHint : copy.workbookHint"
      @submit="evaluate"
    />

    <div class="demo-row">
      <span class="demo-label">{{ copy.presets }}</span>
      <button
        v-for="preset in PRESETS[mode]"
        :key="preset"
        type="button"
        class="demo-chip"
        @click="usePreset(preset)"
      >
        {{ preset }}
      </button>
    </div>

    <dl v-if="output" class="demo-result">
      <div>
        <dt>{{ copy.value }}</dt>
        <dd :class="{ 'is-error': output.isError }">{{ output.text }}</dd>
      </div>
      <div>
        <dt>{{ copy.kind }}</dt>
        <dd>{{ output.kind }}</dd>
      </div>
      <div v-if="output.status">
        <dt>{{ copy.status }}</dt>
        <dd class="is-error">{{ output.status }}</dd>
      </div>
    </dl>

    <p v-if="output?.isError" class="demo-hint">{{ copy.errorNote }}</p>
  </DemoFrame>
</template>
