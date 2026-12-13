<script setup lang="ts">
/**
 * HostFunctionDemo — a synchronous and an asynchronous host function in one sheet.
 *
 * `NET_PRICE` answers during the calculation. `FX_RATE` answers after a delay, so its cell
 * and the formula that reads it show `#BUSY!` until the answer has arrived and a
 * recalculation publishes it. The demo leaves that recalculation to the reader: the
 * result listener only reports the arrival.
 */
import type { Workbook } from '@libraz/formulon'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import { type Engine, errorText, getEngine } from './engine'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

const DELAY_MS = 1500
const RATES: Record<string, number> = { EUR: 1.08, GBP: 1.27 }
/** `XYZ` has no rate, so its promise rejects and the cell reads `#VALUE!`. */
const CURRENCIES = ['EUR', 'GBP', 'XYZ'] as const
type Currency = (typeof CURRENCIES)[number]

/** Address and stored content; `A1` is the input the currency buttons write. */
const CELLS: ReadonlyArray<readonly [string, string]> = [
  ['A1', ''],
  ['B1', '=NET_PRICE(100, 0.1)'],
  ['B2', '=FX_RATE(A1)'],
  ['B3', '=B1*B2']
]

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const currency = ref<Currency>('EUR')
const values = ref<string[]>([])
const pending = ref(false)
const arrived = ref(false)
const actionError = ref('')
const log = ref<string[]>([])

let engine: Engine | null = null
let workbook: Workbook | null = null
let started = 0
const timers = new Set<ReturnType<typeof setTimeout>>()

const copy = computed(() =>
  isJa.value
    ? {
        title: '同期と非同期のホスト関数',
        description:
          'NET_PRICE はその場で答え、FX_RATE は 1.5 秒後に答えます。答えが届くまで、FX_RATE のセルとそれを参照するセルは #BUSY! を表示します。届いた答えは次の再計算で反映されます。',
        currency: '通貨（A1）',
        recalc: '再計算する',
        cell: 'セル',
        contents: '内容',
        value: '値',
        waiting: '答えを待っている呼び出しがあります。',
        arrived: '答えが届きました。再計算すると表示されます。',
        idle: '待っている呼び出しはありません。',
        log: 'イベント',
        called: (code: string) => `FX_RATE("${code}") を呼び出しました`,
        accepted: '答えを受け付けました',
        recalculated: '再計算しました',
        xyz: 'XYZ には為替レートがないため、プロミスが拒否されます。'
      }
    : {
        title: 'A synchronous and an asynchronous host function',
        description:
          'NET_PRICE answers at once and FX_RATE answers after 1.5 seconds. Until its answer arrives, the FX_RATE cell and the cell that reads it show #BUSY!. An answer that has arrived is published by the next recalculation.',
        currency: 'Currency (A1)',
        recalc: 'Recalculate',
        cell: 'Cell',
        contents: 'Contents',
        value: 'Value',
        waiting: 'A call is waiting for its answer.',
        arrived: 'An answer has arrived. Recalculate to show it.',
        idle: 'No call is waiting.',
        log: 'Events',
        called: (code: string) => `Called FX_RATE("${code}")`,
        accepted: 'Answer accepted',
        recalculated: 'Recalculated',
        xyz: 'XYZ has no rate, so the promise is rejected.'
      }
)

const note = (message: string) => {
  const seconds = ((performance.now() - started) / 1000).toFixed(1)
  log.value = [`${seconds} s  ${message}`, ...log.value].slice(0, 6)
}

/** Reads every cell, which in Automatic mode also calculates what is dirty. */
const readCells = () => {
  if (!workbook) return
  const ws = workbook.sheet(0)
  values.value = CELLS.map(([address]) => {
    const value = ws.getValue(address)
    return value === null ? '' : String(value)
  })
  pending.value = workbook.hasPendingHostCalls()
}

const register = (wb: Workbook, formulon: Engine['formulon']) => {
  wb.addHostFunction(
    { name: 'NET_PRICE', params: [{ name: 'price' }, { name: 'discount' }] },
    (_call, price, discount) => (price as number) * (1 - (discount as number))
  )
  wb.addHostFunction(
    {
      name: 'FX_RATE',
      mode: formulon.HostFunctionMode.Async,
      params: [{ name: 'currency' }]
    },
    (_call, code) => {
      const key = String(code)
      note(copy.value.called(key))
      return new Promise<number>((resolve, reject) => {
        const timer = setTimeout(() => {
          timers.delete(timer)
          const rate = RATES[key]
          if (rate === undefined) reject(new Error(`no rate for ${key}`))
          else resolve(rate)
        }, DELAY_MS)
        timers.add(timer)
      })
    }
  )
}

const recalculate = () => {
  if (!workbook || !engine) return
  actionError.value = ''
  try {
    workbook.recalc()
    arrived.value = false
    note(copy.value.recalculated)
    readCells()
  } catch (error) {
    actionError.value = errorText(engine, error)
  }
}

const choose = (code: Currency) => {
  if (!workbook || !engine || code === currency.value) return
  actionError.value = ''
  try {
    currency.value = code
    workbook.sheet(0).setText('A1', code)
    readCells()
  } catch (error) {
    actionError.value = errorText(engine, error)
  }
}

const release = () => {
  for (const timer of timers) clearTimeout(timer)
  timers.clear()
  if (workbook) {
    workbook.setHostResultListener(null)
    workbook.dispose()
  }
  workbook = null
}

const start = async () => {
  state.value = 'loading'
  failure.value = ''
  try {
    engine = await getEngine()
    const { formulon } = engine
    version.value = formulon.getVersion()
    release()
    started = performance.now()
    log.value = []
    currency.value = 'EUR'
    arrived.value = false
    const wb = formulon.Workbook.createDefault()
    workbook = wb
    register(wb, formulon)
    wb.setHostResultListener(() => {
      arrived.value = true
      note(copy.value.accepted)
    })
    const ws = wb.sheet(0)
    ws.setText('A1', currency.value)
    for (const [address, contents] of CELLS) {
      if (contents.startsWith('=')) ws.setFormula(address, contents)
    }
    readCells()
    state.value = 'ready'
  } catch (error) {
    failure.value = engine ? errorText(engine, error) : String(error)
    state.value = 'error'
  }
}

const reset = () => {
  release()
  engine = null
  values.value = []
  log.value = []
  pending.value = false
  arrived.value = false
  actionError.value = ''
  state.value = 'idle'
}

onBeforeUnmount(release)

const contentsOf = (index: number) => (index === 0 ? currency.value : CELLS[index][1])

const status = computed(() => {
  if (arrived.value) return copy.value.arrived
  return pending.value ? copy.value.waiting : copy.value.idle
})
</script>

<template>
  <DemoFrame
    :title="copy.title"
    :description="copy.description"
    :state="state"
    :error="failure"
    :version="version"
    :reserve="430"
    @run="start"
    @reset="reset"
  >
    <div class="demo-row">
      <span class="demo-label">{{ copy.currency }}</span>
      <div class="demo-segment demo-segment--inline">
        <button
          v-for="code in CURRENCIES"
          :key="code"
          type="button"
          class="demo-segment__item"
          :class="{ 'is-active': code === currency }"
          :aria-pressed="code === currency"
          :data-testid="`currency-${code}`"
          @click="choose(code)"
        >
          {{ code }}
        </button>
      </div>
      <button type="button" class="demo-button" data-testid="recalc" @click="recalculate">{{ copy.recalc }}</button>
    </div>

    <div class="demo-subpanel">
      <table class="demo-grid demo-grid--list">
        <thead>
          <tr>
            <th>{{ copy.cell }}</th>
            <th>{{ copy.contents }}</th>
            <th>{{ copy.value }}</th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="([address], i) in CELLS" :key="address">
            <th>{{ address }}</th>
            <td :class="{ 'is-formula': i > 0 }">{{ contentsOf(i) }}</td>
            <td :class="{ 'is-error': values[i]?.startsWith('#') }" :data-testid="`value-${address}`">{{ values[i] ?? '—' }}</td>
          </tr>
        </tbody>
      </table>
    </div>

    <p class="demo-hint" role="status" data-testid="status">{{ status }}</p>
    <p v-if="currency === 'XYZ'" class="demo-hint">{{ copy.xyz }}</p>
    <p v-if="actionError" class="demo-hint is-error">{{ actionError }}</p>

    <div class="demo-subpanel">
      <span class="demo-label">{{ copy.log }}</span>
      <ol class="host-demo__log">
        <li v-for="(line, i) in log" :key="`${i}:${line}`">{{ line }}</li>
      </ol>
    </div>
  </DemoFrame>
</template>

<style scoped>
.host-demo__log {
  margin: 0;
  padding: 0;
  list-style: none;
  font-family: var(--vp-font-family-mono);
  font-size: 0.78rem;
  color: var(--color-text-secondary);
}

.host-demo__log li {
  margin: 0;
  white-space: pre;
}
</style>
