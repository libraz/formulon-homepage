<script setup lang="ts">
/**
 * CellFeatureDemo — one workbook feature, played step by step in an embedded
 * formulon-cell sheet with the ribbon, the way a reader would do it in Excel.
 *
 * Each feature is a file under ./cellFeatures that default-exports a
 * CellFeatureScenario; `feature` is that file's name. Before a step runs, a
 * pointer travels to the ribbon control the step names and the range it acts
 * on is selected, so the reader sees where the change will happen.
 */
import type { SpreadsheetInstance } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, reactive, ref } from 'vue'
import type { CellFeatureScenario, CellFeatureStep } from './cellFeatures/types'
import DemoFrame from './DemoFrame.vue'
import DemoSheet from './DemoSheet.vue'
import { getEngine } from './engine'

const props = defineProps<{ feature: string }>()

// Room for the ribbon and formula bar above the grid inside the sheet host.
const RIBBON_PX = 150

const scenarios = import.meta.glob<CellFeatureScenario>(
  ['./cellFeatures/*.ts', '!./cellFeatures/types.ts', '!./cellFeatures/*.test.ts'],
  {
    eager: true,
    import: 'default'
  }
)

const scenario = computed(() => {
  const found = scenarios[`./cellFeatures/${props.feature}.ts`]
  if (!found) throw new Error(`Unknown cell feature demo: ${props.feature}`)
  return found
})

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')
const copy = computed(() => scenario.value.copy[isJa.value ? 'ja' : 'en'])
const labels = computed(() =>
  isJa.value
    ? {
        play: '再生',
        pause: '一時停止',
        resume: '再開',
        replay: 'もう一度',
        reset: 'リセット',
        steps: 'このデモで行う操作',
        stepsHint: '▶ を押すと、上のシートで順に実行します',
        idle: (total: number) => `${total} 手順`,
        done: '完了 · シートは操作できます',
        target: '操作',
        result: '結果',
        credit: ['このシートの UI は', 'を使用しています。']
      }
    : {
        play: 'Play',
        pause: 'Pause',
        resume: 'Resume',
        replay: 'Replay',
        reset: 'Reset',
        steps: 'What this demo does',
        stepsHint: 'Press ▶ to perform them in the sheet above',
        idle: (total: number) => `${total} steps`,
        done: 'Done · the sheet stays editable',
        target: 'Click',
        result: 'Result',
        credit: ['Spreadsheet UI powered by', '']
      }
)

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const generation = ref(0)

// A step is pointed at, run, then held so its result can be read.
const TRAVEL_MS = 700
const PRESS_MS = 260
const LEAD_MS = 1500
const HOLD_MS = 2600

type Phase = 'lead' | 'run' | 'hold'

let instance: SpreadsheetInstance | null = null
const sheetReady = ref(false)
/** Index of the step being played, -1 when idle. */
const current = ref(-1)
const phase = ref<Phase>('lead')
const played = ref(false)
const paused = ref(false)
const playError = ref('')
// Stop, reset or unmount bumps this, so a running loop stops at its next await.
let playToken = 0
let pendingReady: (() => void) | null = null
const root = ref<HTMLElement | null>(null)
const stage = ref<HTMLElement | null>(null)

/** The pointer and the spotlight drawn over the stage, in stage coordinates. */
const pointer = reactive({ x: 0, y: 0, shown: false, pressing: false })
const spot = ref<{ x: number; y: number; w: number; h: number } | null>(null)
const controlName = ref('')

const playing = computed(() => current.value >= 0)
const primaryLabel = computed(() => {
  if (playing.value) return paused.value ? labels.value.resume : labels.value.pause
  return played.value ? labels.value.replay : labels.value.play
})
const total = computed(() => copy.value.steps.length)
const counter = computed(() => {
  if (playing.value) return `${current.value + 1} / ${total.value}`
  return played.value ? labels.value.done : labels.value.idle(total.value)
})

const stepState = (index: number) => {
  if (index === current.value) return 'current'
  if (playing.value ? index < current.value : played.value) return 'done'
  return 'upcoming'
}

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

const TICK_MS = 50

/** Waits `ms` of unpaused time; returns early once the run is superseded. */
const wait = async (ms: number) => {
  const mine = playToken
  let left = ms
  while (left > 0 && mine === playToken) {
    await sleep(TICK_MS)
    if (!paused.value) left -= TICK_MS
  }
}

const onSheetReady = (mounted: SpreadsheetInstance) => {
  instance = mounted
  sheetReady.value = true
  pendingReady?.()
  pendingReady = null
}

/** Ribbon scrollers moved to bring a control into view, with their earlier offsets. */
let scrolled: Array<[HTMLElement, number]> = []

const restoreScroll = () => {
  for (const [el, left] of scrolled) el.scrollLeft = left
  scrolled = []
}

/**
 * The ribbon control a step names, scrolled into the stage when a narrow
 * ribbon has pushed it past the edge; null when it still cannot be seen.
 */
const findControl = (step: CellFeatureStep, box: DOMRect): HTMLElement | null => {
  if (!step.control || !stage.value) return null
  const el = stage.value.querySelector<HTMLElement>(
    `[data-ribbon-command="${CSS.escape(step.control)}"]`
  )
  if (!el || el.getClientRects().length === 0) return null
  const inside = () => {
    const rect = el.getBoundingClientRect()
    return rect.left >= box.left && rect.right <= box.right
  }
  if (inside()) return el
  for (let node = el.parentElement; node && node !== stage.value; node = node.parentElement) {
    if (node.scrollWidth > node.clientWidth) scrolled.push([node, node.scrollLeft])
  }
  el.scrollIntoView({ block: 'nearest', inline: 'center', behavior: 'instant' })
  return inside() ? el : null
}

// The control's name without the shortcut its tooltip appends, e.g. "Bold (Ctrl+B)".
const controlLabel = (el: HTMLElement) =>
  (el.getAttribute('aria-label') || el.title || el.textContent || '')
    .replace(/\s+/g, ' ')
    .replace(/\s*\([^)]*\)$/, '')
    .trim()

const parkPointer = () => {
  const box = stage.value?.getBoundingClientRect()
  if (!box) return
  pointer.x = box.width * 0.62
  pointer.y = box.height * 0.72
}

/** Points at the step's control and selects its range; resolves when the lead time is spent. */
const lead = async (step: CellFeatureStep, mine: number) => {
  if (step.range) instance?.selection.set(step.range)
  const box = stage.value?.getBoundingClientRect()
  const el = box ? findControl(step, box) : null
  if (!el || !box) {
    controlName.value = ''
    await wait(LEAD_MS)
    return
  }
  const rect = el.getBoundingClientRect()
  const pad = 4
  controlName.value = controlLabel(el)
  spot.value = {
    x: rect.left - box.left - pad,
    y: rect.top - box.top - pad,
    w: rect.width + pad * 2,
    h: rect.height + pad * 2
  }
  pointer.shown = true
  pointer.x = rect.left - box.left + rect.width * 0.55
  pointer.y = rect.top - box.top + rect.height * 0.6
  await wait(TRAVEL_MS)
  if (mine !== playToken) return
  pointer.pressing = true
  await wait(PRESS_MS)
  pointer.pressing = false
  await wait(LEAD_MS - TRAVEL_MS - PRESS_MS)
}

const clearOverlay = () => {
  restoreScroll()
  spot.value = null
  pointer.shown = false
  pointer.pressing = false
}

const play = async () => {
  if (!instance || playing.value) return
  const mine = ++playToken
  // Keep the steps and the sheet in view together while they play.
  root.value?.scrollIntoView({ block: 'nearest', behavior: 'smooth' })
  // Replaying starts from the seeded sheet, not from the previous run's result.
  if (played.value) {
    played.value = false
    await remount()
    if (mine !== playToken || !instance) return
  }
  playError.value = ''
  if (
    document.activeElement instanceof HTMLElement &&
    stage.value?.contains(document.activeElement)
  ) {
    document.activeElement.blur()
  }
  parkPointer()
  const ctx = { instance, wb: instance.workbook }
  for (const [index, step] of scenario.value.play.entries()) {
    current.value = index
    phase.value = 'lead'
    await lead(step, mine)
    if (mine !== playToken) return
    phase.value = 'run'
    spot.value = null
    try {
      await step.run(ctx)
    } catch (error) {
      playError.value = String(error)
      break
    }
    phase.value = 'hold'
    restoreScroll()
    pointer.shown = false
    await wait(HOLD_MS)
    if (mine !== playToken) return
  }
  clearOverlay()
  paused.value = false
  current.value = -1
  played.value = true
}

/** Stops any run and puts the seeded sheet back, like a player's stop button. */
const rewind = async () => {
  playToken += 1
  clearOverlay()
  current.value = -1
  paused.value = false
  played.value = false
  await remount()
}

// The sheet is read-only while a run plays: the overlay takes pointer input, this takes keys.
const guardKeys = (event: KeyboardEvent) => {
  if (!playing.value) return
  event.preventDefault()
  event.stopPropagation()
}

const primary = () => {
  if (!playing.value) void play()
  else paused.value = !paused.value
}

// Mounts a fresh sheet and resolves once it reports ready.
const remount = () =>
  new Promise<void>((resolve) => {
    sheetReady.value = false
    instance = null
    pendingReady = resolve
    generation.value += 1
  })

onBeforeUnmount(() => {
  playToken += 1
})

const start = async () => {
  state.value = 'loading'
  failure.value = ''
  try {
    version.value = (await getEngine()).formulon.getVersion()
    generation.value += 1
    state.value = 'ready'
  } catch (error) {
    failure.value = String(error)
    state.value = 'error'
  }
}
</script>

<template>
  <DemoFrame
    :title="copy.title"
    :description="copy.body"
    :state="state"
    :error="failure"
    :version="version"
    :reserve="(scenario.height ?? 300) + 330"
    :resettable="false"
    @run="start"
  >
    <div
      ref="root"
      class="player"
      :data-playing="playing"
      :data-paused="paused"
      :data-phase="playing ? phase : undefined"
    >
      <div ref="stage" class="player__stage" @keydown.capture="guardKeys">
        <DemoSheet
          :key="generation"
          bare
          :seed="scenario.seed"
          :ribbon-tab="scenario.tab"
          :height="(scenario.height ?? 300) + RIBBON_PX"
          @ready="onSheetReady"
        />
        <div class="player__overlay" aria-hidden="true">
          <div
            class="player__spot"
            :data-on="spot !== null"
            :style="
              spot
                ? {
                    transform: `translate(${spot.x}px, ${spot.y}px)`,
                    width: `${spot.w}px`,
                    height: `${spot.h}px`
                  }
                : undefined
            "
          ></div>
          <div
            class="player__pointer"
            :data-shown="pointer.shown"
            :data-pressing="pointer.pressing"
            :style="{ transform: `translate(${pointer.x}px, ${pointer.y}px)` }"
          >
            <span class="player__ripple"></span>
            <svg viewBox="0 0 20 22" width="20" height="22">
              <path
                d="M2.5 1.8v15.4l4.1-3.9 2.7 6.2 3-1.3-2.7-6.1h5.6z"
                stroke-linejoin="round"
              />
            </svg>
          </div>
        </div>
      </div>

      <div class="player__bar">
        <button
          type="button"
          class="player__button"
          :data-mode="playing ? (paused ? 'resume' : 'pause') : played ? 'replay' : 'play'"
          :disabled="!sheetReady"
          :aria-label="primaryLabel"
          @click="primary"
        >
          <svg v-if="playing && !paused" viewBox="0 0 16 16" aria-hidden="true">
            <rect x="4" y="3.5" width="2.6" height="9" rx="0.8" />
            <rect x="9.4" y="3.5" width="2.6" height="9" rx="0.8" />
          </svg>
          <svg v-else-if="played && !playing" viewBox="0 0 16 16" aria-hidden="true">
            <path d="M3.5 8a4.5 4.5 0 1 0 1.4-3.3M3.5 2.5v2.6h2.6" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
          <svg v-else viewBox="0 0 16 16" aria-hidden="true"><path d="M5 3.2v9.6L12.6 8z" /></svg>
          <span>{{ primaryLabel }}</span>
        </button>
        <button
          type="button"
          class="player__reset"
          :disabled="!sheetReady && !playing"
          :aria-label="labels.reset"
          :title="labels.reset"
          @click="rewind"
        >
          <svg viewBox="0 0 16 16" aria-hidden="true"><rect x="4" y="4" width="8" height="8" rx="1.5" /></svg>
        </button>

        <div class="player__track" aria-hidden="true">
          <span
            v-for="(_, index) in copy.steps"
            :key="index"
            class="player__segment"
            :data-state="stepState(index)"
          >
            <span
              v-if="index === current"
              :key="`${generation}-${index}`"
              class="player__fill"
              :style="{ '--duration': `${LEAD_MS + HOLD_MS}ms` }"
            ></span>
          </span>
        </div>

        <span class="player__counter" aria-live="polite">{{ counter }}</span>
      </div>

      <section class="player__script" :aria-labelledby="`${feature}-steps`">
        <header class="player__script-head">
          <svg viewBox="0 0 16 16" aria-hidden="true">
            <path d="M2.5 4h7M2.5 8h7M2.5 12h4.5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" />
            <path d="M11.5 9.5v5l4-2.5z" />
          </svg>
          <p :id="`${feature}-steps`" class="player__script-title">{{ labels.steps }}</p>
          <span class="player__script-hint">{{ labels.stepsHint }}</span>
        </header>
      <ol class="player__steps">
        <li
          v-for="(step, index) in copy.steps"
          :key="step"
          class="player__step"
          :data-state="stepState(index)"
          :aria-current="index === current ? 'step' : undefined"
        >
          <span class="player__marker" aria-hidden="true">
            <svg v-if="stepState(index) === 'done'" viewBox="0 0 12 12">
              <path d="M2.5 6.2 5 8.6l4.6-5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" />
            </svg>
            <template v-else>{{ index + 1 }}</template>
          </span>
          <span class="player__text">
            {{ step }}
            <Transition name="player-tag">
              <span
                v-if="index === current && (phase === 'hold' || controlName)"
                :key="phase === 'hold' ? 'result' : 'target'"
                class="player__tag"
                :data-kind="phase === 'hold' ? 'result' : 'target'"
              >
                <template v-if="phase === 'hold'">{{ labels.result }}</template>
                <template v-else>{{ labels.target }} · {{ controlName }}</template>
              </span>
            </Transition>
          </span>
        </li>
      </ol>
      </section>

      <p v-if="playError" class="demo-hint is-error">{{ playError }}</p>
      <p class="demo-hint player__credit">
        {{ labels.credit[0] }}
        <a :href="isJa ? '/ja/cell/' : '/cell/'">formulon-cell</a>
        {{ labels.credit[1] }}
      </p>
    </div>
  </DemoFrame>
</template>

<style scoped>
.player {
  --pl-accent: var(--color-brand);
  --pl-track: color-mix(in srgb, var(--color-text-primary) 14%, transparent);
  --pl-edge: color-mix(in srgb, var(--pl-accent) 34%, var(--color-border-default));
  --pl-tint: color-mix(in srgb, var(--pl-accent) 8%, transparent);
  --pl-radius: var(--radius-sm, 6px);
  --pl-ease: cubic-bezier(0.32, 0.72, 0.24, 1);
  display: flex;
  flex-direction: column;
  scroll-margin: 5rem 0 1rem;
}

/* Stage: the sheet, with the pointer and spotlight drawn over it. */
.player__stage {
  position: relative;
}

.player__stage :deep(.demo-sheet__host) {
  border-bottom-left-radius: 0;
  border-bottom-right-radius: 0;
  transition: border-color 0.25s;
}

.player[data-playing='true'] .player__stage :deep(.demo-sheet__host) {
  border-color: var(--pl-edge);
}

.player__overlay {
  position: absolute;
  inset: 0;
  overflow: hidden;
  border-radius: var(--pl-radius) var(--pl-radius) 0 0;
  pointer-events: none;
}

.player[data-playing='true'] .player__overlay {
  pointer-events: auto;
  cursor: progress;
}

/* The spotlight dims the sheet around the control about to be used. */
.player__spot {
  position: absolute;
  top: 0;
  left: 0;
  border-radius: var(--pl-radius);
  box-shadow:
    0 0 0 2px var(--pl-accent),
    0 0 0 9999px rgb(10 14 22 / 0.26);
  opacity: 0;
  transition:
    opacity 0.3s,
    transform 0.45s var(--pl-ease),
    width 0.45s var(--pl-ease),
    height 0.45s var(--pl-ease);
}

.player__spot[data-on='true'] {
  opacity: 1;
}

.player__pointer {
  position: absolute;
  top: 0;
  left: 0;
  width: 20px;
  height: 22px;
  margin: -2px 0 0 -3px;
  opacity: 0;
  transition:
    transform var(--pl-travel, 0.7s) var(--pl-ease),
    opacity 0.25s;
}

.player__pointer[data-shown='true'] {
  opacity: 1;
}

.player__pointer svg {
  display: block;
  fill: #fff;
  stroke: #111;
  stroke-width: 1.3;
  filter: drop-shadow(0 2px 3px rgb(0 0 0 / 0.35));
  transform-origin: 3px 2px;
  transition: transform 0.12s;
}

.player__pointer[data-pressing='true'] svg {
  transform: scale(0.86);
}

.player__ripple {
  position: absolute;
  top: 2px;
  left: 3px;
  width: 34px;
  height: 34px;
  margin: -17px 0 0 -17px;
  border: 2px solid var(--pl-accent);
  border-radius: 50%;
  opacity: 0;
  transform: scale(0.3);
}

.player__pointer[data-pressing='true'] .player__ripple {
  animation: player-ripple 0.55s ease-out;
}

@keyframes player-ripple {
  from {
    opacity: 0.9;
    transform: scale(0.3);
  }
  to {
    opacity: 0;
    transform: scale(1.4);
  }
}

/* Bar: fused to the sheet's lower edge like a player's controls. */
.player__bar {
  display: flex;
  align-items: center;
  gap: 0.9rem;
  min-height: 3rem;
  padding: 0.55rem 0.9rem 0.55rem 0.6rem;
  border: 1px solid var(--vp-c-divider);
  border-top: 0;
  border-radius: 0 0 var(--pl-radius) var(--pl-radius);
  background: var(--color-bg-secondary, var(--vp-c-bg-soft));
  transition: border-color 0.25s;
}

.player[data-playing='true'] .player__bar {
  border-color: var(--pl-edge);
}

.player__button {
  display: inline-flex;
  flex: none;
  align-items: center;
  gap: 0.4rem;
  height: 1.95rem;
  padding: 0 0.85rem 0 0.7rem;
  border: 1px solid var(--pl-accent);
  border-radius: 999px;
  background: var(--pl-accent);
  color: var(--color-bg-primary);
  font-size: var(--demo-fs-body);
  font-weight: 600;
  cursor: pointer;
  transition:
    background-color 0.15s,
    color 0.15s;
}

.player__button svg {
  width: 0.85rem;
  height: 0.85rem;
  fill: currentColor;
}

.player__button[data-mode='pause'] {
  background: transparent;
  color: var(--pl-accent);
}

/* Stop: back to the seeded sheet, the way a player's ■ returns to the start. */
.player__reset {
  display: inline-grid;
  flex: none;
  place-items: center;
  width: 1.95rem;
  height: 1.95rem;
  margin-left: -0.45rem;
  border: 1px solid var(--color-border-strong);
  border-radius: 50%;
  background: transparent;
  color: var(--color-text-secondary);
  cursor: pointer;
  transition:
    border-color 0.15s,
    color 0.15s;
}

.player__reset svg {
  width: 0.8rem;
  height: 0.8rem;
  fill: currentColor;
}

.player__reset:hover:not(:disabled) {
  border-color: var(--pl-accent);
  color: var(--pl-accent);
}

.player__reset:disabled {
  opacity: 0.45;
  cursor: default;
}

.player__reset:focus-visible {
  outline: 2px solid var(--pl-accent);
  outline-offset: 2px;
}

.player[data-paused='true'] .player__fill {
  animation-play-state: paused;
}

.player__button:disabled {
  opacity: 0.45;
  cursor: default;
}

.player__button:focus-visible {
  outline: 2px solid var(--pl-accent);
  outline-offset: 2px;
}

/* One segment per step; the current one fills over its lead and hold. */
.player__track {
  display: flex;
  flex: 1 1 auto;
  gap: 4px;
  min-width: 0;
}

.player__segment {
  position: relative;
  flex: 1 1 0;
  height: 5px;
  overflow: hidden;
  border-radius: 999px;
  background: var(--pl-track);
}

.player__segment[data-state='done'] {
  background: var(--pl-accent);
}

.player__fill {
  position: absolute;
  inset: 0;
  border-radius: inherit;
  background: var(--pl-accent);
  transform-origin: left;
  animation: player-fill var(--duration) linear forwards;
}

@keyframes player-fill {
  from {
    transform: scaleX(0);
  }
  to {
    transform: scaleX(1);
  }
}

.player__counter {
  flex: none;
  color: var(--color-text-tertiary);
  font-size: var(--demo-fs-hint);
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}

.player[data-playing='true'] .player__counter {
  color: var(--color-text-primary);
  font-family: var(--font-mono);
  font-weight: 600;
}

/* Steps: the one narration; the current step is a tinted card. */
/* Script: the steps as a callout of their own, apart from the page prose. */
.player__script {
  margin-top: 0.85rem;
  padding: 0.7rem 0.6rem 0.6rem;
  border: 1px solid color-mix(in srgb, var(--pl-accent) 28%, var(--color-border-default));
  border-radius: calc(var(--pl-radius) + 6px);
  background: color-mix(in srgb, var(--pl-accent) 7%, var(--color-bg-primary));
}

.player__script-head {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 0.25rem 0.5rem;
  padding: 0 0.6rem 0.45rem;
}

.player__script-head svg {
  flex: none;
  width: 1rem;
  height: 1rem;
  fill: var(--pl-accent);
  color: var(--pl-accent);
}

.player__script-title {
  margin: 0;
  color: var(--pl-accent);
  font-size: var(--demo-fs-body);
  font-weight: 700;
  line-height: 1.4;
  letter-spacing: 0;
}

.player__script-hint {
  margin-left: auto;
  color: var(--color-text-tertiary);
  font-size: var(--demo-fs-hint);
}

.player[data-playing='true'] .player__script-hint {
  visibility: hidden;
}

.player__steps {
  display: flex;
  flex-direction: column;
  gap: 0.2rem;
  margin: 0;
  padding: 0;
  list-style: none;
  font-size: var(--demo-fs-body);
}

/* VitePress sizes list items for prose; here they sit in the demo's type scale. */
.player__step {
  display: grid;
  grid-template-columns: 1.4rem 1fr;
  align-items: start;
  gap: 0.6rem;
  margin: 0;
  padding: 0.45rem 0.6rem;
  border: 1px solid transparent;
  border-radius: calc(var(--pl-radius) + 2px);
  font-size: inherit;
  line-height: 1.6;
  color: var(--color-text-secondary);
  transition:
    background-color 0.25s,
    border-color 0.25s,
    color 0.25s;
}

.player__step[data-state='current'] {
  border-color: var(--pl-edge);
  background: var(--color-bg-primary);
  box-shadow: 0 1px 3px rgb(0 0 0 / 0.06);
  color: var(--color-text-primary);
}

.player__step[data-state='done'] {
  color: var(--color-text-tertiary);
}

.player__marker {
  display: inline-grid;
  place-items: center;
  width: 1.4rem;
  height: 1.4rem;
  margin-top: 0.08rem;
  border: 1px solid var(--color-border-strong);
  border-radius: 50%;
  font-size: var(--demo-fs-label);
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  color: var(--color-text-tertiary);
  transition:
    background-color 0.25s,
    border-color 0.25s,
    color 0.25s;
}

.player__marker svg {
  width: 0.75rem;
  height: 0.75rem;
}

.player__step[data-state='current'] .player__marker {
  border-color: var(--pl-accent);
  background: var(--pl-accent);
  color: var(--color-bg-primary);
}

.player__step[data-state='done'] .player__marker {
  border-color: var(--pl-edge);
  color: var(--pl-accent);
}

.player__text {
  min-width: 0;
}

.player__tag {
  display: inline-flex;
  align-items: center;
  margin-left: 0.5rem;
  padding: 0 0.5rem;
  border: 1px solid var(--pl-edge);
  border-radius: 999px;
  background: var(--color-bg-primary);
  color: var(--pl-accent);
  font-size: var(--demo-fs-label);
  font-weight: 600;
  line-height: 1.5rem;
  vertical-align: 0.1em;
  white-space: nowrap;
}

.player__tag[data-kind='result'] {
  border-color: var(--pl-accent);
  background: var(--pl-accent);
  color: var(--color-bg-primary);
}

.player-tag-enter-active {
  transition:
    opacity 0.25s,
    transform 0.25s var(--pl-ease);
}

.player-tag-enter-from {
  opacity: 0;
  transform: translateY(3px);
}

.player__credit {
  margin-top: 0.5rem;
}

@media (max-width: 560px) {
  .player__button span,
  .player__script-hint {
    display: none;
  }

  .player__button {
    padding: 0 0.55rem;
  }
}

@media (prefers-reduced-motion: reduce) {
  .player__fill {
    animation: none;
    transform: scaleX(1);
    opacity: 0.6;
  }

  .player__pointer,
  .player__spot {
    transition: opacity 0.2s;
  }

  .player__pointer[data-pressing='true'] .player__ripple {
    animation: none;
  }

  .player-tag-enter-active,
  .player__step,
  .player__marker {
    transition: none;
  }
}
</style>
