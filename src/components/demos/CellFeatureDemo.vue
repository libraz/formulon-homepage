<script setup lang="ts">
/**
 * CellFeatureDemo — one workbook feature, tried in an embedded formulon-cell
 * sheet with the ribbon, the way a reader would use it in Excel.
 *
 * Each feature is a file under ./cellFeatures that default-exports a
 * CellFeatureScenario; `feature` is that file's name.
 */
import type { SpreadsheetInstance } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import type { CellFeatureScenario } from './cellFeatures/types'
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
        stop: '停止',
        replay: 'もう一度',
        steps: '手順',
        idle: (total: number) => `${total} つの手順をこのシートで実行します`,
        done: '再生が終わりました。シートはそのまま操作できます。',
        credit: ['このシートの UI は', 'を使用しています。']
      }
    : {
        play: 'Play',
        stop: 'Stop',
        replay: 'Replay',
        steps: 'Steps',
        idle: (total: number) => `Runs ${total} steps in this sheet`,
        done: 'Playback finished. The sheet stays editable.',
        credit: ['Spreadsheet UI powered by', '']
      }
)

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const generation = ref(0)

// Each step is announced before it runs, then held so its result can be seen.
const LEAD_MS = 1300
const HOLD_MS = 2600

type Phase = 'lead' | 'run' | 'hold'

let instance: SpreadsheetInstance | null = null
const sheetReady = ref(false)
/** Index of the step being played, -1 when idle. */
const current = ref(-1)
const phase = ref<Phase>('lead')
const played = ref(false)
const playError = ref('')
// Stop, reset or unmount bumps this, so a running loop stops at its next await.
let playToken = 0
let pendingReady: (() => void) | null = null
const root = ref<HTMLElement | null>(null)

const playing = computed(() => current.value >= 0)
const total = computed(() => copy.value.steps.length)
const status = computed(() =>
  played.value && !playing.value ? labels.value.done : labels.value.idle(total.value)
)

const stepState = (index: number) => {
  if (index === current.value) return 'current'
  if (playing.value ? index < current.value : played.value) return 'done'
  return 'upcoming'
}

const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

const onSheetReady = (mounted: SpreadsheetInstance) => {
  instance = mounted
  sheetReady.value = true
  pendingReady?.()
  pendingReady = null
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
  const ctx = { instance, wb: instance.workbook }
  for (const [index, action] of scenario.value.play.entries()) {
    current.value = index
    phase.value = 'lead'
    await wait(LEAD_MS)
    if (mine !== playToken) return
    phase.value = 'run'
    try {
      await action(ctx)
    } catch (error) {
      playError.value = String(error)
      break
    }
    phase.value = 'hold'
    await wait(HOLD_MS)
    if (mine !== playToken) return
  }
  current.value = -1
  played.value = true
}

const stop = () => {
  playToken += 1
  current.value = -1
  played.value = true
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

const reset = () => {
  playToken += 1
  current.value = -1
  played.value = false
  sheetReady.value = false
  instance = null
  state.value = 'idle'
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
    @run="start"
    @reset="reset"
  >
    <div
      ref="root"
      class="player"
      :data-playing="playing"
      :data-phase="playing ? phase : undefined"
    >
      <div class="player__stage">
        <DemoSheet
          :key="generation"
          bare
          :seed="scenario.seed"
          :ribbon-tab="scenario.tab"
          :height="(scenario.height ?? 300) + RIBBON_PX"
          @ready="onSheetReady"
        />
      </div>

      <div class="player__bar">
        <button
          v-if="playing"
          type="button"
          class="player__button is-stop"
          :aria-label="labels.stop"
          @click="stop"
        >
          <svg viewBox="0 0 16 16" aria-hidden="true"><rect x="4" y="4" width="8" height="8" rx="1" /></svg>
          <span>{{ labels.stop }}</span>
        </button>
        <button
          v-else
          type="button"
          class="player__button"
          :disabled="!sheetReady"
          :aria-label="played ? labels.replay : labels.play"
          @click="play"
        >
          <svg v-if="played" viewBox="0 0 16 16" aria-hidden="true">
            <path d="M3.5 8a4.5 4.5 0 1 0 1.4-3.3M3.5 2.5v2.6h2.6" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
          <svg v-else viewBox="0 0 16 16" aria-hidden="true"><path d="M5 3.2v9.6L12.6 8z" /></svg>
          <span>{{ played ? labels.replay : labels.play }}</span>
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

        <div class="player__caption" aria-live="polite">
          <Transition name="player-caption" mode="out-in">
            <p v-if="playing" :key="current" class="player__line">
              <span class="player__step">{{ current + 1 }}/{{ total }}</span>
              <span>{{ copy.steps[current] }}</span>
            </p>
            <p v-else key="status" class="player__line is-status">{{ status }}</p>
          </Transition>
        </div>
      </div>

      <ol class="player__chapters" :aria-label="labels.steps">
        <li
          v-for="(step, index) in copy.steps"
          :key="step"
          class="player__chapter"
          :data-state="stepState(index)"
          :aria-current="index === current ? 'step' : undefined"
        >
          <span class="player__marker" aria-hidden="true">
            <template v-if="stepState(index) === 'done'">✓</template>
            <template v-else>{{ index + 1 }}</template>
          </span>
          <span>{{ step }}</span>
        </li>
      </ol>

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
  --pl-track: color-mix(in srgb, var(--color-text-primary) 18%, transparent);
  --pl-edge: color-mix(in srgb, var(--pl-accent) 30%, var(--color-border-default));
  --pl-radius: var(--radius-sm, 6px);
  display: flex;
  flex-direction: column;
  scroll-margin: 5rem 0 1rem;
}

/* Stage: the sheet, with the narration laid over its lower edge. */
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

/* Bar: fused to the sheet's lower edge like a player's controls. */
.player__bar {
  position: relative;
  display: flex;
  align-items: center;
  gap: 0.85rem;
  min-height: 3.1rem;
  padding: 0.6rem 0.75rem 0.5rem 0.6rem;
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
  height: 1.9rem;
  padding: 0 0.8rem 0 0.65rem;
  border: 1px solid var(--pl-accent);
  border-radius: 999px;
  background: var(--pl-accent);
  color: var(--color-bg-primary);
  font-size: var(--demo-fs-body);
  font-weight: 600;
  cursor: pointer;
}

.player__button svg {
  width: 0.85rem;
  height: 0.85rem;
  fill: currentColor;
}

.player__button.is-stop {
  background: transparent;
  color: var(--pl-accent);
}

.player__button:disabled {
  opacity: 0.45;
  cursor: default;
}

.player__button:focus-visible {
  outline: 2px solid var(--pl-accent);
  outline-offset: 2px;
}

/* Progress runs along the bar's top edge, one segment per step. */
.player__track {
  position: absolute;
  inset: 0 0 auto;
  display: flex;
  gap: 3px;
}

.player__segment {
  position: relative;
  flex: 1 1 0;
  height: 4px;
  overflow: hidden;
  background: var(--pl-track);
}

.player__segment[data-state='done'] {
  background: var(--pl-accent);
}

.player__fill {
  position: absolute;
  inset: 0;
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

.player__caption {
  flex: 1 1 auto;
  min-width: 0;
}

.player__line {
  display: flex;
  align-items: baseline;
  gap: 0.6rem;
  margin: 0;
  color: var(--color-text-primary);
  font-size: var(--demo-fs-body);
  font-weight: 600;
  line-height: 1.5;
}

.player__line.is-status {
  color: var(--color-text-tertiary);
  font-size: var(--demo-fs-hint);
  font-weight: 400;
}

.player__step {
  flex: none;
  font-family: var(--font-mono);
  font-size: var(--demo-fs-hint);
  font-variant-numeric: tabular-nums;
  color: var(--pl-accent);
}

/* The narration only moves between steps, never while one runs. */
.player-caption-enter-active,
.player-caption-leave-active {
  transition:
    opacity 0.2s,
    transform 0.2s;
}

.player-caption-enter-from {
  opacity: 0;
  transform: translateY(4px);
}

.player-caption-leave-to {
  opacity: 0;
  transform: translateY(-4px);
}

/* Chapters: the full step text, secondary to the caption while playing. */
.player__chapters {
  display: flex;
  flex-direction: column;
  gap: 0.15rem;
  margin: 0.75rem 0 0;
  padding: 0;
  list-style: none;
  font-size: var(--demo-fs-body);
}

/* VitePress sizes list items for prose; here they sit in the demo's type scale. */
.player__chapter {
  display: grid;
  grid-template-columns: 1.35rem 1fr;
  align-items: start;
  gap: 0.55rem;
  margin: 0;
  padding: 0.3rem 0.1rem;
  font-size: inherit;
  line-height: 1.55;
  color: var(--color-text-secondary);
  transition: color 0.2s;
}

.player__marker {
  display: inline-grid;
  place-items: center;
  width: 1.35rem;
  height: 1.35rem;
  margin-top: 0.05rem;
  border: 1px solid var(--color-border-strong);
  border-radius: 50%;
  font-size: var(--demo-fs-label);
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  color: var(--color-text-tertiary);
  transition:
    background-color 0.2s,
    border-color 0.2s,
    color 0.2s;
}

.player__chapter[data-state='current'] {
  color: var(--color-text-primary);
  font-weight: 600;
}

.player__chapter[data-state='current'] .player__marker {
  border-color: var(--pl-accent);
  background: var(--pl-accent);
  color: var(--color-bg-primary);
}

.player__chapter[data-state='done'] {
  color: var(--color-text-tertiary);
}

.player__chapter[data-state='done'] .player__marker {
  border-color: var(--pl-edge);
  color: var(--pl-accent);
}

.player__credit {
  margin-top: 0.5rem;
}

@media (max-width: 560px) {
  .player__button span {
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

  .player-caption-enter-active,
  .player-caption-leave-active,
  .player__chapter,
  .player__marker {
    transition: none;
  }
}
</style>
