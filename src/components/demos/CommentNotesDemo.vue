<script setup lang="ts">
/**
 * CommentNotesDemo — a classic note set with `setComment`, shown or hidden with
 * `setCommentVisible`, and read back with `getComment` / `getCommentVisible`.
 *
 * Readouts come from the engine after each call, so they show what the sheet
 * holds rather than what was requested.
 */
import type { SpreadsheetInstance, Workbook } from '@libraz/formulon-cell'
import { useData } from 'vitepress'
import { computed, onBeforeUnmount, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import DemoSheet from './DemoSheet.vue'
import { type Engine, errorText, getEngine } from './engine'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

/** The cell carrying the note, as the 0-based row and column `setComment` takes. */
const NOTE_ROW = 1
const NOTE_COL = 1
const NOTE_CELL = 'B2'
const NOTE = { text: 'Includes the late invoice.', author: 'Finance' }

interface Snapshot {
  comment: string
  visible: string
}

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const snapshot = ref<Snapshot | null>(null)
const visible = ref<boolean | null>(null)
const lastCall = ref('')
const callError = ref('')

let engine: Engine | null = null
let instance: SpreadsheetInstance | null = null
let unsubscribe: (() => void) | null = null

const copy = computed(() =>
  isJa.value
    ? {
        title: 'セルのメモ',
        description: `${NOTE_CELL} にメモを setComment で付けています。setCommentVisible で、ホバーなしで表示するか、ホバーしたときだけ表示するかを切り替えます。`,
        shown: '表示',
        hover: 'ホバーで表示',
        mode: 'メモの表示',
        call: '直前の呼び出し',
        none: 'まだありません',
        refused: 'エンジンが操作を拒否しました:',
        sheetHint: `${NOTE_CELL} にマウスを重ねると、ホバーで表示のときはメモが開きます。`
      }
    : {
        title: 'Cell notes',
        description: `${NOTE_CELL} carries a note set with setComment. setCommentVisible switches it between shown without hovering and shown on hover.`,
        shown: 'Shown',
        hover: 'On hover',
        mode: 'Note display',
        call: 'Last call',
        none: 'none yet',
        refused: 'The engine refused the call:',
        sheetHint: `Hover ${NOTE_CELL} while the note is on hover to open it.`
      }
)

const seed = (wb: Workbook) => {
  const ws = wb.sheet(0)
  ws.setValue('A1', 'Item')
  ws.setValue('B1', 'Amount')
  ws.setValue('A2', 'Freight')
  ws.setValue('B2', 1280)
  ws.setValue('A3', 'Handling')
  ws.setValue('B3', 340)
  ws.setColumnWidth('A:B', 14)
  ws.setComment(NOTE_ROW, NOTE_COL, NOTE)
  ws.setCommentVisible(NOTE_ROW, NOTE_COL, true)
}

const read = (mounted: SpreadsheetInstance): Snapshot => {
  const ws = mounted.workbook.sheet(0)
  const note = ws.getComment(NOTE_ROW, NOTE_COL)
  const shown = ws.getCommentVisible(NOTE_ROW, NOTE_COL)
  visible.value = shown
  return {
    comment: note ? JSON.stringify({ text: note.text, author: note.author }) : 'null',
    visible: String(shown)
  }
}

const refresh = () => {
  if (instance) snapshot.value = read(instance)
}

const setVisible = (next: boolean) => {
  if (!engine || !instance) return
  lastCall.value = `setCommentVisible(${NOTE_ROW}, ${NOTE_COL}, ${next})`
  callError.value = ''
  try {
    instance.workbook.sheet(0).setCommentVisible(NOTE_ROW, NOTE_COL, next)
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
  visible.value = null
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
    :reserve="460"
    @run="start"
    @reset="reset"
  >
    <DemoSheet :seed="seed" :height="200" :hint="copy.sheetHint" @ready="onSheetReady" />

    <div class="demo-row">
      <span class="demo-hint">{{ copy.mode }}</span>
      <div class="demo-segment" role="group" :aria-label="copy.mode">
        <button
          type="button"
          class="demo-segment__item"
          :class="{ 'is-active': visible === true }"
          :aria-pressed="visible === true"
          data-testid="show"
          :disabled="!snapshot"
          @click="setVisible(true)"
        >
          {{ copy.shown }}
        </button>
        <button
          type="button"
          class="demo-segment__item"
          :class="{ 'is-active': visible === false }"
          :aria-pressed="visible === false"
          data-testid="hover"
          :disabled="!snapshot"
          @click="setVisible(false)"
        >
          {{ copy.hover }}
        </button>
      </div>
    </div>

    <p v-if="callError" class="demo-hint is-error" data-testid="call-error">
      {{ copy.refused }} {{ callError }}
    </p>

    <dl v-if="snapshot" class="demo-result">
      <div>
        <dt>getComment({{ NOTE_ROW }}, {{ NOTE_COL }})</dt>
        <dd class="is-formula" data-testid="comment">{{ snapshot.comment }}</dd>
      </div>
      <div>
        <dt>getCommentVisible({{ NOTE_ROW }}, {{ NOTE_COL }})</dt>
        <dd class="is-formula" data-testid="visible">{{ snapshot.visible }}</dd>
      </div>
      <div>
        <dt>{{ copy.call }}</dt>
        <dd class="is-formula" data-testid="last-call">{{ lastCall || copy.none }}</dd>
      </div>
    </dl>
  </DemoFrame>
</template>

<style scoped>
.demo-frame .demo-result dt {
  letter-spacing: 0;
  text-transform: none;
}
</style>
