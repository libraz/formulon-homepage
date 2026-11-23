<script setup lang="ts">
import type { Workbook } from '@libraz/formulon-cell'
/**
 * SheetFigure — a read-only formulon-cell sheet standing in for a figure.
 *
 * Each figure is a file under ./sheetFigures that default-exports a
 * SheetFigure; `figure` is that file's name. The reader selects a cell to see
 * its formula in the formula bar.
 */
import { useData } from 'vitepress'
import { computed, ref } from 'vue'
import DemoFrame from './DemoFrame.vue'
import DemoSheet from './DemoSheet.vue'
import { getEngine } from './engine'
import type { SheetFigure } from './sheetFigures/types'

const props = defineProps<{ figure: string }>()

// Room for the formula bar and hint lines around the grid.
const CHROME_PX = 110

const figures = import.meta.glob<SheetFigure>(
  ['./sheetFigures/*.ts', '!./sheetFigures/types.ts', '!./sheetFigures/*.test.ts'],
  { eager: true, import: 'default' }
)

const entry = computed(() => {
  const found = figures[`./sheetFigures/${props.figure}.ts`]
  if (!found) throw new Error(`Unknown sheet figure: ${props.figure}`)
  return found
})

const { lang } = useData()
const copy = computed(() => entry.value.copy[lang.value === 'ja' ? 'ja' : 'en'])
const height = computed(() => entry.value.height ?? 200)
// A new function per language remounts the sheet, so its own text follows the page.
const seed = computed(() => {
  const pageLang = lang.value === 'ja' ? 'ja' : 'en'
  const figure = entry.value
  return (wb: Workbook) => figure.seed(wb, pageLang)
})

const state = ref<'idle' | 'loading' | 'ready' | 'error'>('idle')
const failure = ref('')
const version = ref('')
const generation = ref(0)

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
    :reserve="height + CHROME_PX"
    @run="start"
    @reset="reset"
  >
    <DemoSheet
      :key="generation"
      read-only
      :seed="seed"
      :height="height"
      :hint="copy.hint"
    />
  </DemoFrame>
</template>
