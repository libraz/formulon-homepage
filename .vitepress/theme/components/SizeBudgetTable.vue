<script setup lang="ts">
// The budget table on /development/size-budgets, rendered from `@/data/facts`
// so the English and Japanese pages cannot drift apart from each other or from
// the ceilings the core repo actually enforces.
//
// The numbers come from the data; the wording stays on the page. `pattern`
// takes `{soft}` and `{hard}` placeholders and `shippedPattern` takes
// `{serial}` and `{threads}`, so each locale keeps its own word order.
import { formatKiB, formatMiB, WASM_SHIPPED_SIZE, WASM_SIZE_BUDGET } from '@/data/facts'

const props = defineProps<{
  /** Column headers. */
  target: string
  budget: string
  shipped: string
  /** Row labels. */
  uncompressed: string
  brotli: string
  /** e.g. `{soft} soft target, {hard} hard ceiling` */
  pattern: string
  /** e.g. `{serial} single-thread, {threads} pthread` */
  shippedPattern: string
}>()

const fill = (soft: string, hard: string) =>
  props.pattern.replace('{soft}', soft).replace('{hard}', hard)

const fillShipped = (serial: string, threads: string) =>
  props.shippedPattern.replace('{serial}', serial).replace('{threads}', threads)

const rows = [
  {
    label: () => props.uncompressed,
    budget: () =>
      fill(
        formatMiB(WASM_SIZE_BUDGET.uncompressed.softBytes),
        formatMiB(WASM_SIZE_BUDGET.uncompressed.hardBytes)
      ),
    shipped: () =>
      fillShipped(
        formatMiB(WASM_SHIPPED_SIZE.serial.bytes),
        formatMiB(WASM_SHIPPED_SIZE.threads.bytes)
      )
  },
  {
    label: () => props.brotli,
    budget: () =>
      fill(
        formatKiB(WASM_SIZE_BUDGET.brotli.softBytes),
        formatKiB(WASM_SIZE_BUDGET.brotli.hardBytes)
      ),
    shipped: () =>
      fillShipped(
        formatKiB(WASM_SHIPPED_SIZE.serial.brotliBytes),
        formatKiB(WASM_SHIPPED_SIZE.threads.brotliBytes)
      )
  }
]
</script>

<template>
  <table>
    <thead>
      <tr>
        <th>{{ target }}</th>
        <th>{{ budget }}</th>
        <th>{{ shipped }}</th>
      </tr>
    </thead>
    <tbody>
      <tr v-for="(row, i) in rows" :key="i">
        <td>{{ row.label() }}</td>
        <td>{{ row.budget() }}</td>
        <td>{{ row.shipped() }}</td>
      </tr>
    </tbody>
  </table>
</template>
