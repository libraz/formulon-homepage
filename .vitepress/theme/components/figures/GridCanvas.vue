<script setup lang="ts">
/**
 * Draws one laid-out grid scene: per panel the caption, the column and row
 * headers, the toned regions, the cell rules, the cell marks and the key.
 *
 * Geometry arrives finished from gridLayout.ts; presentation is the shared
 * `.fx-*` vocabulary from styles/figures.css. Regions are painted under the
 * rules so a region reads as a tint on the cells, not a cover over them.
 */
import type { GridScene, GridTone } from './gridLayout'

const props = defineProps<{ scene: GridScene }>()

const BLOCK_CLASS: Record<GridTone, string> = {
  card: 'fx-block',
  alt: 'fx-block fx-block--2',
  outline: 'fx-block--outline'
}
</script>

<template>
  <g
    v-for="(panel, p) in props.scene.panels"
    :key="`panel-${p}`"
    :transform="`translate(${panel.x} ${panel.y})`"
  >
    <text v-if="panel.title" class="fx-lbl" x="0" :y="panel.titleY">{{ panel.title }}</text>
    <text
      v-for="col in panel.columns"
      :key="`col-${col.text}`"
      class="fx-tick"
      :x="col.x"
      :y="panel.gridY - 4"
      text-anchor="middle"
    >
      {{ col.text }}
    </text>
    <text
      v-for="row in panel.rows"
      :key="`row-${row.text}`"
      class="fx-tick"
      :x="panel.gridX - 6"
      :y="row.y"
      text-anchor="end"
    >
      {{ row.text }}
    </text>
    <rect
      v-for="(region, i) in panel.regions"
      :key="`region-${i}`"
      :class="BLOCK_CLASS[region.tone]"
      :x="region.x"
      :y="region.y"
      :width="region.w"
      :height="region.h"
      rx="2"
    />
    <path class="fx-grid" :d="panel.rules" />
    <text
      v-for="(mark, i) in panel.marks"
      :key="`mark-${i}`"
      class="fx-value"
      :x="mark.x"
      :y="mark.y"
      text-anchor="middle"
    >
      {{ mark.text }}
    </text>
    <g v-for="(entry, i) in panel.key" :key="`key-${i}`">
      <rect :class="BLOCK_CLASS[entry.tone]" x="0" :y="entry.y" width="10" height="10" rx="2" />
      <text v-for="(line, k) in entry.lines" :key="`kl-${k}`" class="fx-s" x="16" :y="line.y">
        {{ line.text }}
      </text>
    </g>
  </g>
</template>
