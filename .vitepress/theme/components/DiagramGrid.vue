<script setup lang="ts">
/**
 * DiagramGrid — a small cell grid with column and row headers, toned
 * rectangular regions named by A1 range, and optional text in single cells.
 *
 * Each region is listed in a key under its grid, so the label never has to fit
 * inside the region. Regions are painted in the order given, so a later region
 * sits on top of an earlier one that it overlaps. The grid is the smallest one
 * that holds every range and mark, starting at A1. Give `panels` to show
 * several grids side by side (they share one size and stack on a phone-width
 * column); a figure with one grid passes `regions` and `marks` directly.
 *
 * Usage:
 *   <DiagramGrid :regions="[
 *     { range: 'D2:D6', label: 'D2:D6: the spill range', tone: 'card' },
 *     { range: 'D2', label: 'D2: the anchor', tone: 'alt' }
 *   ]" :marks="[{ cell: 'D2', text: '1' }]" caption="The anchor owns D2:D6." />
 *
 * Layout lives in figures/gridLayout.ts; presentation in the `.fx-*` classes of
 * styles/figures.css, which track the site's light/dark toggle.
 */
import { computed } from 'vue'
import FigureFrame from './FigureFrame.vue'
import { RENDER_SCALE } from './figures/diagramGeometry'
import GridCanvas from './figures/GridCanvas.vue'
import {
  type GridMark,
  type GridPanel,
  type GridRegion,
  layoutGridNarrow,
  layoutGridWide,
  needsNarrow
} from './figures/gridLayout'

const props = defineProps<{
  /** The regions of a single-grid figure. Ignored when `panels` is given. */
  regions?: GridRegion[]
  /** Text printed in single cells of a single-grid figure. */
  marks?: GridMark[]
  /** Several grids side by side; each carries its own title, regions and marks. */
  panels?: GridPanel[]
  /** Accessible label for the whole diagram. Defaults to the region labels. */
  label?: string
  /** One line under the drawing: the invariant the geometry cannot state. */
  caption?: string
}>()

const grids = computed<GridPanel[]>(
  () => props.panels ?? [{ regions: props.regions ?? [], marks: props.marks }]
)

const ariaLabel = computed(
  () =>
    props.label ??
    grids.value
      .map(
        (panel) =>
          (panel.title ? `${panel.title}: ` : '') + panel.regions.map((r) => r.label).join(', ')
      )
      .join(' / ')
)

const wide = computed(() => layoutGridWide(grids.value))
const narrow = computed(() => layoutGridNarrow(grids.value))
const alt = computed(() => (needsNarrow(wide.value, grids.value) ? narrow.value : null))
</script>

<template>
  <FigureFrame
    :view-box="`0 0 ${wide.width} ${wide.height}`"
    :width="Math.round(wide.width * RENDER_SCALE)"
    :aria-label="ariaLabel"
    :caption="props.caption"
    :alt-view-box="alt ? `0 0 ${alt.width} ${alt.height}` : undefined"
    :alt-width="alt ? Math.round(alt.width * RENDER_SCALE) : undefined"
  >
    <GridCanvas :scene="wide" />
    <template v-if="alt" #alt>
      <GridCanvas :scene="alt" />
    </template>
  </FigureFrame>
</template>
