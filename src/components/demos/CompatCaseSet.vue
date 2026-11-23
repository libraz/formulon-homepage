<script setup lang="ts">
/**
 * CompatCaseSet — every compatibility case as one static table, with a CSV
 * download, so a reader can run the same cases in another application.
 *
 * Rows come from the COMPAT_CASES the live demos run; the Excel column comes
 * from `compat-cases.json`, the captures of each measured profile generated
 * by `scripts/gen-compat-cases.mjs`.
 */
import { useData } from 'vitepress'
import { computed, ref, watch } from 'vue'
import captures from '../../data/compat-cases.json'
import { COMPAT_CASES, type CompatCase, type CompatGroup, caseKey } from './compatCases'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

const GROUP_LABELS: Record<CompatGroup, { en: string; ja: string }> = {
  float: { en: 'Numbers', ja: '数値' },
  dates: { en: 'Dates', ja: '日付' },
  coercion: { en: 'Coercion and errors', ja: '型変換とエラー' },
  text: { en: 'Text', ja: '文字列' },
  spill: { en: 'Lookups and spills', ja: '検索とスピル' }
}

const VALUES: Record<string, Record<string, string>> = captures.values
const PROFILES: string[] = captures.profiles

/** The same locale measured on the other host, where both exist. */
const counterpart = (profile: string) => {
  const other = profile.startsWith('mac-')
    ? profile.replace(/^mac-/, 'win-')
    : profile.replace(/^win-/, 'mac-')
  return PROFILES.includes(other) ? other : null
}

const profile = ref(isJa.value ? 'mac-365-ja_JP' : 'mac-365-en_US')
watch(isJa, (ja) => {
  profile.value = ja ? 'mac-365-ja_JP' : 'mac-365-en_US'
})

interface Row {
  key: string
  group: CompatGroup
  formula: string
  seed: string
  excel: string | null
  plausible: string | null
  otherHost: { profile: string; value: string } | null
}

interface Section {
  group: CompatGroup
  area: string
  rows: Row[]
}

const seedText = (item: CompatCase) =>
  (item.cells ?? [])
    .map(([address, input]) => `${address}: ${input === '' ? '""(text)' : input}`)
    .join(', ')

/** One row per formula and seed: a Mac and a Windows item of the same case collapse. */
function buildRows(group: CompatGroup, selected: string): Row[] {
  const byKey = new Map<string, CompatCase[]>()
  for (const item of COMPAT_CASES[group]) {
    const key = caseKey(item)
    byKey.set(key, [...(byKey.get(key) ?? []), item])
  }
  return [...byKey].map(([key, items]) => {
    const excel = VALUES[key]?.[selected] ?? null
    // A plausible answer was written against its item's own profile; it still
    // contrasts only where the selected Excel gives that profile's answer.
    const plausible = items
      .filter((item) => VALUES[key]?.[item.profile] === excel)
      .map((item) => item.plausible)
      .find((value) => value !== undefined && value !== excel)
    const other = counterpart(selected)
    const otherValue = other ? VALUES[key]?.[other] : undefined
    return {
      key,
      group,
      formula: items[0].formula,
      seed: seedText(items[0]),
      excel,
      plausible: excel === null ? null : (plausible ?? null),
      otherHost:
        other && otherValue !== undefined && excel !== null && otherValue !== excel
          ? { profile: other, value: otherValue }
          : null
    }
  })
}

const sections = computed<Section[]>(() =>
  (Object.keys(COMPAT_CASES) as CompatGroup[]).map((group) => ({
    group,
    area: GROUP_LABELS[group][isJa.value ? 'ja' : 'en'],
    rows: buildRows(group, profile.value)
  }))
)

const rows = computed<Row[]>(() => sections.value.flatMap((section) => section.rows))
const captured = computed(() => rows.value.filter((row) => row.excel !== null))

const copy = computed(() =>
  isJa.value
    ? {
        profile: 'プロファイル',
        formula: '数式（Z1）',
        cells: '入力するセル',
        excel: 'Excel',
        plausible: 'ありがちな答え',
        missing: '未取得',
        download: 'CSV をダウンロード',
        count: (n: number, total: number) => `${total} 件中 ${n} 件を取得済み`
      }
    : {
        profile: 'Profile',
        formula: 'Formula (Z1)',
        cells: 'Cells to enter',
        excel: 'Excel',
        plausible: 'Plausible answer',
        missing: 'not captured',
        download: 'Download CSV',
        count: (n: number, total: number) => `${n} of ${total} cases captured`
      }
)

const csvField = (value: string) => `"${value.replace(/"/g, '""')}"`

const csvHref = computed(() => {
  const header = ['area', 'profile', 'cells', 'formula_in_Z1', 'excel', 'plausible']
  const lines = captured.value.map((row) =>
    [row.group, profile.value, row.seed, row.formula, row.excel ?? '', row.plausible ?? '']
      .map(csvField)
      .join(',')
  )
  // A BOM lets spreadsheet apps detect UTF-8, which the Japanese cases need.
  const body = `\uFEFF${[header.join(','), ...lines].join('\r\n')}\r\n`
  return `data:text/csv;charset=utf-8,${encodeURIComponent(body)}`
})
</script>

<template>
  <div class="case-set">
    <div class="case-set__bar">
      <label class="case-set__picker">
        <span class="case-set__picker-label">{{ copy.profile }}</span>
        <select v-model="profile" class="case-set__select">
          <option v-for="id in PROFILES" :key="id" :value="id">{{ id }}</option>
        </select>
      </label>
      <span class="case-set__count">{{ copy.count(captured.length, rows.length) }}</span>
      <a class="case-set__download" :href="csvHref" :download="`formulon-excel-cases-${profile}.csv`">{{ copy.download }}</a>
    </div>
    <div class="case-set__scroll">
      <table class="case-set__table">
        <thead>
          <tr>
            <th>{{ copy.formula }}</th>
            <th>{{ copy.cells }}</th>
            <th>{{ copy.excel }}</th>
            <th>{{ copy.plausible }}</th>
          </tr>
        </thead>
        <tbody v-for="section in sections" :key="section.group">
          <tr class="case-set__section">
            <th colspan="4" scope="colgroup">{{ section.area }}</th>
          </tr>
          <tr v-for="row in section.rows" :key="row.key" :class="{ 'case-set__row--missing': row.excel === null }">
            <td class="case-set__formula-cell">
              <code class="case-set__formula">{{ row.formula }}</code>
            </td>
            <td class="case-set__seed">{{ row.seed || '—' }}</td>
            <td class="case-set__value">
              <template v-if="row.excel !== null">
                {{ row.excel }}
                <span v-if="row.otherHost" class="case-set__note">{{ row.otherHost.profile }}: {{ row.otherHost.value }}</span>
              </template>
              <span v-else class="case-set__missing">{{ copy.missing }}</span>
            </td>
            <td class="case-set__value case-set__plausible">{{ row.plausible ?? '—' }}</td>
          </tr>
        </tbody>
      </table>
    </div>
  </div>
</template>

<style scoped>
.case-set {
  margin: 1.25rem 0;
}

.case-set__bar {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 0.6rem 1rem;
  margin-bottom: 0.5rem;
}

.case-set__picker {
  display: inline-flex;
  align-items: center;
  gap: 0.5rem;
}

.case-set__picker-label {
  color: var(--vp-c-text-2);
  font-size: 0.85rem;
}

.case-set__select {
  appearance: none;
  padding: 0.4rem 2rem 0.4rem 0.6rem;
  border: 1px solid var(--color-border-default);
  border-radius: var(--radius-sm);
  background-color: var(--vp-c-bg);
  background-image: linear-gradient(45deg, transparent 50%, currentColor 50%),
    linear-gradient(135deg, currentColor 50%, transparent 50%);
  background-position: calc(100% - 0.95rem) 55%, calc(100% - 0.65rem) 55%;
  background-size: 0.3rem 0.3rem;
  background-repeat: no-repeat;
  color: var(--color-text-primary);
  color-scheme: light;
  font-family: var(--font-mono);
  font-size: 0.82rem;
  line-height: 1.2;
  cursor: pointer;
  transition: border-color var(--transition-fast);
}

:root.dark .case-set__select {
  color-scheme: dark;
}

.case-set__select option {
  background-color: var(--vp-c-bg);
  color: var(--color-text-primary);
}

.case-set__select:hover {
  border-color: var(--vp-c-brand-1);
}

.case-set__select:focus-visible {
  outline: 2px solid color-mix(in srgb, var(--vp-c-brand-1) 55%, transparent);
  outline-offset: 2px;
}

.case-set__count {
  margin-right: auto;
  color: var(--vp-c-text-2);
  font-size: 0.85rem;
  font-variant-numeric: tabular-nums;
}

.case-set__download {
  display: inline-flex;
  align-items: center;
  padding: 0.42rem 0.85rem;
  border: 1px solid var(--color-border-strong);
  border-radius: var(--radius-sm);
  background: transparent;
  color: var(--color-text-secondary);
  font-family: var(--font-reading);
  font-size: 0.85rem;
  font-weight: 500;
  line-height: 1.2;
  text-decoration: none;
  transition: border-color var(--transition-fast), color var(--transition-fast);
}

/* The doc-link dotted underline is a background image; a button must not carry it. */
.case-set__download,
.case-set__download:hover {
  background-image: none;
}

.case-set__download:hover {
  border-color: var(--vp-c-brand-1);
  color: var(--vp-c-brand-1);
}

.case-set__download:focus-visible {
  outline: 2px solid color-mix(in srgb, var(--vp-c-brand-1) 55%, transparent);
  outline-offset: 2px;
}

.case-set__scroll {
  overflow-x: auto;
}

/* VitePress styles every markdown table; this one is a component, so set its own grid. */
.case-set__table {
  display: table;
  width: 100%;
  min-width: 40rem;
  margin: 0;
  border-collapse: collapse;
  font-size: 0.8rem;
}

.case-set__table :is(th, td) {
  padding: 0.3rem 0.5rem;
  border: 1px solid var(--vp-c-divider);
  vertical-align: top;
  text-align: left;
}

.case-set__table th {
  background: var(--vp-c-bg-soft);
  font-weight: 600;
  white-space: nowrap;
}

.case-set__formula-cell {
  min-width: 18rem;
}

.case-set__section th {
  background: transparent;
  color: var(--vp-c-text-2);
  font-size: 0.75rem;
  letter-spacing: 0.04em;
}

.case-set__formula {
  font-size: inherit;
  white-space: normal;
  overflow-wrap: anywhere;
}

.case-set__value {
  white-space: nowrap;
}

.case-set__note {
  display: block;
  margin-top: 0.15rem;
  color: var(--vp-c-text-3);
  font-size: 0.85em;
}

.case-set__missing {
  color: var(--vp-c-text-3);
  font-family: var(--font-reading);
  font-style: normal;
}

.case-set__row--missing .case-set__formula,
.case-set__row--missing .case-set__seed {
  color: var(--vp-c-text-3);
}

.case-set__value {
  font-family: var(--vp-font-family-mono);
  font-variant-numeric: tabular-nums;
}

.case-set__seed {
  min-width: 10ch;
  color: var(--vp-c-text-2);
}

.case-set__plausible {
  color: var(--vp-c-text-3);
}
</style>
