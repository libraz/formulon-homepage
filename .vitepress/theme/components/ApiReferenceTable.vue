<script setup lang="ts">
// API reference rows generated from the engine declarations by
// scripts/gen-api-reference.mjs. Only the column headers and the field-count
// labels are localized; the summaries are the API's own English doc text.
// `kind="types"` renders the exported types of a family instead of its
// methods: each row carries a stable `id` for links, and a record's fields or
// an enum's members sit in a native <details>, so the page needs no script.
import { useData } from 'vitepress'
import { computed } from 'vue'
import reference from '@/data/api-reference.json'

interface Entry {
  name: string
  signature: string
  summary: string
  family: string
}

interface TypeMember {
  name: string
  type?: string
  value?: string
  summary?: string
}

interface TypeEntry extends Entry {
  kind: string
  anchor: string
  fields?: TypeMember[]
  members?: TypeMember[]
}

const props = defineProps<{
  surface: 'wasm' | 'python' | 'c'
  /** Render only this family; omit for the whole surface. */
  family?: string
  /** `types` renders the family's exported types; the default is its methods. */
  kind?: 'methods' | 'types'
}>()

const { lang } = useData()
const ja = computed(() => lang.value === 'ja')

const headers = computed(() =>
  ja.value
    ? { name: '名前', signature: 'シグネチャ', definition: '定義', summary: '説明' }
    : { name: 'Name', signature: 'Signature', definition: 'Definition', summary: 'Description' }
)

const pick = <T extends Entry>(all: T[]) =>
  props.family ? all.filter((e) => e.family === props.family) : all

const rows = computed(() => pick<Entry>(reference.surfaces[props.surface] ?? []))
const typeRows = computed(() =>
  pick<TypeEntry>((reference.types?.[props.surface] ?? []) as TypeEntry[])
)

/** "3 fields" / "フィールド 3 個" for a record, "5 members" / "メンバー 5 個" for an enum. */
function countLabel(n: number, what: 'fields' | 'members') {
  if (ja.value) return `${what === 'fields' ? 'フィールド' : 'メンバー'} ${n} 個`
  const noun = what === 'fields' ? 'field' : 'member'
  return `${n} ${n === 1 ? noun : `${noun}s`}`
}

/** Split a summary on backticks so code spans render as <code> without v-html. */
const segments = (text: string) => text.split('`').map((part, i) => ({ code: i % 2 === 1, part }))
</script>

<template>
  <div v-if="props.kind === 'types'" class="api-ref api-types">
    <table>
      <colgroup>
        <col class="col-type-name" />
        <col class="col-definition" />
        <col class="col-type-summary" />
      </colgroup>
      <thead>
        <tr>
          <th>{{ headers.name }}</th>
          <th>{{ headers.definition }}</th>
          <th>{{ headers.summary }}</th>
        </tr>
      </thead>
      <tbody>
        <tr v-for="row in typeRows" :id="row.anchor" :key="row.anchor">
          <td>
            <a class="api-type-name" :href="`#${row.anchor}`">
              <code>{{ row.name }}</code>
            </a>
            <span class="api-kind">{{ row.kind }}</span>
          </td>
          <td>
            <code>{{ row.signature }}</code>
            <details v-if="row.fields?.length" class="api-members">
              <summary>{{ countLabel(row.fields.length, 'fields') }}</summary>
              <dl>
                <template v-for="(f, i) in row.fields" :key="i">
                  <dt>
                    <code>{{ f.name }}</code>
                    <code class="api-member-type">{{ f.type }}</code>
                  </dt>
                  <dd v-if="f.summary">
                    <template v-for="(seg, j) in segments(f.summary)" :key="j">
                      <code v-if="seg.code">{{ seg.part }}</code>
                      <template v-else>{{ seg.part }}</template>
                    </template>
                  </dd>
                </template>
              </dl>
            </details>
            <details v-if="row.members?.length" class="api-members">
              <summary>{{ countLabel(row.members.length, 'members') }}</summary>
              <dl>
                <template v-for="(m, i) in row.members" :key="i">
                  <dt>
                    <code>{{ m.name }}</code>
                    <span class="api-member-eq">=</span>
                    <code class="api-member-value">{{ m.value }}</code>
                  </dt>
                  <dd v-if="m.summary">
                    <template v-for="(seg, j) in segments(m.summary)" :key="j">
                      <code v-if="seg.code">{{ seg.part }}</code>
                      <template v-else>{{ seg.part }}</template>
                    </template>
                  </dd>
                </template>
              </dl>
            </details>
          </td>
          <td>
            <template v-for="(seg, i) in segments(row.summary)" :key="i">
              <code v-if="seg.code">{{ seg.part }}</code>
              <template v-else>{{ seg.part }}</template>
            </template>
          </td>
        </tr>
      </tbody>
    </table>
  </div>
  <div v-else class="api-ref">
    <table>
      <colgroup>
        <col class="col-name" />
        <col class="col-signature" />
        <col class="col-summary" />
      </colgroup>
      <thead>
        <tr>
          <th>{{ headers.name }}</th>
          <th>{{ headers.signature }}</th>
          <th>{{ headers.summary }}</th>
        </tr>
      </thead>
      <tbody>
        <tr v-for="row in rows" :key="row.signature">
          <td>
            <code>{{ row.name }}</code>
          </td>
          <td>
            <code>{{ row.signature }}</code>
          </td>
          <td>
            <template v-for="(seg, i) in segments(row.summary)" :key="i">
              <code v-if="seg.code">{{ seg.part }}</code>
              <template v-else>{{ seg.part }}</template>
            </template>
          </td>
        </tr>
      </tbody>
    </table>
  </div>
</template>

<style scoped>
.api-ref {
  margin: 16px 0;
  overflow-x: auto;
}

.api-ref table {
  display: table;
  width: 100%;
  min-width: 640px;
  margin: 0;
  table-layout: fixed;
}

.col-name {
  width: 26%;
}

.col-signature {
  width: 40%;
}

.col-summary {
  width: 34%;
}

.col-type-name {
  width: 24%;
}

.col-definition {
  width: 44%;
}

.col-type-summary {
  width: 32%;
}

.api-ref td {
  vertical-align: top;
  font-size: 13px;
  line-height: 1.5;
}

.api-ref td code {
  overflow-wrap: anywhere;
  white-space: normal;
}

/* A linked type lands below the fixed nav and is marked until the reader moves on. */
.api-types tr[id] {
  scroll-margin-top: calc(var(--vp-nav-height, 64px) + 16px);
}

.api-types tr:target td {
  background-color: var(--vp-c-default-soft);
}

.api-type-name {
  text-decoration: none;
}

.api-type-name:hover code {
  text-decoration: underline;
  text-underline-offset: 2px;
}

.api-kind {
  display: block;
  margin-top: 2px;
  font-size: 12px;
  color: var(--vp-c-text-3);
}

.api-members {
  margin-top: 6px;
}

.api-members summary {
  width: fit-content;
  font-size: 12px;
  color: var(--vp-c-text-2);
  cursor: pointer;
}

.api-members summary:hover {
  color: var(--vp-c-text-1);
}

.api-members dl {
  margin: 6px 0 0;
}

.api-members dt {
  margin-top: 6px;
  font-weight: normal;
}

.api-members dt:first-child {
  margin-top: 0;
}

.api-members dt code {
  font-size: 12px;
}

.api-member-type,
.api-member-value {
  color: var(--vp-c-text-2);
}

.api-member-value {
  font-variant-numeric: tabular-nums;
}

.api-member-eq {
  margin: 0 4px;
  color: var(--vp-c-text-3);
}

.api-members dd {
  margin: 2px 0 0;
  font-size: 12px;
  line-height: 1.5;
  color: var(--vp-c-text-2);
}
</style>
