<script setup lang="ts">
import { computed, onMounted, ref, watch } from 'vue'
import type { SearchResult } from '@/composables/useSearch'
import { SEARCH_SECTIONS, type SearchSection } from '@/utils/searchIndex'
import SearchBox from './SearchBox.vue'
import { useSearchStrings } from './searchStrings'

type Scope = 'all' | SearchSection

const { strings } = useSearchStrings()

const query = ref('')
const results = ref<SearchResult[]>([])
const searchError = ref(false)
const isLoading = ref(false)
const scope = ref<Scope>('all')

const isQueryActive = computed(() => query.value.trim().length > 0)

// Counts are taken over the full result set, so the tabs show where a query landed even
// while a section other than "all" is selected.
const counts = computed(() => {
  const tally: Record<Scope, number> = {
    all: results.value.length,
    guide: 0,
    api: 0,
    compat: 0,
    cell: 0,
    mcp: 0,
    dev: 0
  }
  for (const result of results.value) tally[result.section] += 1
  return tally
})

const scopedResults = computed(() =>
  scope.value === 'all' ? results.value : results.value.filter((r) => r.section === scope.value)
)

const resultCountText = computed(() =>
  strings.value.resultCount(scopedResults.value.length, query.value.trim())
)

// The query and the section live in the hash, so a result page can be shared or reloaded.
// The field restores `q=` itself on mount; the section is read back here first.
const sectionPattern = new RegExp(`section=(${SEARCH_SECTIONS.join('|')})`)
let hashRead = false

function writeHash() {
  if (!hashRead || typeof window === 'undefined') return
  const parts: string[] = []
  if (query.value.trim()) parts.push(`q=${encodeURIComponent(query.value.trim())}`)
  if (scope.value !== 'all') parts.push(`section=${scope.value}`)
  window.history.replaceState(
    null,
    '',
    parts.length ? `#${parts.join('&')}` : window.location.pathname
  )
}

watch([query, scope], writeHash)

onMounted(() => {
  const matched = window.location.hash.match(sectionPattern)
  if (matched) scope.value = matched[1] as Scope
  hashRead = true
})
</script>

<template>
  <div class="search-view">
    <p class="search-view__standfirst">{{ strings.standfirst }}</p>

    <SearchBox
      inline
      autofocus
      :placeholder="strings.pagePlaceholder"
      @update:query="query = $event"
      @update:results="results = $event"
      @update:error="searchError = $event"
      @update:loading="isLoading = $event"
    />

    <nav v-if="isQueryActive && !searchError" class="scopes" role="tablist" :aria-label="strings.label">
      <button
        v-for="id in (['all', ...SEARCH_SECTIONS] as Scope[])"
        :key="id"
        type="button"
        class="scope"
        :class="{ 'scope--active': scope === id }"
        role="tab"
        :aria-selected="scope === id"
        @click="scope = id"
      >
        <span class="scope__label">{{ id === 'all' ? strings.scopeAll : strings.sections[id] }}</span>
        <span class="scope__count">{{ counts[id] }}</span>
      </button>
    </nav>

    <p v-if="isQueryActive && !searchError && !isLoading" class="search-view__count">{{ resultCountText }}</p>

    <!-- A reserved minimum height keeps the page from jumping as the scope switches. -->
    <div class="search-view__panel">
      <p v-if="searchError" class="state state--error">{{ strings.error }}</p>

      <ol v-else-if="isQueryActive && scopedResults.length" class="results">
        <li v-for="result in scopedResults" :key="result.link" class="result">
          <a :href="result.link" class="result__link">
            <span class="result__badge">{{ strings.sections[result.section] }}</span>
            <span class="result__body">
              <span class="result__title">{{ result.title }}</span>
              <span v-if="result.heading" class="result__heading"><span aria-hidden="true">›</span> {{ result.heading.text }}</span>
              <span v-if="result.description" class="result__desc">{{ result.description }}</span>
              <span class="result__path">{{ result.link }}</span>
            </span>
          </a>
        </li>
      </ol>

      <div v-else-if="isQueryActive && !isLoading" class="state">
        <p class="state__line">{{ strings.noResults }}</p>
        <p class="state__hint">{{ strings.emptyHint }}</p>
      </div>

      <p v-else-if="!isQueryActive" class="state state--idle">{{ strings.idle }}</p>
    </div>
  </div>
</template>

<style scoped>
.search-view {
  display: flex;
  flex-direction: column;
  gap: var(--space-4);
  margin-top: var(--space-4);
}

.search-view__standfirst {
  margin: 0;
  max-width: 62ch;
  color: var(--color-text-secondary);
  font-size: 15px;
  line-height: 1.7;
}

/* Equal-width segments: label length differs a lot between the two languages. */
.scopes {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(96px, 1fr));
  gap: 2px;
  padding: 3px;
  border: 1px solid var(--color-border-default);
  border-radius: var(--radius-md);
  background: var(--color-bg-secondary);
}

.scope {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: var(--space-2);
  padding: 6px var(--space-2);
  border: 0;
  border-radius: calc(var(--radius-md) - 3px);
  background: transparent;
  color: var(--color-text-secondary);
  font-family: var(--font-reading);
  font-size: 13px;
  cursor: pointer;
  transition:
    background-color var(--transition-fast),
    color var(--transition-fast);
}

.scope:hover {
  color: var(--color-text-primary);
}

.scope--active {
  background: var(--color-bg-primary);
  color: var(--color-brand);
  font-weight: 600;
  box-shadow: 0 1px 2px rgba(16, 24, 40, 0.1);
}

.scope__count {
  color: var(--color-text-tertiary);
  font-size: 12px;
  font-variant-numeric: tabular-nums;
}

.search-view__count {
  margin: 0;
  color: var(--color-text-tertiary);
  font-size: 13px;
}

.search-view__panel {
  min-height: 320px;
}

.results {
  display: flex;
  flex-direction: column;
  margin: 0;
  padding: 0;
  list-style: none;
}

.result {
  margin: 0;
  border-bottom: 1px solid var(--color-border-subtle);
}

.result__link {
  display: flex;
  gap: var(--space-4);
  padding: var(--space-4) var(--space-2);
  border-radius: var(--radius-sm);
  color: var(--color-text-primary);
  text-decoration: none;
  transition: background-color var(--transition-fast);
}

.result__link:hover {
  background: var(--vp-c-brand-soft);
}

.result__badge {
  flex: none;
  align-self: flex-start;
  min-width: 5.5em;
  margin-top: 3px;
  padding: 1px 8px;
  border: 1px solid var(--color-border-default);
  border-radius: 4px;
  color: var(--color-text-tertiary);
  font-size: 11px;
  line-height: 18px;
  text-align: center;
}

.result__body {
  display: flex;
  flex-direction: column;
  gap: 3px;
  min-width: 0;
}

.result__title {
  font-size: 16px;
  font-weight: 600;
  line-height: 24px;
}

.result__heading {
  color: var(--color-brand);
  font-family: var(--font-mono);
  font-size: 13px;
  overflow-wrap: anywhere;
}

.result__desc {
  color: var(--color-text-secondary);
  font-size: 14px;
  line-height: 22px;
}

.result__path {
  color: var(--color-text-muted);
  font-family: var(--font-mono);
  font-size: 12px;
  overflow-wrap: anywhere;
}

.state {
  margin: var(--space-6) 0;
  color: var(--color-text-tertiary);
  font-size: 14px;
  line-height: 1.7;
}

.state__line {
  margin: 0;
  color: var(--color-text-secondary);
  font-weight: 600;
}

.state__hint {
  margin: 0;
}

.state--error {
  color: var(--cb-danger);
}

@media (max-width: 640px) {
  .result__link {
    flex-direction: column;
    gap: var(--space-2);
  }
}
</style>
