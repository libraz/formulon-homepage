<script setup lang="ts">
import { useRouter } from 'vitepress'
import { computed, nextTick, onBeforeUnmount, onMounted, ref, useId, watch } from 'vue'
import { type SearchResult, useSearch } from '@/composables/useSearch'
import { highlightSegments } from '@/utils/searchHighlight'
import { useSearchStrings } from './searchStrings'

const props = withDefaults(
  defineProps<{
    placeholder?: string
    /** Results are the parent's to present: no dropdown, state is emitted instead. */
    inline?: boolean
    /** Take the caret on mount. */
    autofocus?: boolean
    /** `nav` is the compact form that lives in the navigation bar. */
    variant?: 'default' | 'nav'
  }>(),
  { placeholder: '', inline: false, autofocus: false, variant: 'default' }
)

const emit = defineEmits<{
  'update:query': [value: string]
  'update:results': [value: SearchResult[]]
  'update:error': [value: boolean]
  'update:loading': [value: boolean]
}>()

const router = useRouter()
const { locale, strings, searchPagePath } = useSearchStrings()
const { query, results, isLoading, hasError } = useSearch(locale)

const MAX_DROPDOWN_RESULTS = 8

const showDropdown = ref(false)
const activeIndex = ref(-1)
const inputRef = ref<HTMLInputElement | null>(null)
const rootRef = ref<HTMLElement | null>(null)

const isActive = computed(() => query.value.trim().length > 0)
const displayResults = computed(() => results.value.slice(0, MAX_DROPDOWN_RESULTS))
const fieldPlaceholder = computed(() => props.placeholder || strings.value.placeholder)

// The nav bar and the search page can both hold a field, so each listbox needs its own id.
const listboxId = `sb-listbox-${useId()}`
// While a newer query is pending the previous rows stay up, so typing does not flicker.
const isDropdownOpen = computed(
  () => !props.inline && showDropdown.value && (!isLoading.value || results.value.length > 0)
)

// A live region only reports a change if it was already in the document, so it is always
// rendered and only its text swaps.
const statusMessage = computed(() => {
  if (isLoading.value) return strings.value.loading
  if (props.inline || !showDropdown.value) return ''
  if (hasError.value) return strings.value.error
  if (displayResults.value.length === 0) return strings.value.noResults
  return ''
})

const seeAllHref = computed(
  () => `${searchPagePath.value}#q=${encodeURIComponent(query.value.trim())}`
)
const seeAllLabel = computed(() =>
  results.value.length > MAX_DROPDOWN_RESULTS
    ? strings.value.seeAll(results.value.length)
    : strings.value.openPage
)

watch(query, (value) => {
  if (props.inline) emit('update:query', value)
  else {
    showDropdown.value = value.trim().length > 0
    activeIndex.value = -1
  }
})
watch(results, (value) => props.inline && emit('update:results', value))
watch(hasError, (value) => props.inline && emit('update:error', value))
watch(isLoading, (value) => props.inline && emit('update:loading', value))

function navigateTo(link: string) {
  showDropdown.value = false
  router.go(link)
}

function onKeydown(event: KeyboardEvent) {
  if (props.inline || !showDropdown.value) return

  if (event.key === 'ArrowDown') {
    event.preventDefault()
    activeIndex.value = Math.min(activeIndex.value + 1, displayResults.value.length - 1)
  } else if (event.key === 'ArrowUp') {
    event.preventDefault()
    activeIndex.value = Math.max(activeIndex.value - 1, -1)
  } else if (event.key === 'Enter') {
    event.preventDefault()
    const result = displayResults.value[activeIndex.value]
    if (result) navigateTo(result.link)
    else if (isActive.value) navigateTo(seeAllHref.value)
  } else if (event.key === 'Escape') {
    event.preventDefault()
    showDropdown.value = false
    inputRef.value?.blur()
  }
}

function clearQuery() {
  query.value = ''
  showDropdown.value = false
  nextTick().then(() => inputRef.value?.focus())
}

function onClickOutside(event: MouseEvent) {
  if (rootRef.value && !rootRef.value.contains(event.target as Node)) showDropdown.value = false
}

// The shortcut glyph differs by platform and only makes sense with a keyboard, so it is
// resolved after mount and rides on the nav field alone.
const shortcutHint = ref('')

onMounted(() => {
  document.addEventListener('click', onClickOutside, true)

  if (props.inline) {
    const matched = window.location.hash.match(/q=([^&]+)/)
    if (matched) query.value = decodeURIComponent(matched[1])
  }
  if (props.autofocus && !query.value) inputRef.value?.focus()

  if (props.variant === 'nav' && !window.matchMedia?.('(pointer: coarse)').matches) {
    shortcutHint.value = /Mac|iPhone|iPad/.test(navigator.userAgent) ? '⌘K' : 'Ctrl K'
  }
})

onBeforeUnmount(() => document.removeEventListener('click', onClickOutside, true))

watch(activeIndex, (index) => {
  if (index < 0) return
  nextTick().then(() =>
    rootRef.value?.querySelector('.sb-result--active')?.scrollIntoView({ block: 'nearest' })
  )
})
</script>

<template>
  <div ref="rootRef" class="sb" :class="{ 'sb--inline': inline, 'sb--nav': variant === 'nav' }">
    <div class="sb-field">
      <svg class="sb-field__icon" width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <circle cx="11" cy="11" r="8" />
        <line x1="21" y1="21" x2="16.65" y2="16.65" />
      </svg>

      <!-- The inline variant has no popup, so it carries a name only: claiming a combobox
           that controls nothing would be worse than silence. -->
      <input
        ref="inputRef"
        v-model="query"
        type="text"
        class="sb-field__input"
        :role="inline ? undefined : 'combobox'"
        :aria-label="strings.label"
        :aria-autocomplete="inline ? undefined : 'list'"
        :aria-expanded="inline ? undefined : isDropdownOpen"
        :aria-controls="isDropdownOpen ? listboxId : undefined"
        :aria-activedescendant="isDropdownOpen && activeIndex >= 0 ? `${listboxId}-${activeIndex}` : undefined"
        :placeholder="fieldPlaceholder"
        spellcheck="false"
        autocomplete="off"
        @keydown="onKeydown"
        @focus="() => { if (!inline && isActive) showDropdown = true }"
      />

      <span v-if="isLoading" class="sb-field__loader" aria-hidden="true">
        <span class="sb-field__loader-dot" />
        <span class="sb-field__loader-dot" />
        <span class="sb-field__loader-dot" />
      </span>
      <span v-else-if="isActive && !hasError" class="sb-field__hits">{{ results.length }}</span>
      <kbd v-if="!isActive && shortcutHint" class="sb-field__kbd">{{ shortcutHint }}</kbd>
      <button v-if="isActive" type="button" class="sb-field__clear" :aria-label="strings.clear" @click="clearQuery">&times;</button>
    </div>

    <span class="sb-a11y-status" role="status">{{ statusMessage }}</span>

    <Transition name="sb-drop">
      <div v-if="isDropdownOpen" class="sb-dropdown">
        <div v-if="hasError" class="sb-empty sb-empty--error">{{ strings.error }}</div>
        <div v-else-if="displayResults.length === 0" class="sb-empty">{{ strings.noResults }}</div>

        <div :id="listboxId" class="sb-list" role="listbox" :aria-label="strings.label">
          <!-- `tabindex="-1"` keeps the caret in the field: the active row is named through
               `aria-activedescendant`, and a link that also takes Tab would move real focus. -->
          <a
            v-for="(result, i) in displayResults"
            :id="`${listboxId}-${i}`"
            :key="result.link"
            :href="result.link"
            class="sb-result"
            :class="{ 'sb-result--active': i === activeIndex }"
            role="option"
            tabindex="-1"
            :aria-selected="i === activeIndex"
            @mouseenter="activeIndex = i"
            @click.prevent="navigateTo(result.link)"
          >
            <span class="sb-result__badge">{{ strings.sections[result.section] }}</span>
            <span class="sb-result__body">
              <span class="sb-result__title"><template v-for="(seg, k) in highlightSegments(result.title, query)" :key="k"><mark v-if="seg.hit" class="sb-mark">{{ seg.text }}</mark><template v-else>{{ seg.text }}</template></template></span>
              <span v-if="result.heading" class="sb-result__heading"><span aria-hidden="true">›</span> <template v-for="(seg, k) in highlightSegments(result.heading.text, query)" :key="k"><mark v-if="seg.hit" class="sb-mark">{{ seg.text }}</mark><template v-else>{{ seg.text }}</template></template></span>
              <span v-if="result.description" class="sb-result__desc"><template v-for="(seg, k) in highlightSegments(result.description, query)" :key="k"><mark v-if="seg.hit" class="sb-mark">{{ seg.text }}</mark><template v-else>{{ seg.text }}</template></template></span>
            </span>
          </a>
        </div>

        <a v-if="results.length" class="sb-more" :href="seeAllHref">
          <span>{{ seeAllLabel }}</span>
          <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <line x1="5" y1="12" x2="19" y2="12" />
            <polyline points="12 5 19 12 12 19" />
          </svg>
        </a>
      </div>
    </Transition>
  </div>
</template>

<style scoped>
.sb {
  position: relative;
  width: 100%;
}

.sb-field {
  display: flex;
  align-items: center;
  gap: var(--space-2);
  height: 36px;
  padding: 0 var(--space-3);
  border: 1px solid var(--color-border-default);
  border-radius: var(--radius-sm);
  background: var(--color-bg-secondary);
  color: var(--color-text-tertiary);
  transition:
    border-color var(--transition-fast),
    background-color var(--transition-fast),
    box-shadow var(--transition-fast);
}

.sb--nav .sb-field {
  height: 32px;
}

.sb--inline .sb-field {
  height: 48px;
  padding: 0 var(--space-4);
  border-radius: var(--radius-md);
  background: var(--color-bg-primary);
}

.sb-field:hover {
  border-color: var(--color-border-strong);
}

.sb-field:focus-within {
  border-color: var(--color-brand);
  background: var(--color-bg-primary);
  box-shadow: 0 0 0 3px color-mix(in srgb, var(--color-brand-500) 18%, transparent);
}

.sb-field__icon {
  flex: none;
}

.sb-field__input {
  flex: 1;
  min-width: 0;
  height: 100%;
  padding: 0;
  border: 0;
  outline: none;
  background: transparent;
  color: var(--color-text-primary);
  font-family: var(--font-reading);
  font-size: 14px;
}

.sb--inline .sb-field__input {
  font-size: 16px;
}

.sb-field__input::placeholder {
  color: var(--color-text-tertiary);
}

.sb-field__hits,
.sb-field__kbd {
  flex: none;
  font-family: var(--font-mono);
  font-size: 11px;
  font-variant-numeric: tabular-nums;
  color: var(--color-text-tertiary);
}

.sb-field__kbd {
  padding: 1px 6px;
  border: 1px solid var(--color-border-default);
  border-radius: 4px;
  background: var(--color-bg-primary);
}

.sb-field__clear {
  flex: none;
  width: 20px;
  height: 20px;
  padding: 0;
  border: 0;
  border-radius: var(--radius-full);
  background: transparent;
  color: var(--color-text-tertiary);
  font-size: 16px;
  line-height: 20px;
  cursor: pointer;
}

.sb-field__clear:hover {
  background: var(--color-border-default);
  color: var(--color-text-primary);
}

.sb-field__loader {
  display: flex;
  gap: 3px;
}

.sb-field__loader-dot {
  width: 4px;
  height: 4px;
  border-radius: var(--radius-full);
  background: var(--color-brand);
  animation: sb-pulse 1s ease-in-out infinite;
}

.sb-field__loader-dot:nth-child(2) {
  animation-delay: 0.15s;
}

.sb-field__loader-dot:nth-child(3) {
  animation-delay: 0.3s;
}

@keyframes sb-pulse {
  0%,
  80%,
  100% {
    opacity: 0.25;
  }
  40% {
    opacity: 1;
  }
}

.sb-a11y-status {
  position: absolute;
  width: 1px;
  height: 1px;
  overflow: hidden;
  clip-path: inset(50%);
  white-space: nowrap;
}

/* ── Dropdown ─────────────────────────────────────────── */
.sb-dropdown {
  position: absolute;
  top: calc(100% + 6px);
  left: 0;
  z-index: 60;
  width: max(100%, 420px);
  max-width: calc(100vw - 32px);
  overflow: hidden;
  /* The nav bar sets `white-space: nowrap` for its menu items; rows must wrap. */
  white-space: normal;
  border: 1px solid var(--color-border-default);
  border-radius: var(--radius-md);
  background: var(--color-bg-elevated);
  box-shadow: var(--shadow-elevated);
}

.sb-list {
  max-height: min(60vh, 440px);
  padding: var(--space-1);
  overflow-y: auto;
}

.sb-result {
  /* The docs theme underlines `.vp-doc a` with a background gradient; rows are not links in
     that sense. */
  background-image: none;
  display: flex;
  align-items: flex-start;
  gap: var(--space-3);
  padding: var(--space-2) var(--space-3);
  border-radius: var(--radius-sm);
  color: var(--color-text-primary);
  text-decoration: none;
}

.sb-result--active {
  background-color: var(--vp-c-brand-soft);
}

.sb-mark {
  padding: 0 1px;
  border-radius: 2px;
  background: color-mix(in srgb, var(--color-brand-500) 20%, transparent);
  color: inherit;
}

.sb-result__badge {
  flex: none;
  min-width: 4.5em;
  margin-top: 2px;
  padding: 1px 6px;
  border: 1px solid var(--color-border-default);
  border-radius: 4px;
  color: var(--color-text-tertiary);
  font-size: 11px;
  line-height: 18px;
  text-align: center;
}

.sb-result__body {
  display: flex;
  flex: 1;
  flex-direction: column;
  gap: 2px;
  min-width: 0;
}

.sb-result__title {
  font-size: 14px;
  font-weight: 600;
  line-height: 20px;
}

.sb-result__heading {
  color: var(--color-brand);
  font-family: var(--font-mono);
  font-size: 12px;
  line-height: 18px;
  overflow-wrap: anywhere;
}

.sb-result__desc {
  display: -webkit-box;
  overflow: hidden;
  color: var(--color-text-tertiary);
  font-size: 12px;
  line-height: 18px;
  -webkit-line-clamp: 2;
  -webkit-box-orient: vertical;
}

.sb-empty {
  padding: var(--space-4);
  color: var(--color-text-tertiary);
  font-size: 13px;
}

.sb-empty--error {
  color: var(--cb-danger);
}

.sb-more {
  background-image: none;
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: var(--space-2) var(--space-4);
  border-top: 1px solid var(--color-border-subtle);
  color: var(--color-brand);
  font-size: 13px;
  font-weight: 500;
  text-decoration: none;
}

.sb-more:hover {
  background-color: var(--vp-c-brand-soft);
}

.sb-drop-enter-active,
.sb-drop-leave-active {
  transition:
    opacity var(--transition-fast),
    transform var(--transition-fast);
}

.sb-drop-enter-from,
.sb-drop-leave-to {
  opacity: 0;
  transform: translateY(-4px);
}

@media (prefers-reduced-motion: reduce) {
  .sb-field__loader-dot {
    animation: none;
  }
  .sb-drop-enter-active,
  .sb-drop-leave-active {
    transition: none;
  }
}
</style>
