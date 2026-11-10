<script setup lang="ts">
import { useRoute } from 'vitepress'
import { nextTick, onBeforeUnmount, onMounted, ref, useId, watch } from 'vue'
import SearchBox from './SearchBox.vue'
import { useSearchStrings } from './searchStrings'

const { strings, searchPagePath } = useSearchStrings()
const route = useRoute()

// Between the mobile and wide breakpoints the bar has no room for a field, so a button opens
// the field in a panel over the bar. Narrower than that the button is a link to the search page.
const open = ref(false)
const rootRef = ref<HTMLElement | null>(null)
const buttonRef = ref<HTMLButtonElement | null>(null)
const panelId = `nav-search-panel-${useId()}`

function close(returnFocus: boolean) {
  open.value = false
  if (returnFocus) nextTick().then(() => buttonRef.value?.focus())
}

function onKeydown(event: KeyboardEvent) {
  if (open.value && event.key === 'Escape') close(true)
}

function onClickOutside(event: MouseEvent) {
  if (open.value && rootRef.value && !rootRef.value.contains(event.target as Node)) close(false)
}

onMounted(() => document.addEventListener('click', onClickOutside, true))
onBeforeUnmount(() => document.removeEventListener('click', onClickOutside, true))
watch(
  () => route.path,
  () => close(false)
)
</script>

<template>
  <div ref="rootRef" class="nav-search" @keydown="onKeydown">
    <a class="nav-search__trigger nav-search__link" :href="searchPagePath" :aria-label="strings.openPage">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <circle cx="11" cy="11" r="8" />
        <line x1="21" y1="21" x2="16.65" y2="16.65" />
      </svg>
    </a>

    <button
      ref="buttonRef"
      type="button"
      class="nav-search__trigger nav-search__button"
      :aria-label="strings.openPage"
      :aria-expanded="open"
      :aria-controls="panelId"
      @click="open = !open"
    >
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <circle cx="11" cy="11" r="8" />
        <line x1="21" y1="21" x2="16.65" y2="16.65" />
      </svg>
    </button>

    <div v-if="open" :id="panelId" class="nav-search__panel">
      <SearchBox variant="nav" autofocus />
    </div>

    <SearchBox class="nav-search__field" variant="nav" />
  </div>
</template>

<style scoped>
.nav-search {
  position: relative;
  display: flex;
  align-items: center;
  margin-left: var(--space-2);
  margin-right: var(--space-2);
}

.nav-search__trigger {
  display: flex;
  align-items: center;
  justify-content: center;
  width: 32px;
  height: 32px;
  padding: 0;
  border: 0;
  border-radius: var(--radius-sm);
  background: transparent;
  background-image: none;
  color: var(--color-text-tertiary);
  cursor: pointer;
  transition:
    color var(--transition-fast),
    background-color var(--transition-fast);
}

.nav-search__trigger:hover,
.nav-search__trigger[aria-expanded="true"] {
  color: var(--color-text-primary);
  background-color: color-mix(in srgb, var(--color-text-primary) 6%, transparent);
}

.nav-search__trigger:focus-visible {
  outline: 2px solid var(--vp-c-brand-1);
  outline-offset: 1px;
}

.nav-search__button,
.nav-search__field,
.nav-search__panel {
  display: none;
}

/* From 768px the bar shows the menu and the button opens a panel over it. */
@media (min-width: 768px) {
  .nav-search__link {
    display: none;
  }

  .nav-search__button {
    display: flex;
  }

  .nav-search__panel {
    position: absolute;
    top: 0;
    left: 0;
    z-index: 61;
    display: block;
    width: 320px;
  }
}

/* The bar only has room for a standing field on a wide screen: the menu and the language,
   theme and social controls need the rest. */
@media (min-width: 1440px) {
  .nav-search__button,
  .nav-search__panel {
    display: none;
  }

  .nav-search__field {
    display: block;
    width: 240px;
  }
}
</style>
