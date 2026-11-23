import { type Theme, useData, useRouter } from 'vitepress'
import DefaultTheme from 'vitepress/theme'
import { defineAsyncComponent, onMounted, onUnmounted } from 'vue'
import CellFullDemo from './components/CellFullDemo.vue'
import DiagramFlow from './components/DiagramFlow.vue'
import DiagramLayers from './components/DiagramLayers.vue'
import SizeBudgetTable from './components/SizeBudgetTable.vue'
import SvgEmail from './components/SvgEmail.vue'
import Layout from './Layout.vue'
import '@libraz/formulon-cell/styles.css'
import './custom.css'

// The live-engine demos are code-split: a page that embeds none of them must
// not pay for their chunks, and the engine itself is fetched only once the
// reader activates a demo.
// The API reference tables carry the generated API snapshot, so only the API pages load it.
const ApiReferenceTable = defineAsyncComponent(() => import('./components/ApiReferenceTable.vue'))
const FormulaEvalDemo = defineAsyncComponent(() => import('@/components/demos/FormulaEvalDemo.vue'))
const SpillDemo = defineAsyncComponent(() => import('@/components/demos/SpillDemo.vue'))
const PivotDemo = defineAsyncComponent(() => import('@/components/demos/PivotDemo.vue'))
const TraceDemo = defineAsyncComponent(() => import('@/components/demos/TraceDemo.vue'))
const RecalcDemo = defineAsyncComponent(() => import('@/components/demos/RecalcDemo.vue'))
const FunctionLookupDemo = defineAsyncComponent(
  () => import('@/components/demos/FunctionLookupDemo.vue')
)
const IterativeDemo = defineAsyncComponent(() => import('@/components/demos/IterativeDemo.vue'))
const StructureDemo = defineAsyncComponent(() => import('@/components/demos/StructureDemo.vue'))
const FormatDemo = defineAsyncComponent(() => import('@/components/demos/FormatDemo.vue'))
const ErrorsDemo = defineAsyncComponent(() => import('@/components/demos/ErrorsDemo.vue'))
const ValidationDemo = defineAsyncComponent(() => import('@/components/demos/ValidationDemo.vue'))
const CellEmbedDemo = defineAsyncComponent(() => import('@/components/demos/CellEmbedDemo.vue'))
const LocaleSwitchDemo = defineAsyncComponent(
  () => import('@/components/demos/LocaleSwitchDemo.vue')
)
const ConditionalFormatDemo = defineAsyncComponent(
  () => import('@/components/demos/ConditionalFormatDemo.vue')
)
const TableDemo = defineAsyncComponent(() => import('@/components/demos/TableDemo.vue'))
const CompatCasesDemo = defineAsyncComponent(() => import('@/components/demos/CompatCasesDemo.vue'))
const CompatCaseSet = defineAsyncComponent(() => import('@/components/demos/CompatCaseSet.vue'))
const SparklineShapeDemo = defineAsyncComponent(
  () => import('@/components/demos/SparklineShapeDemo.vue')
)
const CommentNotesDemo = defineAsyncComponent(
  () => import('@/components/demos/CommentNotesDemo.vue')
)
const CellFeatureDemo = defineAsyncComponent(() => import('@/components/demos/CellFeatureDemo.vue'))
const SheetFigure = defineAsyncComponent(() => import('@/components/demos/SheetFigure.vue'))
const ChartDemo = defineAsyncComponent(() => import('@/components/demos/ChartDemo.vue'))
const DrawingAnchorDemo = defineAsyncComponent(
  () => import('@/components/demos/DrawingAnchorDemo.vue')
)
const DemoFrame = defineAsyncComponent(() => import('@/components/demos/DemoFrame.vue'))

const SearchResultsView = defineAsyncComponent(
  () => import('@/components/search/SearchResultsView.vue')
)

/** A search field the reader can actually see: the nav one collapses when narrow. */
function visibleSearchInput(): HTMLInputElement | null {
  for (const selector of ['.search-view .sb-field__input', '.VPNavBar .sb-field__input']) {
    const input = document.querySelector<HTMLInputElement>(selector)
    if (input?.offsetParent) return input
  }
  return null
}

function isTypingTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false
  return target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable
}

// Bespoke figures: one page each, so they are code-split like the demos.
const CellTokenCascade = defineAsyncComponent(
  () => import('./components/figures/CellTokenCascade.vue')
)

const DiagramGrid = defineAsyncComponent(() => import('./components/DiagramGrid.vue'))

export default {
  extends: DefaultTheme,
  Layout,
  enhanceApp({ app }) {
    app.component('CellFullDemo', CellFullDemo)
    app.component('SvgEmail', SvgEmail)
    app.component('DiagramFlow', DiagramFlow)
    app.component('DiagramLayers', DiagramLayers)
    app.component('DiagramGrid', DiagramGrid)
    app.component('ApiReferenceTable', ApiReferenceTable)
    app.component('SizeBudgetTable', SizeBudgetTable)
    app.component('DemoFrame', DemoFrame)
    app.component('FormulaEvalDemo', FormulaEvalDemo)
    app.component('SpillDemo', SpillDemo)
    app.component('PivotDemo', PivotDemo)
    app.component('TraceDemo', TraceDemo)
    app.component('RecalcDemo', RecalcDemo)
    app.component('FunctionLookupDemo', FunctionLookupDemo)
    app.component('IterativeDemo', IterativeDemo)
    app.component('StructureDemo', StructureDemo)
    app.component('FormatDemo', FormatDemo)
    app.component('ErrorsDemo', ErrorsDemo)
    app.component('ValidationDemo', ValidationDemo)
    app.component('CellEmbedDemo', CellEmbedDemo)
    app.component('LocaleSwitchDemo', LocaleSwitchDemo)
    app.component('ConditionalFormatDemo', ConditionalFormatDemo)
    app.component('TableDemo', TableDemo)
    app.component('CompatCasesDemo', CompatCasesDemo)
    app.component('CompatCaseSet', CompatCaseSet)
    app.component('CellFeatureDemo', CellFeatureDemo)
    app.component('SheetFigure', SheetFigure)
    app.component('ChartDemo', ChartDemo)
    app.component('CommentNotesDemo', CommentNotesDemo)
    app.component('SparklineShapeDemo', SparklineShapeDemo)
    app.component('DrawingAnchorDemo', DrawingAnchorDemo)
    app.component('CellTokenCascade', CellTokenCascade)
    app.component('SearchResultsView', SearchResultsView)
  },
  setup() {
    const router = useRouter()
    const { lang } = useData()

    // `/` when the reader is not typing, and Cmd/Ctrl-K anywhere. Both reach the visible
    // field, or the search page when the viewport is too narrow to show one.
    function onSearchShortcut(event: KeyboardEvent) {
      const isFind =
        (event.metaKey || event.ctrlKey) && !event.altKey && event.key.toLowerCase() === 'k'
      const isSlash =
        event.key === '/' &&
        !event.metaKey &&
        !event.ctrlKey &&
        !event.altKey &&
        !isTypingTarget(event.target)
      if (!isFind && !isSlash) return

      event.preventDefault()
      const input = visibleSearchInput()
      if (input) {
        input.focus()
        input.select()
        return
      }
      // Mid-width bars hold a button that opens the field in a panel.
      const opener = document.querySelector<HTMLButtonElement>('.nav-search__button')
      if (opener?.offsetParent) {
        opener.click()
        return
      }
      router.go(lang.value === 'ja' ? '/ja/search' : '/search')
    }

    onMounted(() => window.addEventListener('keydown', onSearchShortcut))
    onUnmounted(() => window.removeEventListener('keydown', onSearchShortcut))
  }
} satisfies Theme
