import { useData } from 'vitepress'
import { computed } from 'vue'
import type { SearchSection } from '@/utils/searchIndex'

type Strings = {
  label: string
  placeholder: string
  pagePlaceholder: string
  clear: string
  loading: string
  noResults: string
  error: string
  openPage: string
  seeAll: (total: number) => string
  pageTitle: string
  standfirst: string
  idle: string
  emptyHint: string
  scopeAll: string
  resultCount: (total: number, query: string) => string
  sections: Record<SearchSection, string>
}

const en: Strings = {
  label: 'Search the documentation',
  placeholder: 'Search docs',
  pagePlaceholder: 'Search pages and API symbols',
  clear: 'Clear search',
  loading: 'Searching',
  noResults: 'No results',
  error: 'Search is unavailable right now.',
  openPage: 'Open search',
  seeAll: (total) => `See all ${total} results`,
  pageTitle: 'Search',
  standfirst:
    'Search the guides, the API reference and the formulon-cell and MCP pages. The index is built with the site and searched in your browser.',
  idle: 'Start typing to search. Function and symbol names work too: addPivot, add_pivot, fm_sheet_add_pivot.',
  emptyHint: 'Try a shorter term, or look in another section.',
  scopeAll: 'All',
  resultCount: (total, query) =>
    total === 1 ? `1 result for “${query}”` : `${total} results for “${query}”`,
  sections: {
    guide: 'Guides',
    api: 'API',
    compat: 'Compatibility',
    cell: 'Cell UI',
    mcp: 'MCP',
    dev: 'Project'
  }
}

const ja: Strings = {
  label: 'ドキュメントを検索',
  placeholder: 'ドキュメントを検索',
  pagePlaceholder: 'ページと API シンボルを検索',
  clear: '検索語を消去',
  loading: '検索中',
  noResults: '一致する結果がありません',
  error: '現在、検索を利用できません。',
  openPage: '検索を開く',
  seeAll: (total) => `${total} 件すべてを見る`,
  pageTitle: '検索',
  standfirst:
    'ガイド、API リファレンス、formulon-cell と MCP のページを検索します。索引はサイトと一緒にビルドされ、ブラウザ内で検索します。',
  idle: '検索語を入力してください。関数名やシンボル名も使えます: addPivot、add_pivot、fm_sheet_add_pivot。',
  emptyHint: '語を短くするか、別のセクションを見てください。',
  scopeAll: 'すべて',
  resultCount: (total, query) => `「${query}」の検索結果 ${total} 件`,
  sections: {
    guide: 'ガイド',
    api: 'API',
    compat: '互換性',
    cell: 'Cell UI',
    mcp: 'MCP',
    dev: 'プロジェクト'
  }
}

/** UI strings for the search components, following the page's locale. */
export function useSearchStrings() {
  const { lang } = useData()
  const locale = computed(() => (lang.value === 'ja' ? 'ja' : 'en'))
  const strings = computed(() => (locale.value === 'ja' ? ja : en))
  const searchPagePath = computed(() => (locale.value === 'ja' ? '/ja/search' : '/search'))
  return { locale, strings, searchPagePath }
}
