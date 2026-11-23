import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitepress'
import { loadDemoPackageAliases } from '../scripts/demo-package-aliases.mjs'
import { docsPlaceholders, expandPlaceholders } from '../scripts/docs-placeholders.mjs'
import { slugifyText } from '../scripts/slugify-heading.mjs'
import facts from '../src/data/facts.json'
import { generateLlmsTxt, type LlmsLocale, llmsDevPlugin } from './llms'
import { generateSearchIndexes, searchIndexDevPlugin } from './search-index'

const siteUrl = 'https://formulon.libraz.net'
const githubUrl = 'https://github.com/libraz/formulon'
const docsVersion = facts.docsVersion
const docsVersionTag = `v${docsVersion}`
const changelogUrl = `${githubUrl}/blob/main/CHANGELOG.md`
const demoPackageConfig = loadDemoPackageAliases()

/** Locales the full-text search indexes, one index each; English is served from the root. */
const SEARCH_LOCALES = ['en', 'ja']
const SEARCH_DEFAULT_LOCALE = 'en'

const applyCrossOriginIsolationHeaders = (
  _req: unknown,
  res: { setHeader: (name: string, value: string) => void },
  next: () => void
) => {
  res.setHeader('Cross-Origin-Opener-Policy', 'same-origin')
  res.setHeader('Cross-Origin-Embedder-Policy', 'require-corp')
  next()
}

// Rollup cannot statically analyse the Emscripten pthread spawn site in the
// `./threads` build, so its options argument is marked with @vite-ignore.
// Include both registry installs and unpacked local snapshots.
const patchFormulonWorkerOptions = () => {
  const distFiles = [
    'node_modules/@libraz/formulon/dist/formulon_threads_core.js',
    'node_modules/@libraz/formulon-cell/node_modules/@libraz/formulon/dist/formulon_threads_core.js'
  ]
  const localFormulonRoot = demoPackageConfig.packageRoots.get('@libraz/formulon')
  if (localFormulonRoot)
    distFiles.push(resolve(localFormulonRoot, 'dist', 'formulon_threads_core.js'))
  const files = distFiles.map((file) => resolve(process.cwd(), file))

  for (const file of files) {
    if (!existsSync(file)) continue
    const before = readFileSync(file, 'utf8')
    const after = before.replaceAll(
      'new Worker(new URL("formulon_threads_core.js",import.meta.url),{type:"module",workerData:"em-pthread",name:"em-pthread"})',
      'new Worker(new URL("formulon_threads_core.js",import.meta.url),/* @vite-ignore */ {type:"module",workerData:"em-pthread",name:"em-pthread"})'
    )
    if (after !== before) writeFileSync(file, after)
  }
}

patchFormulonWorkerOptions()

/** Per-locale structured data and social-card copy. */
type Locale = 'en' | 'ja'

const softwareApplicationJsonLd = (lang: Locale) => ({
  '@context': 'https://schema.org',
  '@type': 'SoftwareApplication',
  name: 'Formulon',
  applicationCategory: 'DeveloperApplication',
  operatingSystem: 'Linux, macOS, Windows, WebAssembly',
  inLanguage: lang,
  offers: { '@type': 'Offer', price: '0', priceCurrency: 'USD' },
  description:
    lang === 'ja'
      ? 'C++17 コアのヘッドレスな Excel 互換計算エンジン。WebAssembly、ネイティブ Node、Python、CLI から利用できます。'
      : 'Headless Excel-compatible calculation engine with a C++17 core, exposed through WebAssembly, Native Node, Python, and CLI surfaces.',
  url: lang === 'ja' ? `${siteUrl}/ja/` : siteUrl,
  downloadUrl: githubUrl,
  softwareVersion: docsVersion,
  author: { '@type': 'Person', name: 'libraz' },
  license: 'https://www.apache.org/licenses/LICENSE-2.0',
  keywords:
    lang === 'ja'
      ? 'Excel, スプレッドシート, 数式エンジン, 計算エンジン, XLSX, XLSB, WebAssembly, Python, C++17'
      : 'Excel, spreadsheet, formula engine, calculation engine, XLSX, XLSB, WebAssembly, Python, C++17'
})

const SEO: Record<Locale, { title: string; description: string; keywords: string }> = {
  en: {
    title: 'Formulon - Excel-compatible calculation engine',
    description:
      'A headless C++17 spreadsheet calculation engine packaged for WebAssembly, Native Node, Python, and CLI workflows.',
    keywords:
      'Excel, spreadsheet, formula engine, calculation engine, XLSX, XLSB, WebAssembly, Python, C++17'
  },
  ja: {
    title: 'Formulon - Excel 互換の計算エンジン',
    description:
      'ヘッドレスな C++17 スプレッドシート計算エンジン。WebAssembly、ネイティブ Node、Python、CLI 向けにパッケージされています。',
    keywords:
      'Excel, スプレッドシート, 数式エンジン, 計算エンジン, XLSX, XLSB, WebAssembly, Python, C++17, Excel 互換'
  }
}

/** `ja/start/install.md` -> `/ja/start/install`, `index.md` -> `/` */
function routeOf(relativePath: string): string {
  const clean = relativePath.replace(/(^|\/)index\.md$/, '$1').replace(/\.md$/, '')
  return `/${clean}`.replace(/\/{2,}/g, '/')
}

const localeOf = (relativePath: string): Locale => (relativePath.startsWith('ja/') ? 'ja' : 'en')

/** Social card for the product a page belongs to; sources live in assets/og/. */
function ogImageOf(relativePath: string): string {
  const path = relativePath.replace(/^ja\//, '')
  const card = path.startsWith('cell/') ? 'cell' : path.startsWith('mcp/') ? 'mcp' : 'formulon'
  return `${siteUrl}/og/${card}.png`
}

/** The same page in the other language. */
function alternateRoute(relativePath: string): string {
  return relativePath.startsWith('ja/')
    ? routeOf(relativePath.slice(3))
    : routeOf(`ja/${relativePath}`)
}

const startSidebar = [
  {
    text: 'Start',
    items: [
      { text: 'Overview', link: '/start/' },
      { text: 'Basic concepts', link: '/start/concepts' },
      { text: 'Choose a surface', link: '/start/choose-runtime' },
      { text: 'Install', link: '/start/install' },
      { text: 'Evaluate a formula', link: '/start/evaluate' },
      { text: 'Recalculate a workbook', link: '/start/recalculate' },
      { text: 'Troubleshooting', link: '/start/troubleshooting' }
    ]
  },
  {
    text: 'Next steps',
    items: [
      { text: 'Use cases', link: '/tasks/' },
      { text: 'Why Formulon', link: '/why' },
      { text: 'Demos', link: '/demos' },
      { text: 'Glossary', link: '/glossary' },
      { text: 'FAQ', link: '/faq' }
    ]
  }
]

const useCasesSidebar = [
  {
    text: 'Use cases',
    items: [{ text: 'Overview', link: '/tasks/' }]
  },
  {
    text: 'Files and cells',
    items: [
      { text: 'Open, edit and save', link: '/tasks/files' },
      { text: 'Read and write cells', link: '/tasks/cells' },
      { text: 'Insert and delete', link: '/tasks/structure' }
    ]
  },
  {
    text: 'Formulas',
    items: [
      { text: 'Formulas and recalculation', link: '/tasks/formulas' },
      { text: 'Dynamic arrays', link: '/tasks/dynamic-arrays' },
      { text: 'Tables', link: '/tasks/tables' },
      { text: 'Defined names', link: '/tasks/names' },
      { text: 'Errors and diagnostics', link: '/tasks/errors' }
    ]
  },
  {
    text: 'Workbook features',
    items: [
      { text: 'PivotTables', link: '/tasks/pivots' },
      { text: 'Charts', link: '/tasks/charts' },
      { text: 'Conditional formats', link: '/tasks/conditional-formats' },
      { text: 'Validation and filters', link: '/tasks/validation' },
      { text: 'Printing', link: '/tasks/printing' },
      { text: 'Comments', link: '/tasks/comments' }
    ]
  },
  {
    text: 'Integration',
    items: [
      { text: 'Locales and profiles', link: '/tasks/locale' },
      { text: 'Render in your own UI', link: '/tasks/render' },
      { text: 'Off the main thread', link: '/tasks/concurrency' }
    ]
  },
  {
    text: 'Applications',
    items: [
      { text: 'Overview', link: '/scenarios/' },
      { text: 'Browser workbook upload', link: '/scenarios/browser-upload' },
      { text: 'Node service recalculation', link: '/scenarios/node-service' },
      { text: 'Python batch recalculation', link: '/scenarios/python-batch' },
      { text: 'openpyxl returns None', link: '/scenarios/openpyxl-formula-values' },
      { text: 'CI workbook regression', link: '/scenarios/ci-regression' }
    ]
  }
]

const runtimesSidebar = [
  {
    text: 'Runtimes',
    items: [
      { text: 'Overview', link: '/runtimes/' },
      { text: 'WASM / browser', link: '/runtimes/wasm' },
      { text: 'Python', link: '/runtimes/python' },
      { text: 'Native Node', link: '/runtimes/node-native' },
      { text: 'CLI', link: '/runtimes/cli' }
    ]
  },
  {
    text: 'API reference',
    items: [
      { text: 'Overview', link: '/api/' },
      { text: 'API conventions', link: '/guides/api-conventions' },
      { text: 'Package surfaces', link: '/api/surfaces' },
      { text: 'C API', link: '/api/c' },
      { text: 'WASM API', link: '/api/wasm' },
      { text: 'Python API', link: '/api/python' },
      { text: 'CLI reference', link: '/api/cli' },
      { text: 'Symbol index', link: '/api/index-symbols' },
      { text: 'Upgrading', link: '/guides/upgrading' }
    ]
  }
]

const compatibilitySidebar = [
  {
    text: 'Compatibility',
    items: [
      { text: 'Overview', link: '/compatibility/' },
      {
        text: 'How far compatibility goes',
        link: '/compatibility/edge-cases',
        collapsed: false,
        items: [
          { text: 'Numbers and rounding', link: '/compatibility/edge-cases/numbers' },
          { text: 'Dates and times', link: '/compatibility/edge-cases/dates' },
          { text: 'Blanks, coercion and error order', link: '/compatibility/edge-cases/coercion' },
          { text: 'Text by locale and host', link: '/compatibility/edge-cases/text' },
          {
            text: 'Lookups, intersection and spills',
            link: '/compatibility/edge-cases/lookup-spill'
          },
          { text: 'Edits and saves', link: '/compatibility/edge-cases/workbook' },
          { text: 'Remaining differences', link: '/compatibility/edge-cases/differences' },
          { text: 'Checking another application', link: '/compatibility/edge-cases/evaluate' }
        ]
      },
      { text: 'Formula coverage', link: '/compatibility/formula-coverage' },
      { text: 'File format support', link: '/compatibility/file-format-support' },
      { text: 'Locale profiles', link: '/compatibility/locale-profiles' },
      { text: 'Text comparison and sorting', link: '/compatibility/text-collation' },
      { text: 'Error model', link: '/compatibility/errors' }
    ]
  },
  {
    text: 'How it is verified',
    items: [
      { text: 'Compatibility model', link: '/compatibility/model' },
      { text: 'Oracle testing', link: '/compatibility/oracle-testing' },
      { text: 'Non-goals', link: '/compatibility/non-goals' }
    ]
  }
]

const workbookSidebar = [
  {
    text: 'Workbook',
    items: [
      { text: 'Overview', link: '/workbook/' },
      { text: 'Lifecycle', link: '/workbook/lifecycle' },
      { text: 'Sheets, cells and structure', link: '/workbook/operations' },
      { text: 'Names and links', link: '/workbook/names-links' },
      { text: 'Styles and settings', link: '/workbook/styles' },
      { text: 'File formats', link: '/workbook/file-formats' },
      { text: 'XLSB', link: '/workbook/xlsb' }
    ]
  },
  {
    text: 'Formulas',
    items: [
      { text: 'Formula engine', link: '/workbook/formula-engine' },
      { text: 'Formula language', link: '/workbook/language' },
      { text: 'Recalculation', link: '/workbook/recalculation' },
      { text: 'Calculation settings', link: '/workbook/calculation-settings' },
      { text: 'Dynamic arrays', link: '/workbook/dynamic-arrays' }
    ]
  },
  {
    text: 'Workbook features',
    items: [
      { text: 'Presentation and geometry', link: '/workbook/presentation' },
      { text: 'Tables and AutoFilter', link: '/workbook/tables-autofilter' },
      { text: 'Filters and validation', link: '/workbook/filters-validation' },
      { text: 'Conditional formats', link: '/workbook/conditional-formats' },
      { text: 'Comments and notes', link: '/workbook/comments' },
      { text: 'Images and drawings', link: '/workbook/images' },
      { text: 'Shapes', link: '/workbook/shapes' },
      { text: 'Slicers', link: '/workbook/slicers' },
      { text: 'Sparklines', link: '/workbook/sparklines' },
      { text: 'Charts', link: '/workbook/charts' },
      { text: 'PivotTables', link: '/workbook/pivots' },
      { text: 'Pivot caches', link: '/workbook/pivot-caches' },
      { text: 'PivotTable fields', link: '/workbook/pivot-fields' }
    ]
  }
]

const cellSidebar = [
  {
    text: 'formulon-cell',
    items: [
      { text: 'Overview', link: '/cell/' },
      { text: 'Full demo', link: '/cell/demo' },
      { text: 'Install', link: '/cell/install' },
      { text: 'Bundler setup', link: '/cell/bundler' },
      { text: 'Embedding guide', link: '/cell/embedding' },
      { text: 'Framework adapters', link: '/cell/frameworks' }
    ]
  },
  {
    text: 'Configure',
    items: [
      { text: 'Options', link: '/cell/options' },
      { text: 'Ribbon toolbar', link: '/cell/toolbar' },
      { text: 'Modals and fullscreen', link: '/cell/modals' },
      { text: 'Theming', link: '/cell/theming' },
      { text: 'Platform and Mac UI', link: '/cell/platform' }
    ]
  },
  {
    text: 'Language',
    items: [
      { text: 'Language switching', link: '/cell/language-switching' },
      { text: 'i18n', link: '/cell/i18n' }
    ]
  },
  {
    text: 'Extend',
    items: [
      { text: 'Charts', link: '/cell/charts' },
      { text: 'Custom cells and host functions', link: '/cell/custom-cells' },
      { text: 'Extensions', link: '/cell/extensions' },
      { text: 'Hooks and composables', link: '/cell/hooks' },
      { text: 'Host integration', link: '/cell/host-integration' }
    ]
  },
  {
    text: 'Reference',
    items: [
      { text: 'API surface', link: '/cell/api' },
      { text: 'Upgrading', link: '/cell/upgrading' }
    ]
  }
]

const mcpSidebar = [
  {
    text: 'formulon-mcp',
    items: [
      { text: 'Overview', link: '/mcp/' },
      { text: 'Install', link: '/mcp/install' },
      { text: 'Workflow', link: '/mcp/workflow' }
    ]
  },
  {
    text: 'Guides',
    items: [
      { text: 'Author documents', link: '/mcp/authoring' },
      { text: 'Layout and previews', link: '/mcp/layout-preview' },
      { text: 'Pictures, shapes and themes', link: '/mcp/drawings' },
      { text: 'Formula audit', link: '/mcp/formula-audit' },
      { text: 'Tables and pivots', link: '/mcp/tables-pivots' },
      { text: 'Conditional formats and validation', link: '/mcp/conditional-formats-validation' }
    ]
  },
  {
    text: 'Reference',
    items: [
      { text: 'Tools', link: '/mcp/tools' },
      { text: 'Advanced API', link: '/mcp/advanced' },
      { text: 'Security model', link: '/mcp/security' }
    ]
  }
]

const developmentSidebar = [
  {
    text: 'Development',
    items: [
      { text: 'Overview', link: '/development/' },
      { text: 'C++ core', link: '/development/core' },
      { text: 'Architecture', link: '/development/architecture' },
      { text: 'Bindings', link: '/development/bindings' },
      { text: 'Build from source', link: '/development/build-from-source' },
      { text: 'Test matrix', link: '/development/test-matrix' },
      { text: 'Oracle contribution', link: '/development/oracle-contribution' },
      { text: 'Size budgets', link: '/development/size-budgets' },
      { text: 'Release checklist', link: '/development/release-checklist' }
    ]
  }
]

const jaStartSidebar = [
  {
    text: 'はじめる',
    items: [
      { text: '概要', link: '/ja/start/' },
      { text: '基本概念', link: '/ja/start/concepts' },
      { text: '実行入口を選ぶ', link: '/ja/start/choose-runtime' },
      { text: 'インストール', link: '/ja/start/install' },
      { text: '数式を評価する', link: '/ja/start/evaluate' },
      { text: 'ワークブックを再計算する', link: '/ja/start/recalculate' },
      { text: 'トラブルシュート', link: '/ja/start/troubleshooting' }
    ]
  },
  {
    text: '次のステップ',
    items: [
      { text: 'ユースケース', link: '/ja/tasks/' },
      { text: 'Formulon が必要な理由', link: '/ja/why' },
      { text: 'デモ', link: '/ja/demos' },
      { text: '用語集', link: '/ja/glossary' },
      { text: 'FAQ', link: '/ja/faq' }
    ]
  }
]

const jaUseCasesSidebar = [
  {
    text: 'ユースケース',
    items: [{ text: '概要', link: '/ja/tasks/' }]
  },
  {
    text: 'ファイルとセル',
    items: [
      { text: '開いて編集し保存する', link: '/ja/tasks/files' },
      { text: 'セルを読み書きする', link: '/ja/tasks/cells' },
      { text: '挿入と削除', link: '/ja/tasks/structure' }
    ]
  },
  {
    text: '数式',
    items: [
      { text: '数式と再計算', link: '/ja/tasks/formulas' },
      { text: '動的配列', link: '/ja/tasks/dynamic-arrays' },
      { text: 'テーブル', link: '/ja/tasks/tables' },
      { text: '名前の定義', link: '/ja/tasks/names' },
      { text: 'エラーと診断', link: '/ja/tasks/errors' }
    ]
  },
  {
    text: 'ワークブックの機能',
    items: [
      { text: 'ピボットテーブル', link: '/ja/tasks/pivots' },
      { text: 'グラフ', link: '/ja/tasks/charts' },
      { text: '条件付き書式', link: '/ja/tasks/conditional-formats' },
      { text: '入力規則とフィルター', link: '/ja/tasks/validation' },
      { text: '印刷', link: '/ja/tasks/printing' },
      { text: 'コメント', link: '/ja/tasks/comments' }
    ]
  },
  {
    text: '組み込み',
    items: [
      { text: 'ロケールとプロファイル', link: '/ja/tasks/locale' },
      { text: '独自 UI に描画する', link: '/ja/tasks/render' },
      { text: 'メインスレッドの外で動かす', link: '/ja/tasks/concurrency' }
    ]
  },
  {
    text: 'アプリケーション例',
    items: [
      { text: '概要', link: '/ja/scenarios/' },
      { text: 'ブラウザで開く', link: '/ja/scenarios/browser-upload' },
      { text: 'Node サービスで再計算', link: '/ja/scenarios/node-service' },
      { text: 'Python で一括再計算', link: '/ja/scenarios/python-batch' },
      { text: 'openpyxl で値が None', link: '/ja/scenarios/openpyxl-formula-values' },
      { text: 'CI で回帰検査', link: '/ja/scenarios/ci-regression' }
    ]
  }
]

const jaRuntimesSidebar = [
  {
    text: '実行環境',
    items: [
      { text: '概要', link: '/ja/runtimes/' },
      { text: 'WASM / ブラウザ', link: '/ja/runtimes/wasm' },
      { text: 'Python', link: '/ja/runtimes/python' },
      { text: 'Native Node', link: '/ja/runtimes/node-native' },
      { text: 'CLI', link: '/ja/runtimes/cli' }
    ]
  },
  {
    text: 'API リファレンス',
    items: [
      { text: '概要', link: '/ja/api/' },
      { text: 'API の規約', link: '/ja/guides/api-conventions' },
      { text: 'パッケージと API', link: '/ja/api/surfaces' },
      { text: 'C API', link: '/ja/api/c' },
      { text: 'WASM API', link: '/ja/api/wasm' },
      { text: 'Python API', link: '/ja/api/python' },
      { text: 'CLI リファレンス', link: '/ja/api/cli' },
      { text: 'シンボル索引', link: '/ja/api/index-symbols' },
      { text: 'アップグレード', link: '/ja/guides/upgrading' }
    ]
  }
]

const jaCompatibilitySidebar = [
  {
    text: '互換性',
    items: [
      { text: '概要', link: '/ja/compatibility/' },
      {
        text: '互換性をどこまで詰めているか',
        link: '/ja/compatibility/edge-cases',
        collapsed: false,
        items: [
          { text: '数値と丸め', link: '/ja/compatibility/edge-cases/numbers' },
          { text: '日付と時刻', link: '/ja/compatibility/edge-cases/dates' },
          { text: '空白・型変換・エラーの優先順位', link: '/ja/compatibility/edge-cases/coercion' },
          { text: 'ロケールと OS による文字列の違い', link: '/ja/compatibility/edge-cases/text' },
          { text: '検索・共通部分・スピル', link: '/ja/compatibility/edge-cases/lookup-spill' },
          { text: '編集と保存', link: '/ja/compatibility/edge-cases/workbook' },
          { text: '残っている差分', link: '/ja/compatibility/edge-cases/differences' },
          { text: '他のアプリケーションで確かめる', link: '/ja/compatibility/edge-cases/evaluate' }
        ]
      },
      { text: '数式カバレッジ', link: '/ja/compatibility/formula-coverage' },
      { text: 'ファイル形式サポート', link: '/ja/compatibility/file-format-support' },
      { text: 'ロケールプロファイル', link: '/ja/compatibility/locale-profiles' },
      { text: '文字列の比較と並べ替え', link: '/ja/compatibility/text-collation' },
      { text: 'エラーモデル', link: '/ja/compatibility/errors' }
    ]
  },
  {
    text: '検証のしくみ',
    items: [
      { text: '互換性モデル', link: '/ja/compatibility/model' },
      { text: 'Oracle テスト', link: '/ja/compatibility/oracle-testing' },
      { text: '対象外の機能', link: '/ja/compatibility/non-goals' }
    ]
  }
]

const jaWorkbookSidebar = [
  {
    text: 'ワークブック',
    items: [
      { text: '概要', link: '/ja/workbook/' },
      { text: 'ライフサイクル', link: '/ja/workbook/lifecycle' },
      { text: 'シート・セル・構造', link: '/ja/workbook/operations' },
      { text: '名前とリンク', link: '/ja/workbook/names-links' },
      { text: '書式と設定', link: '/ja/workbook/styles' },
      { text: 'ファイル形式', link: '/ja/workbook/file-formats' },
      { text: 'XLSB', link: '/ja/workbook/xlsb' }
    ]
  },
  {
    text: '数式',
    items: [
      { text: '数式エンジン', link: '/ja/workbook/formula-engine' },
      { text: '数式の言語', link: '/ja/workbook/language' },
      { text: '再計算', link: '/ja/workbook/recalculation' },
      { text: '計算設定', link: '/ja/workbook/calculation-settings' },
      { text: '動的配列', link: '/ja/workbook/dynamic-arrays' }
    ]
  },
  {
    text: 'ワークブックの機能',
    items: [
      { text: '表示とレイアウト', link: '/ja/workbook/presentation' },
      { text: 'テーブルと AutoFilter', link: '/ja/workbook/tables-autofilter' },
      { text: 'フィルターと入力規則', link: '/ja/workbook/filters-validation' },
      { text: '条件付き書式', link: '/ja/workbook/conditional-formats' },
      { text: 'コメントとメモ', link: '/ja/workbook/comments' },
      { text: '画像と描画', link: '/ja/workbook/images' },
      { text: '図形', link: '/ja/workbook/shapes' },
      { text: 'スライサー', link: '/ja/workbook/slicers' },
      { text: 'スパークライン', link: '/ja/workbook/sparklines' },
      { text: 'グラフ', link: '/ja/workbook/charts' },
      { text: 'ピボットテーブル', link: '/ja/workbook/pivots' },
      { text: 'ピボットキャッシュ', link: '/ja/workbook/pivot-caches' },
      { text: 'ピボットのフィールド設定', link: '/ja/workbook/pivot-fields' }
    ]
  }
]

const jaCellSidebar = [
  {
    text: 'formulon-cell',
    items: [
      { text: '概要', link: '/ja/cell/' },
      { text: 'フルデモ', link: '/ja/cell/demo' },
      { text: 'インストール', link: '/ja/cell/install' },
      { text: 'バンドラ設定', link: '/ja/cell/bundler' },
      { text: '埋め込みガイド', link: '/ja/cell/embedding' },
      { text: 'フレームワーク連携', link: '/ja/cell/frameworks' }
    ]
  },
  {
    text: '設定',
    items: [
      { text: '設定オプション', link: '/ja/cell/options' },
      { text: 'リボンツールバー', link: '/ja/cell/toolbar' },
      { text: 'モーダルと全画面表示', link: '/ja/cell/modals' },
      { text: 'テーマ設定', link: '/ja/cell/theming' },
      { text: 'プラットフォームと Mac UI', link: '/ja/cell/platform' }
    ]
  },
  {
    text: '言語',
    items: [
      { text: '言語切り替え', link: '/ja/cell/language-switching' },
      { text: '国際化（i18n）', link: '/ja/cell/i18n' }
    ]
  },
  {
    text: '拡張',
    items: [
      { text: 'グラフ', link: '/ja/cell/charts' },
      { text: 'セルの独自表示とホスト関数', link: '/ja/cell/custom-cells' },
      { text: '拡張機能', link: '/ja/cell/extensions' },
      { text: 'フックとコンポーザブル', link: '/ja/cell/hooks' },
      { text: 'ホスト連携', link: '/ja/cell/host-integration' }
    ]
  },
  {
    text: 'リファレンス',
    items: [
      { text: 'API 一覧', link: '/ja/cell/api' },
      { text: 'アップグレード', link: '/ja/cell/upgrading' }
    ]
  }
]

const jaMcpSidebar = [
  {
    text: 'formulon-mcp',
    items: [
      { text: '概要', link: '/ja/mcp/' },
      { text: 'インストール', link: '/ja/mcp/install' },
      { text: 'ワークフロー', link: '/ja/mcp/workflow' }
    ]
  },
  {
    text: 'ガイド',
    items: [
      { text: '帳票の作成', link: '/ja/mcp/authoring' },
      { text: 'レイアウトとプレビュー', link: '/ja/mcp/layout-preview' },
      { text: '画像・図形・テーマ', link: '/ja/mcp/drawings' },
      { text: '数式の監査', link: '/ja/mcp/formula-audit' },
      { text: 'テーブルとピボット', link: '/ja/mcp/tables-pivots' },
      { text: '条件付き書式と入力規則', link: '/ja/mcp/conditional-formats-validation' }
    ]
  },
  {
    text: 'リファレンス',
    items: [
      { text: 'ツール一覧', link: '/ja/mcp/tools' },
      { text: '高度な API 操作', link: '/ja/mcp/advanced' },
      { text: 'セキュリティモデル', link: '/ja/mcp/security' }
    ]
  }
]

const jaDevelopmentSidebar = [
  {
    text: '開発',
    items: [
      { text: '概要', link: '/ja/development/' },
      { text: 'C++ コア', link: '/ja/development/core' },
      { text: 'アーキテクチャ', link: '/ja/development/architecture' },
      { text: 'バインディング', link: '/ja/development/bindings' },
      { text: 'ソースからビルド', link: '/ja/development/build-from-source' },
      { text: 'テストマトリクス', link: '/ja/development/test-matrix' },
      { text: 'Oracle データの提供', link: '/ja/development/oracle-contribution' },
      { text: 'サイズ上限', link: '/ja/development/size-budgets' },
      { text: 'リリースチェックリスト', link: '/ja/development/release-checklist' }
    ]
  }
]

/** Prose for the per-locale llms.txt indexes; the page lists come from the nav/sidebar. */
const LLMS_LOCALES: LlmsLocale[] = [
  {
    key: 'root',
    prefix: '',
    title: 'Formulon',
    summary:
      'Headless Excel-compatible calculation engine for WebAssembly, native Node, Python, and the CLI. Opens a workbook, recalculates it, and reads the results back — with no spreadsheet application involved.',
    intro:
      'Formulon distributes the same C++ calculation core to browsers, Node services, Python batch jobs, and CI. This shared implementation helps keep results aligned across runtimes; validate the workbooks and compatibility profile you use. The links below point to the canonical HTML documentation.',
    overviewHeading: 'Key pages',
    homeText: 'Formulon home',
    alternate: {
      heading: 'Japanese (日本語)',
      items: [
        {
          text: '日本語版インデックス',
          link: '/ja/llms.txt',
          description: 'The same index in Japanese, covering the /ja/ documentation.'
        }
      ]
    }
  },
  {
    key: 'ja',
    prefix: '/ja',
    title: 'Formulon',
    summary:
      'WebAssembly・ネイティブ Node・Python・CLI に組み込めるヘッドレスな Excel 互換計算エンジン。ワークブックを開き、再計算し、結果を取り出す——表計算アプリを介さずに。',
    intro:
      'Formulon はブラウザ、Node サービス、Python の一括処理、CI で同じ C++ 計算コアを使い、実行環境間の差を抑えます。実際に使うワークブックと互換性プロファイルで検証してください。以下は日本語ドキュメントへのリンク一覧です。',
    overviewHeading: '主要ページ',
    homeText: 'Formulon トップ',
    alternate: {
      heading: 'English',
      items: [
        {
          text: 'English index',
          link: '/llms.txt',
          description: '英語ドキュメントを対象とした同じ構成のインデックス。'
        }
      ]
    }
  }
]

export default defineConfig({
  srcDir: 'src',
  appearance: true,
  title: 'Formulon',
  description:
    'Headless Excel-compatible calculation engine for WebAssembly, Native Node, Python, and CLI applications.',
  cleanUrls: true,

  markdown: {
    theme: { light: 'github-light', dark: 'github-dark' },
    // Shared with the search index, so a hit links to the id the page renders.
    anchor: { slugify: slugifyText },
    html: true,
    config(md) {
      // `{{ DOCS_VERSION }}` and the function counts come from facts.json, code fences included.
      const values = docsPlaceholders(facts)
      md.core.ruler.before('normalize', 'docs-placeholders', (state) => {
        state.src = expandPlaceholders(state.src, values)
      })
    }
  },

  sitemap: { hostname: siteUrl },

  async buildEnd(siteConfig) {
    generateLlmsTxt({
      siteUrl,
      srcDir: siteConfig.srcDir,
      outDir: siteConfig.outDir,
      cleanUrls: siteConfig.cleanUrls,
      site: siteConfig.site,
      locales: LLMS_LOCALES
    })
    await generateSearchIndexes({
      srcDir: siteConfig.srcDir,
      outDir: siteConfig.outDir,
      cacheDir: siteConfig.cacheDir,
      locales: SEARCH_LOCALES,
      defaultLocale: SEARCH_DEFAULT_LOCALE
    })
  },

  vite: {
    resolve: {
      // `@` points at the content root, so app-level code (the live-engine
      // demo components) sits beside the pages that embed it while
      // .vitepress/theme keeps only theme integration and presentation.
      alias: [
        ...demoPackageConfig.aliases,
        { find: '@', replacement: fileURLToPath(new URL('../src', import.meta.url)) }
      ]
    },
    plugins: [
      llmsDevPlugin({ siteUrl, locales: LLMS_LOCALES }),
      searchIndexDevPlugin({ locales: SEARCH_LOCALES, defaultLocale: SEARCH_DEFAULT_LOCALE }),
      {
        name: 'formulon-cross-origin-isolation',
        configureServer(server) {
          server.middlewares.use(applyCrossOriginIsolationHeaders)
        },
        configurePreviewServer(server) {
          server.middlewares.use(applyCrossOriginIsolationHeaders)
        }
      }
    ],
    server: {
      headers: {
        'Cross-Origin-Opener-Policy': 'same-origin',
        'Cross-Origin-Embedder-Policy': 'require-corp'
      },
      fs: {
        allow: ['..', '../..']
      }
    },
    preview: {
      headers: {
        'Cross-Origin-Opener-Policy': 'same-origin',
        'Cross-Origin-Embedder-Policy': 'require-corp'
      }
    },
    optimizeDeps: {
      include: ['zustand/vanilla'],
      exclude: ['@libraz/formulon', '@libraz/formulon-cell']
    },
    build: {
      target: 'es2022',
      chunkSizeWarningLimit: 3000,
      rollupOptions: {
        output: {
          manualChunks(id) {
            if (id.includes('/node_modules/katex/')) return 'katex'
            if (id.includes('/node_modules/dompurify/')) return 'dompurify'
          }
        }
      }
    },
    worker: {
      format: 'es'
    }
  },

  // Locale-independent only. Everything that differs per page or per language
  // (canonical, OGP, keywords, JSON-LD) is emitted from transformHead below.
  head: [
    ['link', { rel: 'icon', href: '/favicon.ico', sizes: '32x32' }],
    ['link', { rel: 'icon', type: 'image/svg+xml', href: '/favicon.svg' }],
    ['link', { rel: 'apple-touch-icon', href: '/apple-touch-icon.png' }],
    // Fonts are self-hosted from src/public/fonts (see scripts/fetch-fonts.mjs);
    // only the above-the-fold Latin faces are preloaded, never the lazily
    // matched CJK subsets. Both Outfit weights share one variable-font file.
    [
      'link',
      {
        rel: 'preload',
        as: 'font',
        type: 'font/woff2',
        href: '/fonts/outfit/latin.woff2',
        crossorigin: ''
      }
    ],
    [
      'link',
      {
        rel: 'preload',
        as: 'font',
        type: 'font/woff2',
        href: '/fonts/jetbrains-mono/latin.woff2',
        crossorigin: ''
      }
    ],
    ['meta', { property: 'og:site_name', content: 'Formulon' }],
    ['meta', { property: 'og:type', content: 'website' }]
  ],

  transformHead({ pageData, description }) {
    const lang = localeOf(pageData.relativePath)
    const seo = SEO[lang]
    const url = `${siteUrl}${routeOf(pageData.relativePath)}`
    const altLang: Locale = lang === 'ja' ? 'en' : 'ja'
    const altUrl = `${siteUrl}${alternateRoute(pageData.relativePath)}`
    const title = pageData.frontmatter.title || pageData.title || seo.title
    const desc = description || seo.description
    const image = ogImageOf(pageData.relativePath)

    return [
      ['link', { rel: 'canonical', href: url }],
      ['meta', { name: 'keywords', content: seo.keywords }],
      ['meta', { property: 'og:title', content: title }],
      ['meta', { property: 'og:description', content: desc }],
      ['meta', { property: 'og:url', content: url }],
      ['meta', { property: 'og:locale', content: lang }],
      ['meta', { property: 'og:locale:alternate', content: altLang }],
      ['meta', { property: 'og:image', content: image }],
      ['meta', { property: 'og:image:width', content: '1200' }],
      ['meta', { property: 'og:image:height', content: '630' }],
      ['meta', { name: 'twitter:card', content: 'summary_large_image' }],
      ['meta', { name: 'twitter:title', content: title }],
      ['meta', { name: 'twitter:description', content: desc }],
      ['meta', { name: 'twitter:image', content: image }],
      ['link', { rel: 'alternate', hreflang: lang, href: url }],
      ['link', { rel: 'alternate', hreflang: altLang, href: altUrl }],
      [
        'link',
        {
          rel: 'alternate',
          hreflang: 'x-default',
          href: `${siteUrl}${routeOf(pageData.relativePath.replace(/^ja\//, ''))}`
        }
      ],
      ['script', { type: 'application/ld+json' }, JSON.stringify(softwareApplicationJsonLd(lang))]
    ]
  },

  locales: {
    root: {
      label: 'English',
      lang: 'en',
      themeConfig: {
        nav: [
          { text: 'Start', link: '/start/' },
          { text: 'Use cases', link: '/tasks/', activeMatch: '^/(tasks|scenarios)/' },
          {
            text: 'Reference',
            activeMatch: '^/(workbook|api|guides|runtimes|compatibility)/',
            items: [
              { text: 'Workbook features', link: '/workbook/' },
              { text: 'API reference', link: '/api/' },
              { text: 'Runtimes', link: '/runtimes/' },
              { text: 'Compatibility', link: '/compatibility/' }
            ]
          },
          { text: 'Demos', link: '/demos' },
          {
            text: 'Products',
            items: [
              { text: 'formulon-cell', link: '/cell/' },
              { text: 'MCP server', link: '/mcp/' }
            ]
          },
          { text: 'Development', link: '/development/' },
          { text: 'FAQ', link: '/faq' },
          { text: docsVersionTag, items: [{ text: 'Changelog', link: changelogUrl }] }
        ],
        sidebar: {
          '/start/': startSidebar,
          '/guides/': runtimesSidebar,
          '/demos': startSidebar,
          '/tasks/': useCasesSidebar,
          '/scenarios/': useCasesSidebar,
          '/runtimes/': runtimesSidebar,
          '/api/': runtimesSidebar,
          '/workbook/': workbookSidebar,
          '/mcp/': mcpSidebar,
          '/cell/': cellSidebar,
          '/compatibility/': compatibilitySidebar,
          '/development/': developmentSidebar,
          '/why': startSidebar,
          '/faq': startSidebar,
          '/glossary': startSidebar
        },
        socialLinks: [{ icon: 'github', link: githubUrl }],
        footer: {
          message:
            'a personal project by <a href="https://libraz.net" target="_blank" rel="noopener">libraz</a>'
        }
      }
    },
    ja: {
      label: '日本語',
      lang: 'ja',
      description:
        'WebAssembly、Python、CLI、ネイティブ用途に組み込めるヘッドレスな Excel 互換計算エンジン。',
      themeConfig: {
        nav: [
          { text: 'はじめる', link: '/ja/start/' },
          { text: 'ユースケース', link: '/ja/tasks/', activeMatch: '^/ja/(tasks|scenarios)/' },
          {
            text: 'リファレンス',
            activeMatch: '^/ja/(workbook|api|guides|runtimes|compatibility)/',
            items: [
              { text: 'ワークブックの機能', link: '/ja/workbook/' },
              { text: 'API リファレンス', link: '/ja/api/' },
              { text: '実行環境', link: '/ja/runtimes/' },
              { text: '互換性', link: '/ja/compatibility/' }
            ]
          },
          { text: 'デモ', link: '/ja/demos' },
          {
            text: 'プロダクト',
            items: [
              { text: 'formulon-cell', link: '/ja/cell/' },
              { text: 'MCP サーバー', link: '/ja/mcp/' }
            ]
          },
          { text: '開発', link: '/ja/development/' },
          { text: 'FAQ', link: '/ja/faq' },
          { text: docsVersionTag, items: [{ text: 'Changelog', link: changelogUrl }] }
        ],
        sidebar: {
          '/ja/start/': jaStartSidebar,
          '/ja/guides/': jaRuntimesSidebar,
          '/ja/demos': jaStartSidebar,
          '/ja/tasks/': jaUseCasesSidebar,
          '/ja/scenarios/': jaUseCasesSidebar,
          '/ja/runtimes/': jaRuntimesSidebar,
          '/ja/api/': jaRuntimesSidebar,
          '/ja/workbook/': jaWorkbookSidebar,
          '/ja/mcp/': jaMcpSidebar,
          '/ja/cell/': jaCellSidebar,
          '/ja/compatibility/': jaCompatibilitySidebar,
          '/ja/development/': jaDevelopmentSidebar,
          '/ja/why': jaStartSidebar,
          '/ja/faq': jaStartSidebar,
          '/ja/glossary': jaStartSidebar
        },
        socialLinks: [{ icon: 'github', link: githubUrl }],
        footer: {
          message:
            'a personal project by <a href="https://libraz.net" target="_blank" rel="noopener">libraz</a>'
        }
      }
    }
  }
})
