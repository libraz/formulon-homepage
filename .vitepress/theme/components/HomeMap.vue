<script setup lang="ts">
import { useData } from 'vitepress'
import { computed } from 'vue'

type Entry = { text: string; link: string }
type Section = { key: string; title: string; description: string; link: string; links: Entry[] }

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')
const prefix = computed(() => (isJa.value ? '/ja' : ''))

const copy = computed(() =>
  isJa.value
    ? {
        section: 'Map',
        heading: 'ドキュメントの構成',
        body: '目的のセクションから入り、個別のページへ進めます。',
        also: 'そのほか',
        sections: [
          {
            key: 'Start',
            title: 'はじめる',
            description: 'インストールし、数式を 1 つ評価して、ワークブックを 1 つ再計算します。',
            link: '/start/',
            links: [
              { text: 'インストール', link: '/start/install' },
              { text: '数式を評価する', link: '/start/evaluate' },
              { text: 'ワークブックを再計算する', link: '/start/recalculate' },
              { text: '実行環境を選ぶ', link: '/start/choose-runtime' }
            ]
          },
          {
            key: 'Guides',
            title: 'ガイド',
            description: 'ファイル、数式、テーブル、ピボット、グラフの手順と機能の説明。',
            link: '/tasks/',
            links: [
              { text: 'アプリケーション例', link: '/scenarios/' },
              { text: 'ファイルの操作', link: '/tasks/files' },
              { text: '数式の操作', link: '/tasks/formulas' },
              { text: '再計算', link: '/workbook/recalculation' }
            ]
          },
          {
            key: 'Runtimes & API',
            title: '実行環境と API',
            description: '実行環境ごとの導入手順と、WASM・Python・CLI・C のリファレンス。',
            link: '/api/',
            links: [
              { text: 'WASM', link: '/api/wasm' },
              { text: 'Python', link: '/api/python' },
              { text: 'CLI', link: '/api/cli' },
              { text: 'シンボル索引', link: '/api/index-symbols' }
            ]
          },
          {
            key: 'Compatibility',
            title: '互換性',
            description: 'Excel と一致する範囲、残っている差分、検証の方法。',
            link: '/compatibility/',
            links: [
              { text: 'エッジケース', link: '/compatibility/edge-cases' },
              { text: '関数の対応状況', link: '/compatibility/formula-coverage' },
              { text: 'ファイル形式', link: '/compatibility/file-format-support' }
            ]
          },
          {
            key: 'formulon-cell',
            title: 'formulon-cell',
            description: 'Web アプリに埋め込む表計算 UI コンポーネント（ベータ版）。',
            link: '/cell/',
            links: [
              { text: 'デモ', link: '/cell/demo' },
              { text: 'インストール', link: '/cell/install' },
              { text: '埋め込み', link: '/cell/embedding' }
            ]
          },
          {
            key: 'MCP',
            title: 'MCP サーバー',
            description: 'AI エージェント向けのワークブック操作ツール。',
            link: '/mcp/',
            links: [
              { text: 'インストール', link: '/mcp/install' },
              { text: 'ワークフロー', link: '/mcp/workflow' },
              { text: 'ツール一覧', link: '/mcp/tools' }
            ]
          }
        ] as Section[],
        extra: [
          { text: 'Formulon が必要な理由', link: '/why' },
          { text: 'デモ', link: '/demos' },
          { text: 'FAQ', link: '/faq' },
          { text: '用語集', link: '/glossary' },
          { text: '開発', link: '/development/' }
        ] as Entry[]
      }
    : {
        section: 'Map',
        heading: 'Documentation map',
        body: 'Enter at the section you need, then go straight to the page.',
        also: 'Also',
        sections: [
          {
            key: 'Start',
            title: 'Start',
            description: 'Install, evaluate one formula, recalculate one workbook.',
            link: '/start/',
            links: [
              { text: 'Install', link: '/start/install' },
              { text: 'Evaluate a formula', link: '/start/evaluate' },
              { text: 'Recalculate a workbook', link: '/start/recalculate' },
              { text: 'Choose a runtime', link: '/start/choose-runtime' }
            ]
          },
          {
            key: 'Guides',
            title: 'Guides',
            description:
              'Task guides and feature pages for files, formulas, tables, pivots and charts.',
            link: '/tasks/',
            links: [
              { text: 'Applications', link: '/scenarios/' },
              { text: 'Files', link: '/tasks/files' },
              { text: 'Formulas', link: '/tasks/formulas' },
              { text: 'Recalculation', link: '/workbook/recalculation' }
            ]
          },
          {
            key: 'Runtimes & API',
            title: 'Runtimes & API',
            description: 'Setup per runtime and the symbol reference for WASM, Python, CLI and C.',
            link: '/api/',
            links: [
              { text: 'WASM', link: '/api/wasm' },
              { text: 'Python', link: '/api/python' },
              { text: 'CLI', link: '/api/cli' },
              { text: 'Symbol index', link: '/api/index-symbols' }
            ]
          },
          {
            key: 'Compatibility',
            title: 'Compatibility',
            description: 'What matches Excel, what differs, and how it is measured.',
            link: '/compatibility/',
            links: [
              { text: 'Edge cases', link: '/compatibility/edge-cases' },
              { text: 'Formula coverage', link: '/compatibility/formula-coverage' },
              { text: 'File format support', link: '/compatibility/file-format-support' }
            ]
          },
          {
            key: 'formulon-cell',
            title: 'formulon-cell',
            description: 'Spreadsheet UI components for web apps. Beta.',
            link: '/cell/',
            links: [
              { text: 'Demo', link: '/cell/demo' },
              { text: 'Install', link: '/cell/install' },
              { text: 'Embedding', link: '/cell/embedding' }
            ]
          },
          {
            key: 'MCP',
            title: 'MCP server',
            description: 'Workbook tools for AI agents.',
            link: '/mcp/',
            links: [
              { text: 'Install', link: '/mcp/install' },
              { text: 'Workflow', link: '/mcp/workflow' },
              { text: 'Tools', link: '/mcp/tools' }
            ]
          }
        ] as Section[],
        extra: [
          { text: 'Why Formulon', link: '/why' },
          { text: 'Demos', link: '/demos' },
          { text: 'FAQ', link: '/faq' },
          { text: 'Glossary', link: '/glossary' },
          { text: 'Development', link: '/development/' }
        ] as Entry[]
      }
)

const href = (link: string) => `${prefix.value}${link}`
</script>

<template>
  <section class="fln-map" aria-labelledby="fln-map-title">
    <div class="fln-start-inner">
      <header class="fln-start-header">
        <span class="fln-section-mark" data-volume="01">{{ copy.section }}</span>
        <h2 id="fln-map-title">{{ copy.heading }}</h2>
        <p>{{ copy.body }}</p>
      </header>
      <div class="fln-map-grid">
        <article v-for="item in copy.sections" :key="item.key" class="fln-map-card">
          <span class="fln-path-key">{{ item.key }}</span>
          <h3><a :href="href(item.link)">{{ item.title }}</a></h3>
          <p>{{ item.description }}</p>
          <ul>
            <li v-for="entry in item.links" :key="entry.link">
              <a :href="href(entry.link)">{{ entry.text }}</a>
            </li>
          </ul>
        </article>
      </div>
      <p class="fln-map-also">
        <span>{{ copy.also }}</span>
        <template v-for="entry in copy.extra" :key="entry.link">
          <a :href="href(entry.link)">{{ entry.text }}</a>
        </template>
      </p>
    </div>
  </section>
</template>
