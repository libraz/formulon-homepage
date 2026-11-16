<script setup lang="ts">
import { useData } from 'vitepress'
import { computed } from 'vue'
import {
  DOCS_VERSION,
  FUNCTION_COUNT,
  FUNCTION_IMPLEMENTED,
  FUNCTION_STUBS,
  MCP_TOOL_COUNT
} from '@/data/facts'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')

type Stat = { value: string; label: string }

const copy = computed(() =>
  isJa.value
    ? {
        masthead: 'Formulon',
        eyebrow: 'Headless Spreadsheet Engine',
        claim: 'アプリや自動化、AI\u00a0エージェントから Excel ワークブックを計算するエンジン',
        sub: 'Formulon は同じ C++17 計算エンジンを WebAssembly、Python、Native Node、CLI、MCP から使えます。Excel や Microsoft のランタイム、COM 自動化なしで .xlsx / .xlsb を読み込み、数式を評価・再計算して保存できます。ブラウザ向けの表計算 UI は formulon-cell が同じエンジンの上で提供します。',
        primary: { text: 'クイックスタート', link: '/ja/start/install' },
        secondary: { text: 'Formulon を選ぶ理由', link: '/ja/why' },
        tertiary: { text: 'ユースケースを見る', link: '/ja/tasks/' },
        demo: { text: 'デモを試す', link: '/ja/demos' },
        stats: [
          { value: `v${DOCS_VERSION}`, label: 'ドキュメント対象' },
          {
            value: `${FUNCTION_IMPLEMENTED} / ${FUNCTION_COUNT}`,
            label: 'ローカル実装 / 認識対象'
          },
          { value: String(MCP_TOOL_COUNT), label: 'MCP ツール' }
        ] as Stat[],
        coverageNote: `残り ${FUNCTION_STUBS} 件は Copilot、クラウド Python、画像取得、株価取得、CUBE 接続など外部サービス依存です。`,
        coverageLink: { text: '理由を見る', link: '/ja/compatibility/formula-coverage' },
        flow: ['読み込み', '再計算', '保存形式へ変換', '出力'],
        sheetTitle: 'quarterly-plan.xlsx',
        stamp: '検証済み',
        cells: [
          ['Region', 'Q1', 'Q2', 'Δ'],
          ['Tokyo', '128', '144', '=C2-B2'],
          ['Osaka', '81', '79', '=C3-B3'],
          ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)', '=C4-B4']
        ],
        result: 'Excel なしで再計算',
        resultMeta: 'validated · local recalc'
      }
    : {
        masthead: 'Formulon',
        eyebrow: 'Headless Spreadsheet Engine',
        claim: 'A workbook calculation platform for apps, automation, and AI agents.',
        sub: 'Formulon ships one C++17 calculation core across WASM, Python, Native Node, CLI, and MCP so applications can read, evaluate, recalculate, and write .xlsx / .xlsb files without Excel, Microsoft runtimes, or COM automation. For a spreadsheet UI in the browser, formulon-cell builds on the same engine.',
        primary: { text: 'Quick Start', link: '/start/install' },
        secondary: { text: 'Why Formulon', link: '/why' },
        tertiary: { text: 'Browse use cases', link: '/tasks/' },
        demo: { text: 'Try the live demos', link: '/demos' },
        stats: [
          { value: `v${DOCS_VERSION}`, label: 'Documentation target' },
          {
            value: `${FUNCTION_IMPLEMENTED} / ${FUNCTION_COUNT}`,
            label: 'Local / recognized functions'
          },
          { value: String(MCP_TOOL_COUNT), label: 'MCP tools' }
        ] as Stat[],
        coverageNote: `The remaining ${FUNCTION_STUBS} require external services such as Copilot, cloud Python, image fetch, market data, or CUBE connections.`,
        coverageLink: { text: 'See why', link: '/compatibility/formula-coverage' },
        flow: ['parse', 'recalc', 'serialize', 'export'],
        sheetTitle: 'quarterly-plan.xlsx',
        stamp: 'Verified',
        cells: [
          ['Region', 'Q1', 'Q2', 'Δ'],
          ['Tokyo', '128', '144', '=C2-B2'],
          ['Osaka', '81', '79', '=C3-B3'],
          ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)', '=C4-B4']
        ],
        result: 'Recalculated without Excel',
        resultMeta: 'validated · local recalc'
      }
)

const flowLabel = (i: number) => String(i + 1).padStart(2, '0')
</script>

<template>
  <section class="fln-hero" aria-labelledby="fln-wordmark">
    <div class="fln-hero-inner">
      <div class="fln-hero-copy">
        <p class="fln-eyebrow">{{ copy.eyebrow }}</p>
        <h1 id="fln-wordmark" class="fln-wordmark">Formulon</h1>
        <p class="fln-claim">{{ copy.claim }}</p>
        <p class="fln-sub">{{ copy.sub }}</p>
        <div class="fln-actions">
          <a :href="copy.primary.link" class="fln-cta fln-cta-primary"
            >{{ copy.primary.text }}<span aria-hidden="true">→</span></a
          >
          <a :href="copy.secondary.link" class="fln-cta fln-cta-secondary">{{
            copy.secondary.text
          }}</a>
        </div>
        <div class="fln-actions-links">
          <a :href="copy.demo.link" class="fln-cta-link">{{ copy.demo.text }}</a>
          <a :href="copy.tertiary.link" class="fln-cta-link">{{ copy.tertiary.text }}</a>
        </div>
      </div>

      <aside class="fln-workbench" :aria-label="isJa ? 'ワークブックの再計算例' : 'Workbook recalculation preview'">
        <header class="fln-workbench-bar">
          <span class="fln-marks" aria-hidden="true"
            ><span></span><span></span><span></span
          ></span>
          <strong>{{ copy.sheetTitle }}</strong>
          <span class="fln-stamp">{{ copy.stamp }}</span>
        </header>
        <div class="fln-pipeline" aria-hidden="true">
          <span v-for="(step, i) in copy.flow" :key="step"
            ><b>{{ flowLabel(i) }}</b>{{ step }}</span
          >
        </div>
        <div class="fln-sheet" role="table" :aria-label="isJa ? '表計算の例' : 'Spreadsheet sample'">
          <div v-for="(row, r) in copy.cells" :key="r" class="fln-sheet-row" role="row">
            <span
              v-for="(cell, c) in row"
              :key="`${r}-${c}`"
              :class="{ formula: cell.startsWith('=') }"
              >{{ cell }}</span
            >
          </div>
        </div>
        <footer class="fln-result">
          <span class="fln-result-mark" aria-hidden="true"></span>
          <span class="fln-result-text">{{ copy.result }}</span>
          <span class="fln-result-meta">{{ copy.resultMeta }}</span>
        </footer>
      </aside>
    </div>

    <dl class="fln-ledger">
      <div v-for="stat in copy.stats" :key="stat.label" class="fln-ledger-row">
        <dt class="fln-ledger-val">{{ stat.value }}</dt>
        <dd class="fln-ledger-key">{{ stat.label }}</dd>
      </div>
    </dl>
    <p class="fln-coverage-note">
      {{ copy.coverageNote }}
      <a :href="copy.coverageLink.link">{{ copy.coverageLink.text }}</a>
    </p>
  </section>
</template>
