<script setup lang="ts">
/**
 * DrawingAnchorDemo — the three drawing anchor kinds side by side: which cells
 * or offsets place the object, which keys the anchor takes, whether
 * `addPicture` can insert it, and which `update` patches it refuses.
 *
 * Static: every line restates the comments-and-images page; no engine runs.
 */
import { useData } from 'vitepress'
import { computed, ref } from 'vue'
import DiagramGrid from '../../../.vitepress/theme/components/DiagramGrid.vue'

type Kind = 'oneCell' | 'twoCell' | 'absolute'

const { lang } = useData()
const isJa = computed(() => lang.value === 'ja')
const kind = ref<Kind>('oneCell')

interface Copy {
  label: string
  title: string
  regions: { range: string; label: string; tone: 'card' | 'alt' | 'outline' }[]
  marks: { cell: string; text: string }[]
  placedBy: string
  keys: string
  insert: string
  refused: string[]
}

const COPY: Record<'en' | 'ja', Record<Kind, Copy>> = {
  en: {
    oneCell: {
      label: 'One-cell',
      title: 'One-cell anchor',
      regions: [
        { range: 'B2:C3', label: 'B2:C3: the extent from widthEmu and heightEmu', tone: 'outline' },
        { range: 'B2', label: 'B2: the from cell plus the offsets', tone: 'alt' }
      ],
      marks: [{ cell: 'B2', text: 'from' }],
      placedBy: 'The from cell and its offsets; widthEmu and heightEmu give the size.',
      keys: 'fromRow, fromCol, the offsets, widthEmu, heightEmu',
      insert:
        "Yes. A picture added without a kind is one-cell; a zero width or height uses the image's pixel size.",
      refused: ['A to* key', 'An absolute kind']
    },
    twoCell: {
      label: 'Two-cell',
      title: 'Two-cell anchor',
      regions: [
        { range: 'B2:D4', label: 'B2:D4: the box from the from to the to cell', tone: 'card' },
        { range: 'B2', label: 'B2: the from cell plus its offsets', tone: 'alt' },
        { range: 'D4', label: 'D4: the to cell plus its offsets', tone: 'alt' }
      ],
      marks: [
        { cell: 'B2', text: 'from' },
        { cell: 'D4', text: 'to' }
      ],
      placedBy:
        'The from and to cells with their offsets; editAs sets how the object follows edits.',
      keys: 'fromRow, fromCol, toRow, toCol, the offsets, editAs',
      insert: 'Yes.',
      refused: ['A size (an anchor read back unchanged has its size ignored)', 'An absolute kind']
    },
    absolute: {
      label: 'Absolute',
      title: 'Absolute anchor',
      regions: [
        {
          range: 'B2:C3',
          label: 'B2:C3: placed by offsets from A1, sized by widthEmu and heightEmu',
          tone: 'outline'
        }
      ],
      marks: [{ cell: 'A1', text: 'A1' }],
      placedBy:
        'The offsets from A1 give the position and the size gives the extent; no cell corners.',
      keys: 'The offsets, widthEmu, heightEmu',
      insert: 'No. An absolute anchor can be read and updated, not inserted.',
      refused: ['A non-zero fromRow or fromCol']
    }
  },
  ja: {
    oneCell: {
      label: '1 セル',
      title: '1 セルアンカー',
      regions: [
        { range: 'B2:C3', label: 'B2:C3: widthEmu と heightEmu で決まる範囲', tone: 'outline' },
        { range: 'B2', label: 'B2: from セルとオフセット', tone: 'alt' }
      ],
      marks: [{ cell: 'B2', text: 'from' }],
      placedBy: 'from セルとオフセットで位置が、widthEmu と heightEmu で大きさが決まります。',
      keys: 'fromRow、fromCol、オフセット、widthEmu、heightEmu',
      insert:
        'できます。kind を省いて追加した画像は 1 セルアンカーになり、幅か高さが 0 なら画像のピクセルサイズを使います。',
      refused: ['to* のキー', '絶対位置の kind']
    },
    twoCell: {
      label: '2 セル',
      title: '2 セルアンカー',
      regions: [
        { range: 'B2:D4', label: 'B2:D4: from から to セルまでの範囲', tone: 'card' },
        { range: 'B2', label: 'B2: from セルとオフセット', tone: 'alt' },
        { range: 'D4', label: 'D4: to セルとオフセット', tone: 'alt' }
      ],
      marks: [
        { cell: 'B2', text: 'from' },
        { cell: 'D4', text: 'to' }
      ],
      placedBy:
        'from と to のセルとそれぞれのオフセットで決まります。editAs で編集への追従のしかたが決まります。',
      keys: 'fromRow、fromCol、toRow、toCol、オフセット、editAs',
      insert: 'できます。',
      refused: [
        '大きさ（読み取ったアンカーをそのまま渡した場合、大きさは無視されます）',
        '絶対位置の kind'
      ]
    },
    absolute: {
      label: '絶対位置',
      title: '絶対位置アンカー',
      regions: [
        {
          range: 'B2:C3',
          label: 'B2:C3: A1 からのオフセットで位置、widthEmu と heightEmu で大きさ',
          tone: 'outline'
        }
      ],
      marks: [{ cell: 'A1', text: 'A1' }],
      placedBy: 'A1 からのオフセットで位置が、大きさで範囲が決まります。セルの角は持ちません。',
      keys: 'オフセット、widthEmu、heightEmu',
      insert: 'できません。絶対位置アンカーは読み取りと更新はできますが、挿入はできません。',
      refused: ['0 以外の fromRow または fromCol']
    }
  }
}

const KINDS: Kind[] = ['oneCell', 'twoCell', 'absolute']
const copy = computed(() => COPY[isJa.value ? 'ja' : 'en'])
const current = computed(() => copy.value[kind.value])
const headings = computed(() =>
  isJa.value
    ? {
        picker: 'アンカーの種類',
        placedBy: '位置と大きさ',
        keys: 'キー',
        insert: 'addPicture で挿入',
        refused: 'update が InvalidArgument を返すもの'
      }
    : {
        picker: 'Anchor kind',
        placedBy: 'Placed by',
        keys: 'Keys',
        insert: 'Inserted by addPicture',
        refused: 'update throws InvalidArgument for'
      }
)
</script>

<template>
  <div class="demo-frame anchor-demo">
    <div class="demo-segment" role="tablist" :aria-label="headings.picker">
      <button
        v-for="id in KINDS"
        :key="id"
        type="button"
        role="tab"
        class="demo-segment__item"
        :class="{ 'is-active': kind === id }"
        :aria-selected="kind === id"
        @click="kind = id"
      >
        {{ copy[id].label }}
      </button>
    </div>
    <DiagramGrid :panels="[{ title: current.title, regions: current.regions, marks: current.marks }]" />
    <dl class="anchor-demo__facts">
      <dt>{{ headings.placedBy }}</dt>
      <dd>{{ current.placedBy }}</dd>
      <dt>{{ headings.keys }}</dt>
      <dd>{{ current.keys }}</dd>
      <dt>{{ headings.insert }}</dt>
      <dd>{{ current.insert }}</dd>
      <dt>{{ headings.refused }}</dt>
      <dd>
        <ul>
          <li v-for="item in current.refused" :key="item">{{ item }}</li>
        </ul>
      </dd>
    </dl>
  </div>
</template>

<style scoped>
.anchor-demo {
  display: flex;
  flex-direction: column;
  gap: 0.75rem;
  margin: 1.25rem 0;
  padding: 0.9rem;
  border: 1px solid var(--color-border-default);
  border-radius: var(--radius-md, 10px);
}

/* The figure keeps its own margin elsewhere; inside the panel the gap spaces it. */
.anchor-demo :deep(figure) {
  margin: 0;
}

.anchor-demo__facts {
  display: grid;
  grid-template-columns: minmax(9rem, max-content) 1fr;
  gap: 0.35rem 1rem;
  margin: 0;
  font-size: var(--demo-fs-body);
}

.anchor-demo__facts dt {
  color: var(--color-text-tertiary);
}

.anchor-demo__facts dd {
  margin: 0;
  color: var(--color-text-primary);
}

.anchor-demo__facts ul {
  margin: 0;
  padding-left: 1.1rem;
}

/* VitePress sizes list items for prose; here they sit in the panel's type scale. */
.anchor-demo__facts li {
  margin: 0;
  font-size: inherit;
  line-height: inherit;
}

@media (max-width: 560px) {
  .anchor-demo__facts {
    grid-template-columns: 1fr;
  }

  .anchor-demo__facts dd {
    margin-bottom: 0.4rem;
  }
}
</style>
