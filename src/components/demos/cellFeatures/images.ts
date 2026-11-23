import { getEngine } from '../engine'
import type { CellFeatureScenario } from './types'

const SIZE = 32
const ALT = 'A sun over a hill'

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
  return c >>> 0
})

const crc32 = (bytes: Uint8Array) => {
  let c = 0xffffffff
  for (const b of bytes) c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}

const be32 = (n: number) => [(n >>> 24) & 0xff, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff]

const chunk = (type: string, data: number[]) => {
  const body = [...[...type].map((ch) => ch.charCodeAt(0)), ...data]
  return [...be32(data.length), ...body, ...be32(crc32(Uint8Array.from(body)))]
}

/** A 32 x 32 RGB PNG of a sun over a hill, built in code with stored (uncompressed) deflate. */
const samplePng = () => {
  const raw: number[] = []
  for (let y = 0; y < SIZE; y++) {
    raw.push(0)
    for (let x = 0; x < SIZE; x++) {
      const sun = (x - 21) ** 2 + (y - 11) ** 2 <= 36
      const hill = y > 22 + Math.round(2 * Math.sin(x / 4))
      raw.push(...(sun ? [255, 196, 0] : hill ? [76, 160, 90] : [120, 180, 235]))
    }
  }
  let a = 1
  let b = 0
  for (const v of raw) {
    a = (a + v) % 65521
    b = (b + a) % 65521
  }
  const len = raw.length
  const zlib = [
    0x78,
    0x01,
    1,
    len & 0xff,
    len >>> 8,
    ~len & 0xff,
    (~len >>> 8) & 0xff,
    ...raw,
    ...be32(((b << 16) | a) >>> 0)
  ]
  const header = [...be32(SIZE), ...be32(SIZE), 8, 2, 0, 0, 0]
  return Uint8Array.from([
    0x89,
    0x50,
    0x4e,
    0x47,
    0x0d,
    0x0a,
    0x1a,
    0x0a,
    ...chunk('IHDR', header),
    ...chunk('IDAT', zlib),
    ...chunk('IEND', [])
  ])
}

const scenario: CellFeatureScenario = {
  tab: 'insert',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Product', 'Photo', 'Price'],
      ['Desk lamp', null, 24],
      ['Notebook', null, 6]
    ])
    ws.setColumnWidth('A:A', 14)
    ws.setColumnWidth('B:B', 12)
    ws.setRowHeight('2', 36)
    wb.recalc()
  },
  play: [
    {
      control: 'pictureInsert',
      range: 'B2',
      run: async ({ wb }) => {
        const { AnchorEditAs, AnchorKind } = (await getEngine()).formulon
        wb.sheet(0).addPicture(samplePng(), {
          name: 'Desk lamp',
          anchor: {
            kind: AnchorKind.TwoCell,
            editAs: AnchorEditAs.TwoCell,
            fromRow: 1,
            fromCol: 1,
            toRow: 2,
            toCol: 2
          }
        })
      }
    },
    {
      control: 'formatCellsHome',
      range: 'B1',
      run: ({ wb }) => {
        const ws = wb.sheet(0)
        ws.setColumnWidth('B:B', 24)
        // The grid lays pictures out again on a drawing change, not on a column resize.
        ws.listPictures()[0]?.update({ description: ALT })
      }
    },
    {
      control: 'formatCellsHome',
      range: 'A2',
      run: ({ wb }) => {
        const ws = wb.sheet(0)
        ws.setRowHeight('2', 72)
        ws.listPictures()[0]?.update({ description: `${ALT}.` })
      }
    }
  ],
  copy: {
    en: {
      title: 'Insert a picture that moves and sizes with cells',
      body: 'B2 is the photo cell of the first product. A picture is anchored to the cells under its corners, so changing those cells moves and resizes it.',
      steps: [
        'Select B2 and choose Insert > Pictures. The picture fills B2, with its corners on the cell edges.',
        'Choose Home > Format > Column Width and widen column B. The picture stretches with the column.',
        'Choose Home > Format > Row Height and make row 2 taller. The picture grows with the row.'
      ]
    },
    ja: {
      title: 'セルに合わせて移動・サイズ変更する画像を挿入する',
      body: 'B2 は最初の商品の写真を入れるセルです。画像は四隅の下にあるセルに固定されるため、そのセルを変更すると画像も移動やサイズ変更をします。',
      steps: [
        'B2 を選択し、挿入 → 画像を選びます。画像は B2 を埋め、四隅がセルの境界に合います。',
        'ホーム → 書式 → 列の幅を選び、B 列を広げます。画像は列に合わせて横に伸びます。',
        'ホーム → 書式 → 行の高さを選び、2 行目を高くします。画像は行に合わせて縦に伸びます。'
      ]
    }
  }
}

export default scenario
