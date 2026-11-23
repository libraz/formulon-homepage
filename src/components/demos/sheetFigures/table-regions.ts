import { getEngine } from '../engine'
import type { SheetFigure } from './types'

const figure: SheetFigure = {
  height: 150,
  seed: async (wb) => {
    const { TableTotalsRowFunction } = (await getEngine()).formulon
    const ws = wb.sheet(0)
    ws.setValues('A1', [
      ['Region', 'Sales'],
      ['East', 120],
      ['West', 90]
    ])
    ws.setColumnWidth('A:B', 14)
    ws.addTable({ range: 'A1:B3', name: 'Sales' })
    wb.table('Sales').update({
      totalsRow: true,
      columns: [{ totalsRowLabel: 'Total' }, { totalsRowFunction: TableTotalsRowFunction.Sum }]
    })
    wb.recalc()
  },
  copy: {
    en: {
      title: 'The rows of a table with a totals row',
      body: 'The table Sales covers A1:B4. Sales[#All] is all of A1:B4, Sales[#Headers] is the header row A1:B1, Sales[#Data] (or Sales alone) is the data body A2:B3, and Sales[#Totals] is the totals row A4:B4. Sales[Sales] is B2:B3, and Sales[@Sales] in a formula on row 3 is B3. Sales[#Totals] returns #REF! while the totals row is off, and Sales[#Headers] while the header row is off.'
    },
    ja: {
      title: '集計行があるテーブルの行',
      body: 'テーブル Sales は A1:B4 にあります。Sales[#All] は A1:B4 全体、Sales[#Headers] は見出し行の A1:B1、Sales[#Data]（Sales だけでも可）はデータ本体の A2:B3、Sales[#Totals] は集計行の A4:B4 です。Sales[Sales] は B2:B3 で、3 行目の数式での Sales[@Sales] は B3 です。集計行がオフの間は Sales[#Totals] が、見出し行がオフの間は Sales[#Headers] が #REF! を返します。'
    }
  }
}

export default figure
