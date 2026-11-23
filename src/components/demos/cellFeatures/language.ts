import { setDemoLocale } from '../engine'
import type { CellFeatureScenario } from './types'

/** The language the page is shown in, which the sheet starts in. */
const pageLocale = () => (document.documentElement.lang.startsWith('ja') ? 'ja' : 'en')

const scenario: CellFeatureScenario = {
  tab: 'formulas',
  height: 300,
  seed: (wb) => {
    const ws = wb.sheet(0)
    ws.setValues('A1', [[1], [2], [2.5]])
    ws.setFormula('B1', '=SUM(A1:A3)')
    ws.setFormula('B2', '=IF(A2>1,"yes","no")')
    wb.recalc()
  },
  copy: {
    en: {
      title: 'See a formula in another language',
      body: 'B1 and B2 hold formulas stored with English function names. The sheet shows them, and the numbers, in the spelling of its active language.',
      steps: [
        'Select B1 and read its formula in the formula bar.',
        'Switch the sheet to German. The ribbon labels change, the formula bar reads =SUMME(A1:A3), and the value in B1 is written 5,5.',
        'Switch back to the page language. The same stored formulas show in their original spelling.'
      ]
    },
    ja: {
      title: '別の言語で数式を表示する',
      body: 'B1 と B2 の数式は、英語の関数名で保存されています。シートは、数式も数値も使用中の言語の表記で表示します。',
      steps: [
        'B1 を選択して、数式バーで数式を読みます。',
        'シートをドイツ語に切り替えます。リボンの表示が変わり、数式バーは =SUMME(A1:A3) になり、B1 の値は 5,5 と表記されます。',
        'ページの言語に戻します。保存された同じ数式が、元の表記に戻ります。'
      ]
    }
  },
  play: [
    {
      range: 'B1',
      run: () => {}
    },
    {
      run: ({ instance }) => {
        setDemoLocale(instance, 'de')
      }
    },
    {
      run: ({ instance }) => {
        setDemoLocale(instance, pageLocale())
      }
    }
  ]
}

export default scenario
