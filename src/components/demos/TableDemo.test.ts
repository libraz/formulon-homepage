import { expect, it } from 'vitest'
import { nextTick } from 'vue'
import { captureMounts, mountDemo, ready } from '../../test/cellHarness'
import { lang } from '../../test/siteData'
import TableDemo from './TableDemo.vue'

it('toggles the header and total rows, inserts above the selection and keeps the readouts current', async () => {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(TableDemo)
  await expect
    .poll(() => wrapper.find('.demo-frame').attributes('data-state'), { timeout: 10000 })
    .toBe('ready')
  await ready(wrapper)
  await expect.poll(() => wrapper.find('[data-testid="table-range"]').exists()).toBe(true)

  const readout = (testId: string) => wrapper.find(`[data-testid="${testId}"]`).text()
  const control = (testId: string) => wrapper.find<HTMLInputElement>(`[data-testid="${testId}"]`)
  const sheet = instances[0]

  // The seed is a real table: header on, totals off, and the reference is #REF!.
  expect(readout('table-range')).toBe('A1:B4')
  expect(control('toggle-header').element.checked).toBe(true)
  expect(control('toggle-totals').element.checked).toBe(false)
  expect(readout('totals-value')).toBe('#REF!')
  expect(readout('sum-value')).toBe(String(120 + 90 + 75))
  expect(sheet.workbook.sheet(0).listTables()).toHaveLength(1)

  // The header row is not a data row, so nothing can go above it.
  sheet.selection.set('A1')
  await expect.poll(() => control('insert').element.disabled).toBe(true)
  expect(wrapper.find('[data-testid="insert-hint"]').exists()).toBe(true)

  await control('toggle-totals').setValue(true)
  expect(readout('last-call')).toBe('update({ totalsRow: true })')
  expect(readout('table-range')).toBe('A1:B5')
  expect(readout('totals-value')).toBe(String(120 + 90 + 75))

  // The total row is not a data row either.
  sheet.selection.set('B5')
  await expect.poll(() => control('insert').element.disabled).toBe(true)

  sheet.selection.set('B3')
  await expect.poll(() => control('insert').element.disabled).toBe(false)
  await control('insert').trigger('click')
  expect(readout('last-call')).toBe("insertCells('A3:B3', CellShift.Down)")
  expect(readout('table-range')).toBe('A1:B6')
  expect(readout('sum-value')).toBe(String(120 + 90 + 75))

  sheet.applyChanges([{ at: 'B3', input: '10' }], { history: 'record' })
  await expect.poll(() => readout('totals-value')).toBe(String(120 + 10 + 90 + 75))

  await control('toggle-header').setValue(false)
  expect(readout('last-call')).toBe('update({ headerRow: false })')
  expect(readout('table-range')).toBe('A2:B6')

  await control('toggle-totals').setValue(false)
  expect(readout('table-range')).toBe('A2:B5')
  expect(readout('totals-value')).toBe('#REF!')

  lang.value = 'ja'
  await nextTick()
  expect(wrapper.find('.demo-frame__title').text()).toContain('テーブル')
  expect(wrapper.text()).toContain('ヘッダー行')
  lang.value = 'en'
  await nextTick()
  wrapper.unmount()
})
