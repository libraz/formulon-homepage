import { expect, it } from 'vitest'
import { nextTick } from 'vue'
import { mountDemo } from '../../test/cellHarness'
import { lang } from '../../test/siteData'
import TableDemo from './TableDemo.vue'

it('creates a table, toggles its rows and keeps the totals reference current', async () => {
  const wrapper = mountDemo(TableDemo)
  await expect
    .poll(() => wrapper.find('.demo-frame').attributes('data-state'), { timeout: 10000 })
    .toBe('ready')

  const readout = (testId: string) => wrapper.find(`[data-testid="${testId}"]`).text()
  const click = (testId: string) => wrapper.find(`[data-testid="${testId}"]`).trigger('click')

  expect(readout('table-range')).toBe('none yet')
  expect(wrapper.find<HTMLButtonElement>('[data-testid="insert"]').element.disabled).toBe(true)

  await click('create')
  expect(readout('table-range')).toBe('A1:B4')
  expect(readout('header-state')).toBe('on')
  expect(readout('totals-state')).toBe('off')
  expect(readout('reference')).toBe('=B4')

  await click('toggle-totals')
  expect(readout('table-range')).toBe('A1:B5')
  expect(readout('totals-value')).toBe(String(120 + 90 + 75))

  await click('insert')
  expect(readout('last-call')).toBe('insertRows(1)')
  expect(readout('table-range')).toBe('A1:B6')
  expect(readout('reference')).toBe('=B5')
  expect(readout('sum-value')).toBe(String(120 + 90 + 75))

  const edited = wrapper.find<HTMLInputElement>('[data-addr="B3"] input')
  await edited.setValue('10')
  await edited.trigger('change')
  expect(readout('totals-value')).toBe(String(120 + 10 + 90 + 75))

  await click('toggle-header')
  expect(readout('header-state')).toBe('off')
  expect(readout('table-range')).toBe('A2:B6')

  await click('toggle-totals')
  expect(readout('totals-state')).toBe('off')
  expect(readout('table-range')).toBe('A2:B5')
  expect(readout('totals-value')).not.toBe(String(120 + 10 + 90 + 75))

  lang.value = 'ja'
  await nextTick()
  expect(wrapper.find('.demo-frame__title').text()).toContain('テーブル')
  expect(readout('header-state')).toBe('なし')
  lang.value = 'en'
  await nextTick()
  wrapper.unmount()
})
