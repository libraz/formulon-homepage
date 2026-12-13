import { expect, it } from 'vitest'
import { nextTick } from 'vue'
import { mountDemo } from '../../test/cellHarness'
import { lang } from '../../test/siteData'
import HostFunctionDemo from './HostFunctionDemo.vue'

it('shows #BUSY! until an asynchronous answer arrives and a recalculation publishes it', async () => {
  const wrapper = mountDemo(HostFunctionDemo)
  await expect
    .poll(() => {
      const frame = wrapper.find('.demo-frame')
      return frame.attributes('data-state') === 'error'
        ? frame.find('.demo-frame__panel--error').text()
        : frame.attributes('data-state')
    })
    .toBe('ready')

  const value = (address: string) => wrapper.find(`[data-testid="value-${address}"]`).text()
  const status = () => wrapper.find('[data-testid="status"]').text()
  const recalc = () => wrapper.find('[data-testid="recalc"]').trigger('click')

  expect(value('A1')).toBe('EUR')
  expect(value('B1')).toBe('90')
  expect(value('B2')).toBe('#BUSY!')
  expect(value('B3')).toBe('#BUSY!')
  expect(status()).toBe('A call is waiting for its answer.')

  await expect
    .poll(status, { timeout: 5000 })
    .toBe('An answer has arrived. Recalculate to show it.')
  expect(value('B2')).toBe('#BUSY!')
  await recalc()
  expect(value('B2')).toBe('1.08')
  expect(value('B3')).toBe('97.2')
  expect(status()).toBe('No call is waiting.')

  await wrapper.find('[data-testid="currency-XYZ"]').trigger('click')
  expect(value('A1')).toBe('XYZ')
  expect(value('B2')).toBe('#BUSY!')
  await expect
    .poll(status, { timeout: 5000 })
    .toBe('An answer has arrived. Recalculate to show it.')
  await recalc()
  expect(value('B2')).toBe('#VALUE!')
  expect(value('B3')).toBe('#VALUE!')

  lang.value = 'ja'
  await nextTick()
  expect(wrapper.find('.demo-frame__title').text()).toBe('同期と非同期のホスト関数')
  expect(status()).toBe('待っている呼び出しはありません。')
  lang.value = 'en'
  await nextTick()

  await wrapper.find('.demo-frame__reset').trigger('click')
  await expect.poll(() => wrapper.find('.demo-frame').attributes('data-state')).toBe('ready')
  expect(value('A1')).toBe('EUR')
  expect(value('B2')).toBe('#BUSY!')
  wrapper.unmount()
})
