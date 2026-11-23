import { expect, it } from 'vitest'
import { nextTick } from 'vue'
import { captureMounts, mountDemo, ready } from '../../test/cellHarness'
import { lang } from '../../test/siteData'
import ConditionalFormatDemo from './ConditionalFormatDemo.vue'

it('lists the evaluateCfRange matches and follows an edited value', async () => {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(ConditionalFormatDemo)
  await ready(wrapper)

  const matchesAt = (addr: string) => wrapper.find(`[data-addr="${addr}"]`)
  await expect.poll(() => matchesAt('B2').exists(), { timeout: 10000 }).toBe(true)

  expect(wrapper.find('[data-testid="cf-call"]').text()).toBe("evaluateCfRange('B2:B7')")
  // Every cell carries the colour scale; only values above 100 add the differential format.
  expect(wrapper.find('[data-testid="cf-count"]').text()).toBe('6')
  for (const addr of ['B2', 'B5', 'B7']) {
    expect(matchesAt(addr).text()).toContain('Differential format')
  }
  for (const addr of ['B3', 'B4', 'B6']) {
    expect(matchesAt(addr).text()).not.toContain('Differential format')
    expect(matchesAt(addr).text()).toContain('Color scale')
  }

  const scaleOf = (addr: string) =>
    matchesAt(addr)
      .text()
      .match(/#[0-9A-F]{6}/)?.[0]
  const before = scaleOf('B3')
  instances[0].applyChanges([{ at: 'B3', input: '200' }], { history: 'record' })
  await expect.poll(() => matchesAt('B3').text()).toContain('Differential format')
  expect(scaleOf('B3')).not.toBe(before)

  lang.value = 'ja'
  await nextTick()
  expect(wrapper.find('.demo-frame__title').text()).toContain('条件付き書式')
  expect(matchesAt('B3').text()).toContain('差分書式')
  lang.value = 'en'
  await nextTick()
  wrapper.unmount()
})
