import { expect, it } from 'vitest'
import { nextTick } from 'vue'
import { captureMounts, mountDemo, ready } from '../../test/cellHarness'
import { lang } from '../../test/siteData'
import ChartDemo from './ChartDemo.vue'

it('re-types the chart with setType and reads the resolved data back after each call', async () => {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(ChartDemo)
  await expect
    .poll(() => wrapper.find('.demo-frame').attributes('data-state'), { timeout: 10000 })
    .toBe('ready')
  await ready(wrapper)
  await expect.poll(() => wrapper.find('[data-testid="values"]').exists()).toBe(true)

  const readout = (testId: string) => wrapper.find(`[data-testid="${testId}"]`).text()
  const sheet = instances[0].workbook.sheet(0)

  expect(readout('categories')).toBe('Q1, Q2, Q3, Q4')
  expect(readout('values')).toBe('120, 150, 90, 180')
  expect(sheet.listCharts()).toHaveLength(1)
  expect(sheet.listCharts()[0].getProperties().plots[0].type).toBe(0)

  await wrapper.find('[data-testid="kind-Line"]').trigger('click')
  expect(readout('last-call')).toBe('setType(0, Line)')
  expect(sheet.listCharts()[0].getProperties().plots[0].type).toBe(2)
  expect(sheet.listCharts()).toHaveLength(1)

  await wrapper.find('[data-testid="kind-Pie"]').trigger('click')
  expect(sheet.listCharts()[0].getProperties().plots[0].type).toBe(6)

  await wrapper.find('[data-testid="kind-Column"]').trigger('click')
  expect(readout('last-call')).toBe('setType(0, Bar, { barDirection: Column })')
  expect(sheet.listCharts()[0].getProperties().plots[0].type).toBe(0)

  instances[0].applyChanges([{ at: 'B3', input: '200' }], { history: 'record' })
  await expect.poll(() => readout('values')).toBe('120, 200, 90, 180')

  lang.value = 'ja'
  await nextTick()
  expect(wrapper.text()).toContain('グラフの種類')
  lang.value = 'en'
  await nextTick()
  wrapper.unmount()
})
