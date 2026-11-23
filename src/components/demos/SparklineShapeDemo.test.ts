import { expect, it } from 'vitest'
import { nextTick } from 'vue'
import { captureMounts, mountDemo, ready } from '../../test/cellHarness'
import { lang } from '../../test/siteData'
import SparklineShapeDemo from './SparklineShapeDemo.vue'

it('switches the sparkline group type and the shape, and keeps the readouts current', async () => {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(SparklineShapeDemo)
  await expect
    .poll(() => wrapper.find('.demo-frame').attributes('data-state'), { timeout: 10000 })
    .toBe('ready')
  await ready(wrapper)
  await expect.poll(() => wrapper.find('[data-testid="group-count"]').exists()).toBe(true)

  const readout = (testId: string) => wrapper.find(`[data-testid="${testId}"]`).text()
  const sheet = instances[0].workbook.sheet(0)

  expect(readout('group-count')).toBe('1 / type Line')
  expect(sheet.listSparklineGroups()[0].sparklines).toHaveLength(3)
  expect(readout('shape-preset')).toBe('roundRect')
  expect(readout('shape-text')).toBe('Review')

  await wrapper.find('[data-testid="type-Column"]').trigger('click')
  expect(readout('last-call')).toBe('updateSparklineGroup(0, { type: SparklineType.Column })')
  expect(readout('group-count')).toBe('1 / type Column')
  expect(sheet.listSparklineGroups()[0].type).toBe(1)

  await wrapper.find('[data-testid="type-Stacked"]').trigger('click')
  expect(readout('group-count')).toBe('1 / type Stacked')

  await wrapper.find('[data-testid="preset-ellipse"]').trigger('click')
  expect(readout('last-call')).toBe("shape.update({ presetGeometry: 'ellipse' })")
  expect(readout('shape-preset')).toBe('ellipse')
  expect(sheet.listShapes()[0].getProperties().presetGeometry).toBe('ellipse')

  await wrapper.find('[data-testid="text-Approved"]').trigger('click')
  expect(readout('shape-text')).toBe('Approved')

  // An edited value reaches the engine cell the sparkline reads.
  instances[0].applyChanges([{ at: 'C2', input: '40' }], { history: 'record' })
  expect(sheet.getValue('C2')).toBe(40)
  expect(readout('group-count')).toBe('1 / type Stacked')

  lang.value = 'ja'
  await nextTick()
  expect(wrapper.find('.demo-frame__title').text()).toContain('スパークライン')
  lang.value = 'en'
  await nextTick()
  wrapper.unmount()
})
