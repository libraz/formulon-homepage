import { expect, it } from 'vitest'
import { page } from 'vitest/browser'
import { captureMounts, cellNumber, mountDemo, ready } from '../../../src/test/cellHarness'
import HomeCellDemo from './HomeCellDemo.vue'

it('keeps the function picker result and displayed grid in sync without extra chrome', async () => {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(HomeCellDemo)
  await ready(wrapper)
  const instance = instances[0]
  expect(wrapper.find('.fc-toolbar-shell').exists()).toBe(false)
  expect(cellNumber(instance, 1, 5)).toBe(9510)
  for (const [name, value] of [
    ['MAX', 1890],
    ['COUNT', 6],
    ['ROUND', 4120]
  ] as const) {
    await page.getByRole('button', { name: new RegExp(`^${name} `) }).click()
    expect(cellNumber(instance, 1, 5)).toBe(value)
    expect(cellNumber(instance, 1, 4)).toBe(name)
    expect(wrapper.find('.fln-demo-result strong').text()).toBe(String(value))
  }
  expect(instance.applyChanges([{ at: 'B2', input: '999' }], { history: 'record' }).status).toBe(
    'refused'
  )
})

it('spills array functions down column F and clears the spill when switching back', async () => {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(HomeCellDemo)
  await ready(wrapper)
  const instance = instances[0]
  const result = () => wrapper.find('.fln-demo-result')

  await page.getByRole('button', { name: /^SORT / }).click()
  expect(cellNumber(instance, 1, 5)).toBe(1890)
  expect(cellNumber(instance, 6, 5)).toBe(1280)
  expect(result().text()).toContain('F2:F7')
  expect(result().find('strong').text()).toBe('1890, 1750, 1610, 1560, 1420, 1280')

  await page.getByRole('button', { name: /^FILTER / }).click()
  expect(cellNumber(instance, 4, 5)).toBe('Jun')
  expect(cellNumber(instance, 5, 5)).toBeNull()
  expect(result().text()).toContain('F2:F5')

  await page.getByRole('button', { name: /^MAX / }).click()
  expect(cellNumber(instance, 1, 5)).toBe(1890)
  for (let row = 2; row <= 6; row += 1) expect(cellNumber(instance, row, 5)).toBeNull()
  expect(result().text()).not.toContain('F2:F')
  expect(result().find('strong').text()).toBe('1890')
})
