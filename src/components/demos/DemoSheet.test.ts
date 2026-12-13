import { expect, it, vi } from 'vitest'
import { nextTick } from 'vue'
import { captureMounts, cellNumber, drawnRowPitch, mountDemo, ready } from '../../test/cellHarness'
import { isDark, lang } from '../../test/siteData'
import DemoSheet from './DemoSheet.vue'

it('refreshes the displayed dependent cells and avoids cramped embedded chrome', async () => {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(DemoSheet, {
    seed: (wb: import('@libraz/formulon-cell').Workbook) => {
      const ws = wb.sheet(0)
      ws.setValue('A1', 2)
      ws.setFormula('B1', '=A1*3')
      wb.recalc()
    }
  })
  await ready(wrapper)
  const instance = instances[0]
  expect(wrapper.find('.fc-toolbar-shell').exists()).toBe(false)
  expect(cellNumber(instance, 0, 1)).toBe(6)
  instance.applyChanges([{ at: 'A1', input: '7' }], { history: 'record' })
  expect(cellNumber(instance, 0, 1)).toBe(21)
  const dispose = vi.spyOn(instance, 'dispose')
  const disposeWorkbook = vi.spyOn(instance.workbook, 'dispose')
  wrapper.unmount()
  expect(dispose).toHaveBeenCalledTimes(1)
  expect(disposeWorkbook).toHaveBeenCalledTimes(1)
})

it('reenables editing and context menus after leaving read-only mode', async () => {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(DemoSheet, { seed: () => {}, readOnly: true })
  await ready(wrapper)
  const instance = instances[0]
  const edit = () => instance.applyChanges([{ at: 'A1', input: '7' }], { history: 'record' })
  expect(edit().status).toBe('refused')
  const update = vi.spyOn(instance, 'update')
  await wrapper.setProps({ readOnly: false })
  await expect.poll(() => update.mock.calls.length).toBe(1)
  expect(update).toHaveBeenCalledWith({ policy: null, contextMenu: null })
  expect(edit().status).toBe('applied')
  lang.value = 'ja'
  isDark.value = true
  await nextTick()
  expect(instance.i18n.locale).toBe('ja')
  expect(update).toHaveBeenCalledWith({ theme: 'ink' })
})

it.each([
  ['en', 20],
  ['ja', 25]
])('draws %s rows at the workbook default row height', async (locale, px) => {
  lang.value = locale
  const { instances } = await captureMounts()
  const wrapper = mountDemo(DemoSheet, { seed: () => {} })
  await ready(wrapper)
  const instance = instances[0]
  const defaultPt = instance.workbook.sheet(0).getFormatDefaults().effectiveDefaultRowHeightPt
  expect((defaultPt * 96) / 72).toBeCloseTo(px, 5)
  expect(await drawnRowPitch(wrapper, instance, 'A2')).toBeCloseTo(px, 0)
})
