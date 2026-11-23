import { expect, it } from 'vitest'
import { nextTick } from 'vue'
import { captureMounts, mountDemo, ready } from '../../test/cellHarness'
import { lang } from '../../test/siteData'
import CommentNotesDemo from './CommentNotesDemo.vue'

it('reads the note back and toggles its visibility', async () => {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(CommentNotesDemo)
  await expect
    .poll(() => wrapper.find('.demo-frame').attributes('data-state'), { timeout: 10000 })
    .toBe('ready')
  await ready(wrapper)
  await expect.poll(() => wrapper.find('[data-testid="comment"]').exists()).toBe(true)

  const readout = (testId: string) => wrapper.find(`[data-testid="${testId}"]`).text()
  const sheet = instances[0].workbook.sheet(0)

  expect(readout('comment')).toBe('{"text":"Includes the late invoice.","author":"Finance"}')
  expect(readout('visible')).toBe('true')

  await wrapper.find('[data-testid="hover"]').trigger('click')
  expect(readout('last-call')).toBe('setCommentVisible(1, 1, false)')
  expect(readout('visible')).toBe('false')
  expect(sheet.getCommentVisible(1, 1)).toBe(false)

  await wrapper.find('[data-testid="show"]').trigger('click')
  expect(readout('visible')).toBe('true')
  expect(sheet.getCommentVisible(1, 1)).toBe(true)

  lang.value = 'ja'
  await nextTick()
  expect(wrapper.find('.demo-frame__title').text()).toContain('メモ')
  lang.value = 'en'
  await nextTick()
  wrapper.unmount()
})
