import type { SpreadsheetInstance } from '@libraz/formulon-cell'
import { mount, type VueWrapper } from '@vue/test-utils'
import { expect, onTestFinished, vi } from 'vitest'
import { userEvent } from 'vitest/browser'
import type { Component } from 'vue'
import { cellAddress, getCellApi } from '../components/demos/engine'

/**
 * Observe real mounts without replacing the engine or spreadsheet implementation.
 *
 * `mount` is a named export of an ES module namespace, which cannot be spied on in place;
 * setup.ts replaces the module's `mount` with a pass-through `vi.fn` that this wraps.
 */
export async function captureMounts(options: { trackDisposals?: boolean } = {}) {
  const api = await getCellApi()
  const actual =
    await vi.importActual<typeof import('@libraz/formulon-cell')>('@libraz/formulon-cell')
  const original = actual.mount
  const instances: SpreadsheetInstance[] = []
  const disposed: SpreadsheetInstance[] = []
  const spy = vi.mocked(api.mount).mockImplementation(async (...args) => {
    const instance = await original(...args)
    if (options.trackDisposals) {
      const originalDispose = instance.dispose.bind(instance)
      vi.spyOn(instance, 'dispose').mockImplementation(() => {
        disposed.push(instance)
        originalDispose()
      })
    }
    instances.push(instance)
    return instance
  })
  onTestFinished(() => {
    spy.mockImplementation(original)
  })
  return { api, instances, disposed, spy, original }
}

export function mountDemo(component: Component, props = {}): VueWrapper {
  const container = document.createElement('div')
  container.className = 'vp-doc'
  container.style.cssText = 'max-width: 900px; margin: auto; padding: 24px; box-sizing: border-box'
  document.body.append(container)
  return mount(component, { props, attachTo: container })
}

export async function ready(wrapper: VueWrapper) {
  await expect.poll(() => wrapper.find('.fc-host__canvas').exists()).toBe(true)
  await expect.poll(() => wrapper.find('[data-busy="true"]').exists()).toBe(false)
}

/** The value of the cell on sheet 0 at 0-based `(row, col)`: a number, string, boolean, error record or `null`. */
export function cellNumber(instance: SpreadsheetInstance, row: number, col: number) {
  return instance.workbook.sheet(0).getValue(cellAddress(row, col))
}

export function requiredElement<T extends Element = HTMLElement>(selector: string): T {
  const element = document.querySelector<T>(selector)
  if (!element) throw new Error(`Missing rendered element: ${selector}`)
  return element
}

/** Top edge of the in-cell editor opened with F2 on `ref`, in viewport pixels. */
async function editorTop(wrapper: VueWrapper, instance: SpreadsheetInstance, ref: string) {
  instance.selection.set(ref)
  await userEvent.keyboard('{F2}')
  const editor = () => wrapper.element.querySelector<HTMLElement>('.fc-host__editor')
  await expect.poll(() => editor()?.getClientRects().length ?? 0).toBeGreaterThan(0)
  const top = editor()?.getBoundingClientRect().top ?? Number.NaN
  await userEvent.keyboard('{Escape}')
  return top
}

/** Drawn height of the row `ref` starts in, in CSS pixels, measured from the editor positions of it and the row below. */
export async function drawnRowPitch(
  wrapper: VueWrapper,
  instance: SpreadsheetInstance,
  ref: string
) {
  const [, col = 'A', row = '1'] = /^([A-Z]+)(\d+)$/.exec(ref) ?? []
  await userEvent.click(wrapper.find('.fc-host__canvas').element)
  const upper = await editorTop(wrapper, instance, ref)
  const lower = await editorTop(wrapper, instance, `${col}${Number(row) + 1}`)
  return lower - upper
}
