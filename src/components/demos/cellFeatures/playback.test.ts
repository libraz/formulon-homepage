import type { SpreadsheetInstance } from '@libraz/formulon-cell'
import { describe, expect, it } from 'vitest'
import { captureMounts, mountDemo, ready } from '../../../test/cellHarness'
import DemoSheet from '../DemoSheet.vue'
import images from './images'
import iterativeCalc from './iterative-calc'
import type { CellFeatureScenario } from './types'

async function mountScenario(scenario: CellFeatureScenario) {
  const { instances } = await captureMounts()
  const wrapper = mountDemo(DemoSheet, { seed: scenario.seed, ribbonTab: scenario.tab })
  await ready(wrapper)
  const instance = instances[0]
  if (!instance) throw new Error('The demo did not mount a spreadsheet instance')
  return { wrapper, instance }
}

/** Plays step `index` as the player does: select its range, then run it. */
async function play(scenario: CellFeatureScenario, instance: SpreadsheetInstance, index: number) {
  const step = scenario.play[index]
  if (!step) throw new Error(`No step ${index}`)
  if (step.range) instance.selection.set(step.range)
  await step.run({ instance, wb: instance.workbook })
}

const value = (instance: SpreadsheetInstance, ref: string) =>
  Number(instance.workbook.sheet(0).getValue(ref))

describe('iterative-calc', () => {
  it('reaches the values each step names', async () => {
    const { instance } = await mountScenario(iterativeCalc)

    await play(iterativeCalc, instance, 0)
    expect(value(instance, 'B4')).toBe(0)
    expect(value(instance, 'B5')).toBe(0)

    await play(iterativeCalc, instance, 1)
    expect(value(instance, 'B4')).toBeCloseTo(27.27, 2)
    expect(value(instance, 'B5')).toBeCloseTo(272.73, 2)

    await play(iterativeCalc, instance, 2)
    expect(value(instance, 'B4')).toBeCloseTo(118.18, 2)
    expect(value(instance, 'B5')).toBeCloseTo(1181.82, 2)

    await play(iterativeCalc, instance, 3)
    expect(value(instance, 'B3')).toBe(1000)
    expect(value(instance, 'B4')).toBeCloseTo(118.18, 2)
    expect(value(instance, 'B5')).toBeCloseTo(1181.82, 2)

    instance.workbook.recalc()
    expect(value(instance, 'B4')).toBeCloseTo(90.91, 2)
    expect(value(instance, 'B5')).toBeCloseTo(909.09, 2)
  })
})

describe('images', () => {
  it('leaves the inserted picture unselected, so later steps keep the Home controls', async () => {
    const { wrapper, instance } = await mountScenario(images)
    const pictureTab = () => wrapper.element.querySelector('[data-ribbon-tab="pictureFormat"]')

    await play(images, instance, 0)
    expect(instance.workbook.sheet(0).listPictures()).toHaveLength(1)
    expect(pictureTab()).toBeNull()

    for (const index of [1, 2]) {
      await play(images, instance, index)
      expect(pictureTab()).toBeNull()
      const control = images.play[index]?.control
      expect(wrapper.element.querySelector(`[data-ribbon-command="${control}"]`)).not.toBeNull()
    }
  })
})
