import { describe, expect, it } from 'vitest'
import type { CellFeatureScenario } from './types'

const scenarios = import.meta.glob<CellFeatureScenario>(['./*.ts', '!./types.ts', '!./*.test.ts'], {
  eager: true,
  import: 'default'
})

describe.each(Object.entries(scenarios))('%s', (_, scenario) => {
  it('has one play action per step in both languages', () => {
    expect(scenario.copy.en.steps.length).toBeGreaterThan(0)
    expect(scenario.copy.ja.steps).toHaveLength(scenario.copy.en.steps.length)
    expect(scenario.play).toHaveLength(scenario.copy.en.steps.length)
  })
})
