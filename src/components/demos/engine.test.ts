import enginePackage from '@libraz/formulon/package.json'
import { describe, expect, it } from 'vitest'
import { engineBlocker, getEngine } from './engine'

describe('serial WASM demos', () => {
  it('runs the default engine without cross-origin isolation', async () => {
    expect(globalThis.crossOriginIsolated).toBe(false)
    expect(engineBlocker()).toBeNull()
    expect(engineBlocker(true)).not.toBeNull()
    const engine = await getEngine()
    const workbook = engine.formulon.Workbook.createDefault()
    try {
      expect(engine.formulon.getVersion()).toBe(enginePackage.version)
    } finally {
      workbook.dispose()
    }
  })
})
