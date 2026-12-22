import { describe, expect, it } from 'vitest'
import { endnotesAnchorY } from '../src/renderer/pagination'

describe('endnotesAnchorY — flow-end anchor for the endnote area', () => {
  const child = (opts: { cls?: string; bottom: number; height: number }): HTMLElement => {
    const el = document.createElement('div')
    if (opts.cls) el.className = opts.cls
    el.getBoundingClientRect = () =>
      ({ bottom: opts.bottom, height: opts.height, top: opts.bottom - opts.height }) as DOMRect
    return el
  }

  it('anchors below the last visible block, in layout px', () => {
    const pm = document.createElement('div')
    pm.append(child({ bottom: 300, height: 20 }), child({ bottom: 500, height: 30 }))
    expect(endnotesAnchorY(pm, 100, 2)).toBe(200)
  })

  it('skips page gaps, float hosts and zero-height markers at the tail', () => {
    const pm = document.createElement('div')
    pm.append(
      child({ bottom: 500, height: 30 }),
      child({ bottom: 501, height: 0 }),
      child({ cls: 'page-gap', bottom: 900, height: 200 }),
      child({ cls: 'page-float-host', bottom: 910, height: 10 }),
    )
    expect(endnotesAnchorY(pm, 0, 1)).toBe(500)
  })

  it('returns null when no visible block exists', () => {
    const pm = document.createElement('div')
    pm.append(child({ bottom: 10, height: 0 }))
    expect(endnotesAnchorY(pm, 0, 1)).toBeNull()
  })
})
