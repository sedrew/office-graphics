/**
 * callout-adj.test.ts — the line callouts and two flowchart presets now come
 * from their ECMA-376 definitions (GAPS 5.1 / 5.2): the leader follows `adj`,
 * the leader / accent bar / inner lines are stroke-only details, the SVG
 * viewBox covers a leader past the box, and `toDrawingML` writes the avLst.
 */
import { describe, test, expect } from 'vitest'
import { resolvePreset, renderShapeSVG, toDrawingML, toD } from '../src/index.js'
import { presetVisualBox } from '@office-graphics/core/shape/index.js'

const W = 200
const H = 100

describe('line callouts follow adj', () => {
  test('callout1 default leader: (−8.333 %, 18.75 %) → (−38.333 %, 112.5 %)', () => {
    const r = resolvePreset('callout1', { w: W, h: H })
    expect(toD(r.details!)).toBe(toD([['M', -16.666, 18.75], ['L', -76.666, 112.5]]))
  })
  test('callout1 adj moves both leader ends (fractions of h, w, h, w)', () => {
    const r = resolvePreset('callout1', { w: W, h: H, adj: [0.5, 1.1, 1.5, 1.4] })
    expect(toD(r.details!)).toBe(toD([['M', 220, 50], ['L', 280, 150]]))
  })
  test('callout1 has no border; borderCallout1 has one', () => {
    expect(resolvePreset('callout1', { w: W, h: H }).paint).toEqual({ stroke: false })
    expect(resolvePreset('borderCallout1', { w: W, h: H }).paint).toBeUndefined()
  })
  test('accentCallout2: the accent bar at adj2 + a two-segment leader', () => {
    const r = resolvePreset('accentCallout2', { w: W, h: H, adj: [0.2, -0.1] })
    const d = toD(r.details!)
    expect(d).toContain('M-20 0')
    expect(d).toContain('L-20 100')
    expect(d).toContain('M-20 20')
  })
  test('callout3 adj: every one of the 8 slots counts', () => {
    const a = toD(resolvePreset('callout3', { w: W, h: H }).details!)
    const b = toD(resolvePreset('callout3', { w: W, h: H, adj: [null, null, null, null, null, null, 1.3, -0.2] as never }).details!)
    expect(a).not.toBe(b)
    expect(b).toContain('L-40 130')
  })
  test('the visual box and the SVG viewBox reach the leader', () => {
    const vb = presetVisualBox('callout1', { w: W, h: H })
    expect(vb.x).toBeCloseTo(-76.666, 2)
    expect(vb.y + vb.h).toBeCloseTo(112.5, 2)
    const { svg } = renderShapeSVG({ preset: 'callout1', w: W, h: H, stroke: { color: '#000000', width: 1 } } as never)
    expect(svg).toMatch(/viewBox="-76\.66\d* 0 276\.66\d* 112\.5"/)
  })
  test('toDrawingML writes the leader adjustments', () => {
    const g = toDrawingML({ preset: 'borderCallout1', w: W, h: H, adj: [0.5, 1.1, 1.5, 1.4] } as never).geometry as { preset: string; av?: Record<string, number> }
    expect(g.preset).toBe('borderCallout1')
    expect(g.av).toEqual({ adj1: 50000, adj2: 110000, adj3: 150000, adj4: 140000 })
  })
})

describe('flowchart inner lines', () => {
  test('predefinedProcess: two vertical lines at w/8 from each side', () => {
    const r = resolvePreset('flowChartPredefinedProcess', { w: W, h: H })
    // + the outline once more over them (the definition's third path)
    expect(toD(r.details!).startsWith(toD([['M', 25, 0], ['L', 25, 100], ['M', 175, 0], ['L', 175, 100]]))).toBe(true)
  })
  test('internalStorage: a vertical and a horizontal line at w/8, h/8', () => {
    const r = resolvePreset('flowChartInternalStorage', { w: W, h: H })
    expect(toD(r.details!).startsWith(toD([['M', 25, 0], ['L', 25, 100], ['M', 0, 12.5], ['L', 200, 12.5]]))).toBe(true)
  })
  test('rendered as a stroke-only path', () => {
    const { svg } = renderShapeSVG({ preset: 'flowChartPredefinedProcess', w: W, h: H, stroke: { color: '#000000', width: 1 } } as never)
    expect(svg).toContain('fill="none"')
    expect(svg).toContain('M25 0 L25 100')
  })
})
