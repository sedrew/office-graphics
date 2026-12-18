/**
 * shape.test.ts — guide evaluator, rounded-corner profiles, preset table.
 */
import { describe, test, expect } from 'vitest'
import { evalGuides, evalFormula, baseEnv } from '../src/shape/guides.js'
import { emitRoundedRectPath, uniformCorners, radiusClampFactor } from '../src/shape/corner.js'
import { resolvePreset, presetVisualBox, PRESET_NAMES } from '../src/shape/presets.js'
import { annularSector } from '../src/shape/annular.js'
import { pathBBox } from '../src/path/ops.js'

describe('guides', () => {
  test('base environment', () => {
    const e = baseEnv(200, 100)
    expect(e.ss).toBe(100)
    expect(e.ls).toBe(200)
    expect(e.hc).toBe(100)
    expect(e.vc).toBe(50)
  })
  test('*/ and pin', () => {
    expect(evalFormula('*/ w 3 4', { w: 100 })).toBe(75)
    expect(evalFormula('pin 0 adj 50000', { adj: 90000 })).toBe(50000)
    expect(evalFormula('pin 0 adj 50000', { adj: -5 })).toBe(0)
  })
  test('evalGuides threads earlier results forward', () => {
    const env = evalGuides(100, 100, [
      { name: 'a', fmla: 'val 10' },
      { name: 'b', fmla: '*/ a 2 1' },
    ])
    expect(env.b).toBe(20)
  })
})

describe('emitRoundedRectPath', () => {
  test('arc: starts on the top edge at x = r, contains quarter-circle arcs', () => {
    const cmds = emitRoundedRectPath(100, 60, uniformCorners({ profile: 'arc', radius: 10 }))
    expect(cmds[0]).toEqual(['M', 10, 0])
    expect(cmds.some((c) => c[0] === 'A' && c[1] === 10)).toBe(true)
    const b = pathBBox(cmds)
    expect(b.w).toBeCloseTo(100, 4)
    expect(b.h).toBeCloseTo(60, 4)
  })

  test('snip: chamfer uses line segments, never an arc', () => {
    const cmds = emitRoundedRectPath(100, 60, uniformCorners({ profile: 'snip', radius: 12 }))
    expect(cmds.some((c) => c[0] === 'A')).toBe(false)
    expect(cmds.filter((c) => c[0] === 'L').length).toBeGreaterThanOrEqual(8)
  })

  test('CSS clamp: an oversized radius is shrunk to fit', () => {
    // radius 999 on a 100×60 box → clamp factor = 60 / (999+999)
    const f = radiusClampFactor(100, 60, [999, 999, 999, 999])
    expect(f).toBeCloseTo(60 / 1998, 6)
    const cmds = emitRoundedRectPath(100, 60, uniformCorners({ profile: 'arc', radius: 999 }))
    const b = pathBBox(cmds)
    expect(b.w).toBeLessThanOrEqual(100 + 1e-3)
    expect(b.h).toBeLessThanOrEqual(60 + 1e-3)
  })

  test('smooth at smoothing 0 ≈ arc (same bounding box)', () => {
    const arc = emitRoundedRectPath(120, 80, uniformCorners({ profile: 'arc', radius: 16 }))
    const smooth0 = emitRoundedRectPath(120, 80, uniformCorners({ profile: 'smooth', radius: 16, smoothing: 0 }))
    const a = pathBBox(arc)
    const s = pathBBox(smooth0)
    expect(s.w).toBeCloseTo(a.w, 3)
    expect(s.h).toBeCloseTo(a.h, 3)
  })

  test('smooth spreads the corner: wider edge consumed than the plain arc', () => {
    const s = emitRoundedRectPath(200, 200, uniformCorners({ profile: 'smooth', radius: 20, smoothing: 0.6 }))
    // first M is at x = (1 + 0.6) * 20 = 32 (vs 20 for a plain arc)
    expect(s[0]).toEqual(['M', 32, 0])
  })

  test('superellipse falls back to arc for now', () => {
    const se = emitRoundedRectPath(100, 100, uniformCorners({ profile: 'superellipse', radius: 20 }))
    const arc = emitRoundedRectPath(100, 100, uniformCorners({ profile: 'arc', radius: 20 }))
    expect(se).toEqual(arc)
  })
})

describe('annularSector', () => {
  test('full ring emits an inner and an outer contour', () => {
    const cmds = annularSector({ cx: 50, cy: 50, rOuter: 40, rInner: 20, startAngle: 0, endAngle: Math.PI * 2 })
    expect(cmds.filter((c) => c[0] === 'M')).toHaveLength(2)
    const b = pathBBox(cmds)
    expect(b.w).toBeCloseTo(80, 2)
  })
  test('zero span → empty', () => {
    expect(annularSector({ cx: 0, cy: 0, rOuter: 10, startAngle: 1, endAngle: 1 })).toEqual([])
  })
})

describe('presets', () => {
  // presets that deliberately paint a leader / tail OUTSIDE the nominal box
  const BLEEDS = new Set([
    'callout1', 'callout2', 'callout3',
    'borderCallout1', 'borderCallout2', 'borderCallout3',
    'accentCallout1', 'accentCallout2', 'accentCallout3',
    'accentBorderCallout1', 'accentBorderCallout2', 'accentBorderCallout3',
    'cloudCallout',
    // DrawingML default tail tip sits at 1.125·h, below the box
    'wedgeRectCallout',
    'wedgeRoundRectCallout',
    'wedgeEllipseCallout',
  ])

  test('every registered preset resolves to a non-empty path within its visual box', () => {
    for (const name of PRESET_NAMES) {
      const r = resolvePreset(name, { w: 120, h: 80 })
      expect(r.path.length, name).toBeGreaterThan(0)
      const b = pathBBox(r.path)
      const v = presetVisualBox(name, { w: 120, h: 80 })
      // path stays inside the reported visual box (±1 for rounding)
      expect(b.x, name).toBeGreaterThanOrEqual(v.x - 1)
      expect(b.y, name).toBeGreaterThanOrEqual(v.y - 1)
      expect(b.x + b.w, name).toBeLessThanOrEqual(v.x + v.w + 1)
      expect(b.y + b.h, name).toBeLessThanOrEqual(v.y + v.h + 1)
      // only the known callouts may exceed the nominal 120×80 box
      const bleeds = v.x < -1 || v.y < -1 || v.x + v.w > 121 || v.y + v.h > 81
      if (bleeds) expect(BLEEDS.has(name), `${name} paints outside the nominal box`).toBe(true)
    }
  })

  test('roundRect default adj = 1/6 of the short side', () => {
    const r = resolvePreset('roundRect', { w: 300, h: 120 })
    expect(r.path[0]).toEqual(['M', expect.closeTo(120 * 0.16667, 2), 0])
  })

  test('rightArrow and leftArrow are mirror images (same bbox)', () => {
    const a = pathBBox(resolvePreset('rightArrow', { w: 100, h: 60 }).path)
    const b = pathBBox(resolvePreset('leftArrow', { w: 100, h: 60 }).path)
    expect(a).toEqual(b)
  })

  test('donut carries a hole (two sub-paths)', () => {
    const r = resolvePreset('donut', { w: 100, h: 100 })
    expect(r.path.filter((c) => c[0] === 'M')).toHaveLength(2)
  })

  test('unknown preset throws', () => {
    // @ts-expect-error deliberately invalid
    expect(() => resolvePreset('nope', { w: 10, h: 10 })).toThrow()
  })
})
