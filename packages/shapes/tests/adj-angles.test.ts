/**
 * adj-angles.test.ts — one angle convention for every preset.
 *
 * `arc` / the circular arrows take DrawingML degrees (0 = 3 o'clock), the
 * hand-built `pie` / `chord` / `blockArc` / `arc2` take 0 = 12 o'clock.
 * `adjFromDrawingMLAngles` lets a caller pass DrawingML degrees to all of them.
 */
import { describe, test, expect } from 'vitest'
import {
  adjFromDrawingMLAngles,
  adjToDrawingMLAngles,
  presetAngleSlots,
  presetAdjToOoxml,
  resolveGeometry,
} from '../src/index.js'
import { pathBBox } from '@office-graphics/core/path/ops.js'

const CLOCK = ['pie', 'chord', 'blockArc', 'arc2'] as const

describe('preset angle conventions', () => {
  test('the table: hand-built arcs are clock-based, definition-driven ones DrawingML', () => {
    for (const n of CLOCK) expect(presetAngleSlots(n).map((s) => s.origin)).toEqual(['clock', 'clock'])
    expect(presetAngleSlots('arc')).toEqual([
      { slot: 0, origin: 'drawingml' },
      { slot: 1, origin: 'drawingml' },
    ])
    expect(presetAngleSlots('circularArrow').map((s) => s.slot)).toEqual([1, 2, 3])
    expect(presetAngleSlots('rect')).toEqual([])
  })

  test('DrawingML degrees in → the same a:avLst angles out, for every preset', () => {
    for (const n of [...CLOCK, 'arc'] as const) {
      for (const [a, b] of [[180, 0], [0, 270], [45, 300], [350, 10]]) {
        const av = presetAdjToOoxml(n, adjFromDrawingMLAngles(n, [a, b]))!
        expect(av.adj1).toBe(a * 60000)
        expect(av.adj2).toBe(b * 60000)
      }
    }
  })

  test('non-angle slots and missing values pass through; the inverse round-trips', () => {
    expect(adjFromDrawingMLAngles('blockArc', [180, 0, 0.25])).toEqual([270, 90, 0.25])
    expect(adjFromDrawingMLAngles('blockArc', [undefined, 0])).toEqual([undefined, 90])
    expect(adjFromDrawingMLAngles('arc', [180, 0])).toEqual([180, 0])
    expect(adjFromDrawingMLAngles('roundRect', [0.2])).toEqual([0.2])
    expect(adjToDrawingMLAngles('blockArc', adjFromDrawingMLAngles('blockArc', [200, 340, 0.1]))).toEqual([200, 340, 0.1])
  })

  test('geometry: DrawingML 0 → 90 is the bottom-right quarter for pie, upper half-ring for blockArc 180 → 0', () => {
    const pie = pathBBox(resolveGeometry({ preset: 'pie', w: 100, h: 100, adj: adjFromDrawingMLAngles('pie', [0, 90]) }).path)
    expect(pie.x).toBeCloseTo(50, 6)
    expect(pie.y).toBeCloseTo(50, 6)
    expect(pie.w).toBeCloseTo(50, 6)
    expect(pie.h).toBeCloseTo(50, 6)
    const ring = pathBBox(
      resolveGeometry({ preset: 'blockArc', w: 100, h: 100, adj: adjFromDrawingMLAngles('blockArc', [180, 0, 0.25]) }).path,
    )
    expect(ring.y).toBeCloseTo(0, 6)
    expect(ring.y + ring.h).toBeCloseTo(50, 6)
    expect(ring.w).toBeCloseTo(100, 6)
  })
})
