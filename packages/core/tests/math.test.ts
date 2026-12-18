/**
 * math.test.ts — units, vectors, affine, arc + Bézier. Numbers only.
 */
import { describe, test, expect } from 'vitest'
import {
  emuToPt,
  ptToEmu,
  ptToPx,
  deg60kToRad,
  degToRad,
} from '../src/math/units.js'
import { mat } from '../src/math/index.js'
import {
  centerToEndpoint,
  endpointToCenter,
  drawmlArcTo,
  ellipsePoint,
} from '../src/math/arc.js'
import { cubicAt, flattenCubic, arcToCubics } from '../src/math/bezier.js'

describe('units', () => {
  test('EMU ↔ pt', () => {
    expect(emuToPt(12700)).toBe(1)
    expect(ptToEmu(1)).toBe(12700)
  })
  test('pt → px at 96dpi', () => {
    expect(ptToPx(72)).toBe(96)
  })
  test('60000ths of a degree → rad', () => {
    expect(deg60kToRad(5_400_000)).toBeCloseTo(Math.PI / 2, 12)
    expect(deg60kToRad(60000)).toBeCloseTo(degToRad(1), 12)
  })
})

describe('mat', () => {
  test('compose applies its first argument first', () => {
    // translate (1,1)→(11,21), then scale ×(2,3) → (22,63)
    const m = mat.compose(mat.translation(10, 20), mat.scaling(2, 3))
    expect(mat.apply(m, { x: 1, y: 1 })).toEqual({ x: 22, y: 63 })
  })
  test('applyToPath scales radii and flips arc sweep on mirror', () => {
    const src = [['A', 5, 5, 0, 0, 1, 10, 0]] as const
    const mirrored = mat.applyToPath(mat.scaling(-1, 1), src as never)
    const a = mirrored[0]
    expect(a[0]).toBe('A')
    expect(a[5]).toBe(0) // sweep flipped 1 → 0
  })
})

describe('arc conversions', () => {
  test('centre → endpoint → centre round-trips', () => {
    const c = { cx: 3, cy: 4, rx: 10, ry: 6, phi: 0.3, startAngle: 0.5, deltaAngle: 1.7 }
    const e = centerToEndpoint(c)
    const back = endpointToCenter(e)
    expect(back.cx).toBeCloseTo(c.cx, 6)
    expect(back.cy).toBeCloseTo(c.cy, 6)
    expect(back.startAngle).toBeCloseTo(c.startAngle, 6)
    expect(back.deltaAngle).toBeCloseTo(c.deltaAngle, 6)
  })

  test('drawmlArcTo — 90° sweep from the +x point', () => {
    // pen at (10,0), start angle 0 → centre resolves to (0,0); sweep +90°
    // lands the endpoint at (0, 10).
    const cmd = drawmlArcTo({ x: 10, y: 0 }, 10, 10, 0, 5_400_000)
    expect(cmd[0]).toBe('A')
    expect(cmd[1]).toBe(10)
    expect(cmd[6]).toBeCloseTo(0, 6)
    expect(cmd[7]).toBeCloseTo(10, 6)
  })
})

describe('bezier', () => {
  test('cubicAt hits the endpoints', () => {
    const c = { p0: { x: 0, y: 0 }, p1: { x: 1, y: 2 }, p2: { x: 3, y: 2 }, p3: { x: 4, y: 0 } }
    expect(cubicAt(c, 0)).toEqual({ x: 0, y: 0 })
    expect(cubicAt(c, 1)).toEqual({ x: 4, y: 0 })
  })
  test('flattenCubic returns an ordered polyline from p0 to p3', () => {
    const c = { p0: { x: 0, y: 0 }, p1: { x: 0, y: 10 }, p2: { x: 10, y: 10 }, p3: { x: 10, y: 0 } }
    const poly = flattenCubic(c, 0.1)
    expect(poly[0]).toEqual({ x: 0, y: 0 })
    expect(poly[poly.length - 1]).toEqual({ x: 10, y: 0 })
    expect(poly.length).toBeGreaterThan(4)
  })
  test('arcToCubics approximates a quarter circle', () => {
    const cubics = arcToCubics({ cx: 0, cy: 0, rx: 10, ry: 10, phi: 0, startAngle: 0, deltaAngle: Math.PI / 2 })
    expect(cubics).toHaveLength(1)
    const mid = cubicAt(cubics[0], 0.5)
    // midpoint should sit on the circle (r = 10) to sub-percent error
    expect(Math.hypot(mid.x, mid.y)).toBeCloseTo(10, 1)
    expect(ellipsePoint({ cx: 0, cy: 0, rx: 10, ry: 10, phi: 0, startAngle: 0, deltaAngle: 0 }, 0)).toEqual({ x: 10, y: 0 })
  })
})
