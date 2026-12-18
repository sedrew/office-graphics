/**
 * fill.test.ts — fill geometry + picture-effect math, as measured on
 * PowerPoint 16.93 (`shapes/tests/powerpoint/fills.sh`).
 */
import { describe, test, expect } from 'vitest'
import {
  PATH_OVERSHOOT,
  pathFocus,
  circleGradient,
  rectGradient,
  shapeGradientSteps,
  linearGradientLine,
  tileLayout,
  naturalSize,
  lumTransfer,
  tintHue,
  tintPixel,
  hslPixel,
  fitColorMatrix,
} from '../src/shape/index.js'
import { pathGradientStops } from '../src/color/index.js'

const box = { x: 0, y: 0, w: 200, h: 140 }
const px = (c: number[]) => c.map((v) => Math.round(v * 255))
const unit = (c: number[]) => c.map((v) => v / 255) as [number, number, number]

describe('path gradients', () => {
  test('the last stop is reached at the box', () => expect(PATH_OVERSHOOT).toBe(1))

  test('circle: outer circle centred on the box, radius = half-diagonal', () => {
    const g = circleGradient(box)
    expect(g.cx).toBe(100)
    expect(g.cy).toBe(70)
    expect(g.r).toBeCloseTo(Math.hypot(200, 140) / 2, 6)
    expect([g.fx, g.fy]).toEqual([100, 70])
  })

  test('focal point: (w · l / (l + r), h · t / (t + b))', () => {
    expect(pathFocus(box, { l: 0, t: 0, r: 1, b: 1 })).toEqual({ x: 0, y: 0 })
    const f = pathFocus(box, { l: 0.2, t: 0.3, r: 0.4, b: 0.5 })
    expect(f.x).toBeCloseTo((200 * 0.2) / 0.6, 9)
    expect(f.y).toBeCloseTo((140 * 0.3) / 0.8, 9)
  })

  test('rect: a flat focus + four trapezoids reaching the box edges', () => {
    const g = rectGradient(box, { l: 0.2, t: 0.3, r: 0.4, b: 0.5 })
    expect(g.focus).toEqual({ x: 40, y: 42, w: 80, h: 28 })
    const [top, bottom, left, right] = g.regions
    expect(top.from.y).toBe(42)
    expect(top.to.y).toBeCloseTo(0, 9)
    expect(bottom.to.y).toBeCloseTo(140, 9)
    expect(left.to.x).toBeCloseTo(0, 9)
    expect(right.to.x).toBeCloseTo(200, 9)
  })

  test('shape: concentric copies, outermost first, ending at the focus colour', () => {
    const s = shapeGradientSteps(8)
    expect(s[0].scale).toBe(1)
    expect(s[s.length - 1].scale).toBeCloseTo(1 / 8, 9)
    expect(s.every((x, i) => i === 0 || x.t < s[i - 1].t)).toBe(true)
  })

  test('two stops at 0 / 100 % blend in sRGB with t^1.87', () => {
    const s = pathGradientStops([{ offset: 0, color: '#FFFFFF' }, { offset: 1, color: '#1F4E79' }], 1.87, 2)
    const w = 0.5 ** 1.87
    // the R channel at t = 0.5: 255 + (31 − 255) · 0.5^1.87 (PowerPoint: 188 at d 0.5185)
    expect(parseInt(s[1].color.slice(1, 3), 16)).toBe(Math.round(255 + (31 - 255) * w))
    // any other stop list is left as it is (linear sRGB)
    const three = [{ offset: 0, color: '#FF0000' }, { offset: 0.5, color: '#FFFF00' }, { offset: 1, color: '#0000FF' }]
    expect(pathGradientStops(three)).toEqual(three)
  })
})

describe('linear gradients', () => {
  // the 45° probe on a 320 × 100 box: t = 0.501 u + 0.500 v (scaled) / 0.764 u + 0.238 v (true angle)
  const b = { x: 0, y: 0, w: 320, h: 100 }
  const tAt = (L: ReturnType<typeof linearGradientLine>, u: number, v: number) => {
    // a scaled line lives in the unit square, a true-angle one in user space
    const x = L.transform ? u : u * b.w
    const y = L.transform ? v : v * b.h
    const dx = L.x2 - L.x1
    const dy = L.y2 - L.y1
    return ((x - L.x1) * dx + (y - L.y1) * dy) / (dx * dx + dy * dy)
  }

  test('scaled: laid out in the unit square, stretched by the box matrix', () => {
    const L = linearGradientLine(b, 45, true)
    expect(L.transform).toEqual([320, 0, 0, 100, 0, 0])
    expect(tAt(L, 0, 0)).toBeCloseTo(0, 9)
    expect(tAt(L, 1, 1)).toBeCloseTo(1, 9)
    expect(tAt(L, 1, 0)).toBeCloseTo(0.5, 9)
    expect(tAt(L, 0, 1)).toBeCloseTo(0.5, 9)
  })

  test('true angle: perpendicular iso-lines, spanning the projected box', () => {
    const L = linearGradientLine(b, 45, false)
    expect(L.transform).toBeUndefined()
    expect(tAt(L, 1, 0) - tAt(L, 0, 0)).toBeCloseTo(0.762, 2)
    expect(tAt(L, 0, 1) - tAt(L, 0, 0)).toBeCloseTo(0.238, 2)
  })

  test('tileRect: the line spans the sub-rectangle', () => {
    const L = linearGradientLine({ x: 0, y: 0, w: 200, h: 100 }, 0, true, { l: 0, t: 0, r: 0.5, b: 0 })
    expect(L.transform).toEqual([100, 0, 0, 100, 0, 0])
    expect([L.x1, L.x2]).toEqual([0, 1])
  })
})

describe('picture fills', () => {
  test('a 100 % tile is px · 72 / dpi (144 when the file has none)', () => {
    expect(naturalSize({ w: 160, h: 120 })).toEqual({ w: 80, h: 60 })
    expect(naturalSize({ w: 160, h: 120 }, 72)).toEqual({ w: 160, h: 120 })
  })

  test('tile layout: scale, offset, alignment', () => {
    expect(tileLayout(box, { w: 80, h: 60 }, {})).toEqual({ x: 0, y: 0, w: 80, h: 60 })
    expect(tileLayout(box, { w: 80, h: 60 }, { sx: 0.5, sy: 0.5, algn: 'ctr' })).toEqual({ x: 80, y: 55, w: 40, h: 30 })
    expect(tileLayout(box, { w: 80, h: 60 }, { tx: 10, ty: 20, sx: 0.75, sy: 0.75 })).toEqual({ x: 10, y: 20, w: 60, h: 45 })
  })
})

describe('picture effects', () => {
  test('lum: c′ = s · (c + B/2 − 0.5) + 0.5 + B/2', () => {
    expect(lumTransfer(0, 0)).toEqual({ slope: 1, intercept: 0 })
    const t = lumTransfer(0.2, 0.4)
    expect(t.slope).toBeCloseTo(1 / 0.6, 9)
    expect(t.intercept).toBeCloseTo((1 / 0.6) * (0.1 - 0.5) + 0.6, 9)
    expect(lumTransfer(0, -0.3).slope).toBeCloseTo(0.7, 9)
  })

  test('tint: the hue moves toward the target along the shorter arc (PowerPoint pixels)', () => {
    expect(tintHue(0, 200, 0.5)).toBeCloseTo(280, 9)
    expect(tintHue(120, 200, 0.5)).toBeCloseTo(160, 9)
    expect(px(tintPixel(unit([40, 80, 200]), 200, 0.5))).toEqual([40, 113, 200])
    expect(px(tintPixel(unit([40, 160, 60]), 200, 0.5))).toEqual([40, 160, 130])
    expect(px(tintPixel(unit([250, 200, 30]), 200, 0.5))).toEqual([30, 250, 42])
    expect(px(tintPixel([1, 1, 1], 200, 0.5))).toEqual([255, 255, 255])
  })

  test('hsl: sat scales the lightness, lum the saturation (swapped)', () => {
    expect(px(hslPixel(unit([220, 40, 40]), 0, 0, 0))).toEqual([0, 0, 0])
    const g = px(hslPixel(unit([220, 40, 40]), 0, 0.5, 0))
    expect(g[0]).toBe(g[1])
    expect(g[0]).toBe(Math.round(((220 + 40) / 2) * 0.5))
    expect(px(hslPixel(unit([220, 40, 40]), 0, 1, 1))).toEqual([220, 40, 40])
  })

  test('fitColorMatrix: exact for an affine colour function', () => {
    const M = fitColorMatrix((c) => [1 - c[0], c[2], 0.5 * c[1] + 0.25])
    const want = [[-1, 0, 0, 1], [0, 0, 1, 0], [0, 0.5, 0, 0.25]]
    M.forEach((r, i) => r.forEach((v, j) => expect(v).toBeCloseTo(want[i][j], 9)))
  })
})
