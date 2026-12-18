/**
 * geometry.test.ts — the math layer, tested purely on numbers (no SVG).
 */
import { describe, test, expect } from 'vitest'
import {
  linearScale,
  logScale,
  bandScale,
  niceNum,
  niceDomain,
  tickValues,
  minorTickValues,
  crisp,
  computeBars,
  partition,
} from '../src/geometry/index.js'

describe('linearScale', () => {
  test('maps domain endpoints to range endpoints', () => {
    const s = linearScale([0, 100], [0, 200])
    expect(s(0)).toBe(0)
    expect(s(50)).toBe(100)
    expect(s(100)).toBe(200)
  })

  test('reversed range (value axis: bottom→top)', () => {
    const s = linearScale([0, 10], [300, 0])
    expect(s(0)).toBe(300)
    expect(s(10)).toBe(0)
    expect(s(5)).toBe(150)
  })

  test('invert round-trips', () => {
    const s = linearScale([-5, 15], [0, 400])
    expect(s.invert(s(7))).toBeCloseTo(7, 10)
  })

  test('degenerate domain does not divide by zero', () => {
    const s = linearScale([4, 4], [0, 100])
    expect(Number.isFinite(s(4))).toBe(true)
  })
})

describe('logScale', () => {
  test('powers of base land at even spacing', () => {
    const s = logScale([1, 1000], [0, 300])
    expect(s(1)).toBeCloseTo(0, 6)
    expect(s(10)).toBeCloseTo(100, 6)
    expect(s(100)).toBeCloseTo(200, 6)
    expect(s(1000)).toBeCloseTo(300, 6)
  })
})

describe('bandScale', () => {
  test('centers sit mid-slot, between-mode via start/step', () => {
    const b = bandScale(4, [0, 400])
    expect(b.step).toBe(100)
    expect(b.center(0)).toBe(50)
    expect(b.center(3)).toBe(350)
    expect(b.start(2)).toBe(200)
  })
})

describe('niceNum', () => {
  test('rounds to 1/2/5/10 decades', () => {
    expect(niceNum(0.9, false)).toBeCloseTo(1)
    expect(niceNum(3.1, false)).toBeCloseTo(5)
    expect(niceNum(7, false)).toBeCloseTo(10)
    expect(niceNum(2.5, true)).toBeCloseTo(2)
  })
})

describe('niceDomain', () => {
  test('typical positive range', () => {
    const d = niceDomain(0, 27, 5)
    expect(d.min).toBe(0)
    expect(d.max).toBeGreaterThanOrEqual(27)
    expect(d.max % d.step).toBeCloseTo(0, 9)
  })

  test('nices the STEP, not the range — matches PowerPoint (1124 → 0..1200 step 200)', () => {
    const d = niceDomain(0, 1124, 6, true)
    expect(d.step).toBe(200)
    expect(d.max).toBe(1200)
    expect(d.min).toBe(0)
    // → 7 gridlines
    expect((d.max - d.min) / d.step + 1).toBe(7)
  })

  test('major unit is the smallest of 1/2/5×10ᵏ giving ≤ 10 intervals (PowerPoint 16.93)', () => {
    // measured: stacked max 63 → 0..70 / 10, line max 1850 → 0..2000 / 200, 1124 → 0..1200 / 200
    expect(niceDomain(0, 63, 10, true)).toEqual({ min: 0, max: 70, step: 10 })
    expect(niceDomain(300, 1850)).toEqual({ min: 0, max: 2000, step: 200 })
    expect(niceDomain(0, 1124, 10, true)).toEqual({ min: 0, max: 1200, step: 200 })
  })

  test('includeZero stretches a non-zero-based range to the baseline', () => {
    const d = niceDomain(12, 30, 5, true)
    expect(d.min).toBe(0)
  })

  test('flat series is padded, not zero-width', () => {
    const d = niceDomain(10, 10, 5)
    expect(d.max).toBeGreaterThan(d.min)
  })

  test('negative range', () => {
    const d = niceDomain(-45, -5, 5)
    expect(d.min).toBeLessThanOrEqual(-45)
    expect(d.max).toBeGreaterThanOrEqual(-5)
  })
})

describe('tickValues', () => {
  test('inclusive of ends at exact multiples', () => {
    expect(tickValues(0, 10, 2)).toEqual([0, 2, 4, 6, 8, 10])
  })

  test('kills floating-point dust', () => {
    const ticks = tickValues(0, 1, 0.1)
    expect(ticks).toContain(0.3)
    expect(ticks.every((t) => t.toString().length <= 3)).toBe(true)
  })

  test('minor ticks subdivide each interval', () => {
    expect(minorTickValues([0, 10], 2)).toEqual([5])
    expect(minorTickValues([0, 2, 4], 2)).toEqual([1, 3])
  })
})

describe('crisp', () => {
  test('odd stroke → half pixel, even → integer', () => {
    expect(crisp(10.2, 1)).toBe(10.5)
    expect(crisp(10.8, 2)).toBe(11)
  })
})

describe('computeBars', () => {
  const plot = { x: 0, y: 0, w: 300, h: 200 }
  // value axis: 0..10 over height, bottom-up
  const valueAt = (v: number) => 200 - (v / 10) * 200
  const baseline = valueAt(0)

  test('clustered: bars fill the cluster width, gap on both sides', () => {
    const rects = computeBars({
      plot,
      values: [
        [5, 10],
        [2, 8],
      ],
      grouping: 'clustered',
      valueAt,
      baseline,
      gapWidth: 150,
      overlap: -27,
    })
    expect(rects).toHaveLength(4)
    // gapWidth is a % of ONE bar: units = 2 + 0.27 = 2.27, barW = 150 / (2.27 + 1.5),
    // clusterW = barW · 2.27, clusterPad = (150 − clusterW) / 2 = 0.75 · barW
    const barW = 150 / 3.77
    const cat0 = rects.filter((r) => r.category === 0).sort((a, b) => a.x - b.x)
    expect(cat0[0].w).toBeCloseTo(barW, 6)
    expect(cat0[0].x).toBeCloseTo(0.75 * barW, 6)
    // cluster stays within its slot
    const right = cat0[cat0.length - 1]
    expect(right.x + right.w).toBeLessThanOrEqual(150 + 1e-6)
    // bar height reflects value 5 → half of plot
    expect(cat0[0].h).toBeCloseTo(100, 6)
  })

  test('stacked: one bar per category, series accumulate from baseline', () => {
    const rects = computeBars({
      plot,
      values: [
        [3, 4],
        [2, 1],
      ],
      grouping: 'stacked',
      valueAt,
      baseline,
    })
    const cat0 = rects.filter((r) => r.category === 0)
    expect(cat0).toHaveLength(2)
    // both share x and width
    expect(cat0[0].x).toBeCloseTo(cat0[1].x, 6)
    expect(cat0[0].w).toBeCloseTo(cat0[1].w, 6)
    // total stacked height for [3,2] = 5 → half the plot
    const top = Math.min(...cat0.map((r) => r.y))
    const bottom = Math.max(...cat0.map((r) => r.y + r.h))
    expect(bottom - top).toBeCloseTo(100, 6)
  })

  test('percentStacked: category totals normalise to full height', () => {
    const rects = computeBars({
      plot,
      values: [
        [1, 1],
        [3, 9],
      ],
      grouping: 'percentStacked',
      // domain is a fraction [0,1]
      valueAt: (v: number) => 200 - v * 200,
      baseline: 200,
    })
    for (const ci of [0, 1]) {
      const cat = rects.filter((r) => r.category === ci)
      const total = cat.reduce((s, r) => s + r.h, 0)
      expect(total).toBeCloseTo(200, 4)
    }
  })

  test('null values produce no bar', () => {
    const rects = computeBars({
      plot,
      values: [[5, null, 3]],
      grouping: 'clustered',
      valueAt,
      baseline,
    })
    expect(rects.map((r) => r.category)).toEqual([0, 2])
  })
})

describe('partition', () => {
  test('carves title, legend and gutters out of the draw box', () => {
    const r = partition({
      drawBox: { x: 0, y: 0, w: 400, h: 300 },
      borderWidth: 0,
      padding: 5,
      titleHeight: 20,
      legend: { size: 22, pos: 'b' },
      gutters: { left: 30, bottom: 18 },
    })
    expect(r.titleBox).toEqual({ x: 5, y: 5, w: 390, h: 20 })
    expect(r.legendBox).toEqual({ x: 5, y: 273, w: 390, h: 22 })
    // plot = remaining minus gutters
    expect(r.plotArea.x).toBe(35)
    expect(r.plotArea.y).toBe(25)
    expect(r.plotArea.w).toBe(360)
    expect(r.plotArea.h).toBe(300 - 5 - 5 - 20 - 22 - 18)
  })
})
