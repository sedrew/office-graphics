/**
 * group-lines.test.ts — `c:hiLowLines` / `c:upDownBars` on a plain line chart
 * and `c:dropLines` on line / area / stock (GAPS 2.1 / 2.2).
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec, type LinePlot, type AreaPlot } from '../src/index.js'

const axes: ChartSpec['plotArea']['axes'] = [
  { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
  { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
]
const series = [
  { tx: 'A', val: [2, 6, 4] },
  { tx: 'B', val: [5, 3, 8] },
  { tx: 'C', val: [3, 4, 6] },
]
const chart = (plot: Partial<LinePlot> | Partial<AreaPlot>, type: 'line' | 'area' = 'line'): ChartSpec => ({
  categories: ['x', 'y', 'z'],
  plotArea: { plots: [{ type, grouping: 'standard', axIds: [0, 1], series, ...plot } as LinePlot], axes },
})
const marks = (s: ChartSpec) => {
  const svg = renderChartSVG(s, { width: 400, height: 300, debug: true }).svg
  const i = svg.indexOf('<g data-layer="marks">')
  return svg.slice(i, svg.indexOf('<g data-layer="category-axis">', i))
}
const lines = (g: string, color: string) =>
  [...g.matchAll(/<line ([^>]*)\/>/g)]
    .map((m) => m[1])
    .filter((a) => a.toUpperCase().includes(`STROKE="${color}"`))
    .map((a) => Object.fromEntries(['x1', 'y1', 'x2', 'y2'].map((k) => [k, +a.match(new RegExp(`\\b${k}="([^"]*)"`))![1]])))
const boxes = (g: string, color: string) => [...g.matchAll(/<rect ([^>]*)\/>/g)].map((m) => m[1]).filter((a) => a.toUpperCase().includes(`FILL="${color}"`))

describe('line chart group lines', () => {
  test('none by default', () => {
    expect(lines(marks(chart({})), '#000000')).toHaveLength(0)
  })
  test('hiLowLines: one vertical line per category, max → min of all series', () => {
    const ls = lines(marks(chart({ hiLowLines: { color: '#FF0000', width: 1 } })), '#FF0000')
    expect(ls).toHaveLength(3)
    for (const l of ls) expect(l.x1).toBeCloseTo(l.x2, 6)
    // category 0: 5 → 2, category 2: 8 → 4 — the spans are 3 / 4 units of the same scale
    const span = ls.map((l) => Math.abs(l.y2 - l.y1))
    expect(span[2] / span[0]).toBeCloseTo(4 / 3, 3)
    expect(span[1] / span[0]).toBeCloseTo(3 / 3, 3)
  })
  test('upDownBars: first vs last series — up where last > first, down otherwise', () => {
    const g = marks(chart({ upDownBars: { upBars: { fill: { color: '#00B050' } }, downBars: { fill: { color: '#C00000' } } } }))
    // A→C: 2→3 up, 6→4 down, 4→6 up
    expect(boxes(g, '#00B050')).toHaveLength(2)
    expect(boxes(g, '#C00000')).toHaveLength(1)
  })
  test('upDownBars default look: white up, #3F3F3F down', () => {
    const g = marks(chart({ upDownBars: {} }))
    expect(boxes(g, '#FFFFFF')).toHaveLength(2)
    expect(boxes(g, '#3F3F3F')).toHaveLength(1)
  })
  test('dropLines: every point down to the category axis', () => {
    const ls = lines(marks(chart({ dropLines: { color: '#7F7F7F' } })), '#7F7F7F')
    expect(ls).toHaveLength(9)
    const bottom = Math.max(...ls.map((l) => l.y2))
    for (const l of ls) {
      expect(l.x1).toBeCloseTo(l.x2, 6)
      expect(l.y2).toBeCloseTo(bottom, 6)
    }
  })
  test('stacked line: hi-low spans the stacked points (bottom series → top)', () => {
    const ls = lines(marks(chart({ grouping: 'stacked', hiLowLines: { color: '#FF0000' } })), '#FF0000')
    // stacked: x 2 → 10 (span 8), y 6 → 13 (7), z 4 → 18 (14)
    const span = ls.map((l) => Math.abs(l.y2 - l.y1))
    expect(span[1] / span[0]).toBeCloseTo(7 / 8, 3)
    expect(span[2] / span[0]).toBeCloseTo(14 / 8, 3)
  })
})

describe('drawing order (PowerPoint 16.93)', () => {
  test('line: drop lines under the series, up / down bars over them', () => {
    const g = marks(chart({ dropLines: { color: '#7F7F7F' }, upDownBars: { upBars: { fill: { color: '#00B050' } } } }))
    const firstSeries = g.indexOf('<path')
    expect(g.indexOf('#7F7F7F')).toBeLessThan(firstSeries)
    expect(g.toUpperCase().indexOf('#00B050')).toBeGreaterThan(firstSeries)
  })
  test('area: drop lines over the areas', () => {
    const g = marks(chart({ dropLines: { color: '#7F7F7F' } }, 'area'))
    expect(g.indexOf('#7F7F7F')).toBeGreaterThan(g.indexOf('<path'))
  })
})

describe('area / stock drop lines', () => {
  test('area: drop lines from each point', () => {
    expect(lines(marks(chart({ dropLines: { color: '#7F7F7F' } }, 'area')), '#7F7F7F')).toHaveLength(9)
  })
  test('stock: drop lines pass through', () => {
    const s: ChartSpec = {
      categories: ['x', 'y', 'z'],
      plotArea: { plots: [{ type: 'stock', axIds: [0, 1], series, dropLines: { color: '#7F7F7F' } }], axes },
    }
    expect(lines(marks(s), '#7F7F7F')).toHaveLength(9)
  })
})
