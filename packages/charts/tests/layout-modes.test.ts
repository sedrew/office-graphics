/**
 * layout-modes.test.ts — `c:manualLayout` `c:wMode` / `c:hMode` = `edge`
 * (GAPS 3.6): w / h as the right / bottom edge, fractions of the chart.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

const chart = (extra: Partial<ChartSpec['plotArea']> = {}, legend?: ChartSpec['legend']): ChartSpec => ({
  categories: ['a', 'b'],
  plotArea: {
    plots: [{ type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: 'S', val: [1, 2] }] }],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
    ],
    ...extra,
  },
  ...(legend ? { legend } : {}),
})
const dump = (s: ChartSpec) => renderChartSVG(s, { width: 400, height: 300, debug: true }).layout!

describe('wMode / hMode edge', () => {
  test('plot area: edge w / h = factor (edge − x / y)', () => {
    const edge = dump(chart({ layout: { x: 0.1, y: 0.2, w: 0.9, h: 0.8, wMode: 'edge', hMode: 'edge' } })).plotArea!
    const size = dump(chart({ layout: { x: 0.1, y: 0.2, w: 0.8, h: 0.6 } })).plotArea!
    for (const k of ['x', 'y', 'w', 'h'] as const) expect(edge[k]).toBeCloseTo(size[k], 6)
  })
  test('legend: edge size', () => {
    const edge = dump(chart({}, { position: 'r', layout: { x: 0.7, y: 0.3, w: 0.95, h: 0.6, wMode: 'edge', hMode: 'edge' } })).legend!
    const size = dump(chart({}, { position: 'r', layout: { x: 0.7, y: 0.3, w: 0.25, h: 0.3 } })).legend!
    expect(edge.w).toBeCloseTo(size.w, 6)
    expect(edge.h).toBeCloseTo(size.h, 6)
  })
  test('an edge left of x is out of range: the layout is dropped (automatic plot)', () => {
    const bad = dump(chart({ layout: { x: 0.5, y: 0.2, w: 0.4, h: 0.8, wMode: 'edge' } })).plotArea!
    const auto = dump(chart()).plotArea!
    expect(bad.w).toBeCloseTo(auto.w, 6)
  })
})
