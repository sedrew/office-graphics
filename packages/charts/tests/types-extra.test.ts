/**
 * types-extra.test.ts — stock, pie of pie / bar of pie, surface charts.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

const render = (s: ChartSpec) => renderChartSVG(s, { width: 400, height: 300 }).svg
const days = ['Mon', 'Tue', 'Wed', 'Thu']
const axes = [
  { id: 0, kind: 'cat' as const, axPos: 'b' as const, crossAx: 1 },
  { id: 1, kind: 'val' as const, axPos: 'l' as const, crossAx: 0 },
]

describe('stock', () => {
  const hlc = (extra: object = {}): ChartSpec => ({
    categories: days,
    plotArea: {
      plots: [{ type: 'stock', axIds: [0, 1], series: [{ tx: 'High', val: [5, 6, 7, 8] }, { tx: 'Low', val: [1, 2, 3, 4] }, { tx: 'Close', val: [3, 4, 5, 6] }], ...extra }],
      axes,
    },
    legend: { position: 'b' },
  })
  test('high-low lines: one black line per category; series draw no line', () => {
    const svg = render(hlc({ hiLowLines: {} }))
    expect((svg.match(/stroke="#000000"/g) ?? []).length).toBe(4)
    expect(render(hlc())).not.toContain('stroke="#000000"')
  })
  test('up/down bars: white when close > open, #3F3F3F when it falls', () => {
    const svg = render({
      categories: days,
      plotArea: {
        plots: [{
          type: 'stock', axIds: [0, 1], hiLowLines: {}, upDownBars: {},
          series: [{ tx: 'Open', val: [2, 5, 3, 6] }, { tx: 'High', val: [5, 6, 7, 8] }, { tx: 'Low', val: [1, 2, 3, 4] }, { tx: 'Close', val: [4, 3, 5, 5] }],
        }],
        axes,
      },
      legend: false,
    })
    expect((svg.match(/fill="#FFFFFF"/gi) ?? []).length).toBeGreaterThanOrEqual(2)
    expect((svg.match(/fill="#3F3F3F"/gi) ?? []).length).toBe(2)
  })
})

describe('ofPie', () => {
  const spend = (type: 'pie' | 'bar', extra: object = {}): ChartSpec => ({
    categories: ['Rent', 'Food', 'Travel', 'Books', 'Gifts', 'Fees', 'Misc'],
    plotArea: { plots: [{ type: 'ofPie', ofPieType: type, gapWidth: 100, serLines: {}, series: [{ tx: 'S', val: [40, 25, 15, 8, 5, 4, 3] }], ...extra }], axes: [] },
    legend: false,
  })
  const fills = (svg: string) => (svg.match(/<path [^>]*fill="#/g) ?? []).length
  test('auto split: the last 3 points go to the second pie, the main pie gets one slice for them', () => {
    // main: 4 kept + 1 combined; second: 3
    expect(fills(render(spend('pie')))).toBe(8)
  })
  test('bar of pie: the split points stack in a bar; two series lines join it', () => {
    const svg = render(spend('bar'))
    expect(fills(svg)).toBe(5)
    // (the chart's own white background is a rect too)
    expect((svg.match(/<rect [^>]*fill="#(?!FFFFFF)/gi) ?? []).length).toBe(3)
    expect((svg.match(/<line [^>]*stroke="#000000"/g) ?? []).length).toBe(2)
  })
  test('splitType pos / val pick the second plot', () => {
    expect(fills(render(spend('pie', { splitType: 'pos', splitPos: 2 })))).toBe(8) // 5 + 1 + 2
    expect(fills(render(spend('pie', { splitType: 'val', splitPos: 10 })))).toBe(8) // <10: Books…Misc = 4 → 3 + 1 + 4
  })
})

describe('surface', () => {
  const grid = (type: 'surface' | 'surface3D', extra: object = {}): ChartSpec => ({
    categories: ['X1', 'X2', 'X3'],
    plotArea: {
      plots: [{ type, axIds: [0, 1], series: [{ tx: 'Y1', val: [5, 15, 25] }, { tx: 'Y2', val: [12, 22, 32] }], ...extra }],
      axes: [axes[0], { ...axes[1], scaling: { min: 0, max: 40 }, majorUnit: 10 }],
    },
    legend: { position: 'b' },
  })
  test('the legend lists the value bands', () => {
    const svg = render(grid('surface'))
    for (const b of ['0-10', '10-20', '20-30', '30-40']) expect(svg).toContain(`>${b}<`)
  })
  test('bands take the theme accents in turn', () => {
    const svg = render(grid('surface'))
    expect(svg).toContain('#4472C4') // legend key, band 0
    expect(svg).toContain('#ED7D31')
  })
  test('a wireframe draws lines only; the top view has no walls, 3-D does', () => {
    const wire = render(grid('surface', { wireframe: true }))
    expect(wire).not.toMatch(/<path [^>]*fill="#[0-9a-f]{6}"/i)
    expect(render(grid('surface3D')).length).toBeGreaterThan(render(grid('surface')).length)
  })
})
