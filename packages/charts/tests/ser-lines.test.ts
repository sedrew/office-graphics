/**
 * ser-lines.test.ts — `c:barChart/c:serLines` (GAPS 2.3): stacked bars join
 * each series' segment end across the gap to the next category's.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec, type BarPlot } from '../src/index.js'

const chart = (p: Partial<BarPlot>): ChartSpec => ({
  categories: ['a', 'b', 'c'],
  plotArea: {
    plots: [{ type: 'bar', barDir: 'col', grouping: 'stacked', overlap: 100, axIds: [0, 1], series: [{ tx: 'S1', val: [1, 2, 3] }, { tx: 'S2', val: [2, 2, 1] }], ...p }],
    axes: [
      { id: 0, kind: 'cat', axPos: p.barDir === 'bar' ? 'l' : 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: p.barDir === 'bar' ? 'b' : 'l', crossAx: 0 },
    ],
  },
})
const run = (s: ChartSpec) => renderChartSVG(s, { width: 400, height: 300, debug: true })
const red = (svg: string) =>
  [...svg.matchAll(/<line ([^>]*)\/>/g)]
    .map((m) => m[1])
    .filter((a) => a.toUpperCase().includes('STROKE="#FF0000"'))
    .map((a) => Object.fromEntries(['x1', 'y1', 'x2', 'y2'].map((k) => [k, +a.match(new RegExp(`\\b${k}="([^"]*)"`))![1]])))
const rect = (bars: { series: number; category: number; rect: number[] }[], s: number, c: number) => bars.find((b) => b.series === s && b.category === c)!.rect

describe('serLines', () => {
  test('stacked columns: (series × gaps) lines from top edge to top edge', () => {
    const r = run(chart({ serLines: { color: '#FF0000' } }))
    const ls = red(r.svg)
    expect(ls).toHaveLength(4)
    const bars = r.layout!.bars!
    // series 0, a → b: from the right edge of a's segment top to the left edge of b's
    const [ax, ay, aw] = rect(bars, 0, 0)
    const [bx, by] = rect(bars, 0, 1)
    const l = ls.find((q) => Math.abs(q.x1 - (ax + aw)) < 1 && Math.abs(q.y1 - ay) < 1)!
    expect(l).toBeDefined()
    expect(l.x2).toBeCloseTo(bx, 0)
    expect(l.y2).toBeCloseTo(by, 0)
  })
  test('100 % stacked: drawn', () => {
    expect(red(run(chart({ grouping: 'percentStacked', serLines: { color: '#FF0000' } })).svg)).toHaveLength(4)
  })
  test('clustered: ignored (stacked bars only)', () => {
    expect(red(run(chart({ grouping: 'clustered', overlap: undefined, serLines: { color: '#FF0000' } })).svg)).toHaveLength(0)
  })
  test('horizontal stacked bars: vertical gaps joined at the right ends', () => {
    const r = run(chart({ barDir: 'bar', serLines: { color: '#FF0000' } }))
    const ls = red(r.svg)
    expect(ls).toHaveLength(4)
    const bars = r.layout!.bars!
    const [ax, , aw] = rect(bars, 1, 0)
    expect(ls.some((q) => Math.abs(q.x1 - (ax + aw)) < 1)).toBe(true)
  })
  test('absent: none', () => {
    expect(red(run(chart({})).svg)).toHaveLength(0)
  })
})
