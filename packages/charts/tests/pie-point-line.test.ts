import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

const pie = (dPt: NonNullable<ChartSpec['plotArea']['plots'][number]['series'][number]['dPt']>): ChartSpec => ({
  title: false,
  legend: false,
  plotArea: { axes: [], plots: [{ type: 'pie', series: [{ val: [1, 1, 1], dPt }] }] },
})
const strokes = (svg: string) => [...svg.matchAll(/<path[^>]*>/g)].map((m) => /stroke="([^"]+)"/.exec(m[0])?.[1] ?? 'none')

describe('pie: per-point outline (c:dPt/c:spPr/a:ln)', () => {
  test("a point's own ln wins over the default white separator; 'none' drops it", () => {
    const { svg } = renderChartSVG(pie([{ idx: 0, spPr: { line: 'none' } }, { idx: 1, spPr: { line: { color: '#FF0000', width: 2 } } }]), { width: 200, height: 200 })
    const s = strokes(svg)
    expect(s).toContain('#FF0000')
    expect(s).toContain('#FFFFFF')
    // three slices: one without outline, one red, one with the default separator
    expect(s.filter((c) => c === 'none').length).toBeGreaterThanOrEqual(1)
  })
})
