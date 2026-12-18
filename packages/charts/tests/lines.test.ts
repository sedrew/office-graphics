/**
 * lines.test.ts — `a:ln` in charts: preset dashes, cap-inclusive dashes,
 * joins, compound lines and arrow ends on axes / gridlines / series lines.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

const spec = (o: { cat?: object; val?: object; series?: object; type?: 'bar' | 'line' } = {}): ChartSpec => ({
  categories: ['A', 'B', 'C'],
  plotArea: {
    plots: [
      o.type === 'line'
        ? ({ type: 'line', grouping: 'standard', axIds: [0, 1], series: [{ tx: 'S', val: [3, 5, 4], ...o.series }] } as never)
        : ({ type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: 'S', val: [3, 5, 4], ...o.series }] } as never),
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1, ...o.cat } as never,
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, majorGridlines: {}, ...o.val } as never,
    ],
  },
  legend: false,
  title: false,
})
const svg = (s: ChartSpec) => renderChartSVG(s, { width: 320, height: 220 }).svg

describe('chart lines', () => {
  test('a preset dash on gridlines scales with the width', () => {
    expect(svg(spec({ val: { majorGridlines: { width: 2, dash: 'sysDash' } } }))).toContain('stroke-dasharray="6,2"')
  })
  test('an arrow at the end of the category axis', () => {
    const out = svg(spec({ cat: { spPr: { line: { color: '#000000', width: 1.5, tail: { type: 'triangle' } } } } }))
    expect(out).toMatch(/<g id="axis-line-category"[^>]*>|<path d="M[\d.]+ [\d.]+ L[\d.]+ [\d.]+ L[\d.]+ [\d.]+ Z" fill="#000000"\/>/)
    expect((out.match(/fill="#000000"\/>/g) ?? []).length).toBeGreaterThanOrEqual(1)
  })
  test('a double series line: two bands, the join kept round', () => {
    const out = svg(spec({ type: 'line', series: { spPr: { line: { color: '#C00000', width: 6, compound: 'dbl' } } } }))
    expect((out.match(/stroke="#C00000" stroke-width="2"/g) ?? []).length).toBeGreaterThanOrEqual(2)
    expect(out).toMatch(/stroke="#C00000" stroke-width="2"[^>]*stroke-linejoin="round"/)
  })
  test('dashes include round caps (as in PowerPoint)', () => {
    const out = svg(spec({ type: 'line', series: { spPr: { line: { color: '#C00000', width: 3, dash: 'dash' } } } }))
    expect(out).toContain('stroke-dasharray="9,12"') // 4·3 − 3, 3·3 + 3 (series lines have round caps)
  })
})
