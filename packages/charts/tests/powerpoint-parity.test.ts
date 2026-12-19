/**
 * powerpoint-parity.test.ts — behaviours measured against PowerPoint exports
 * (pptx → PDF), one `describe` per divergence that was fixed.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

const layer = (svg: string, name: string): string => {
  const at = svg.indexOf(`<g data-layer="${name}"`)
  if (at < 0) return ''
  // the layer's own markup up to the next top-level layer
  const next = svg.indexOf('<g data-layer="', at + 10)
  return svg.slice(at, next < 0 ? undefined : next)
}
const paths = (svg: string) => [...svg.matchAll(/<path ([^>]*?)\/?>/g)].map((m) => m[1])
const attr = (a: string, k: string) => a.match(new RegExp(`\\b${k}="([^"]*)"`))?.[1]

const cartesian = (plot: Record<string, unknown>, categories = ['a', 'b', 'c']): ChartSpec =>
  ({
    categories,
    plotArea: {
      plots: [{ axIds: [0, 1], ...plot }],
      axes: [
        { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
        { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
      ],
    },
  }) as ChartSpec
const run = (s: ChartSpec, w = 400, h = 300) => renderChartSVG(s, { width: w, height: h, debug: true })

describe('area outline (PowerPoint: none without a:ln, the whole polygon with one)', () => {
  const area = (spPr?: Record<string, unknown>) =>
    cartesian({ type: 'area', grouping: 'standard', series: [{ tx: 'S', val: [1, 3, 2], ...(spPr ? { spPr } : {}) }] })

  test('no spPr.line → the area is not stroked at all', () => {
    const marks = paths(layer(run(area()).svg, 'marks'))
    expect(marks.length).toBe(1)
    expect(attr(marks[0], 'stroke')).toBeUndefined()
  })

  test('spPr.line → one closed path, filled and stroked (the whole outline, baseline included)', () => {
    const marks = paths(layer(run(area({ line: { color: '#FF0000', width: 2 } })).svg, 'marks'))
    expect(marks.length).toBe(1)
    expect(attr(marks[0], 'stroke')).toBe('#FF0000')
    expect(attr(marks[0], 'stroke-width')).toBe('2')
    expect(attr(marks[0], 'fill')).toBeDefined()
    expect(attr(marks[0], 'd')).toMatch(/Z\s*$/)
  })

  test('stacked: each band outlined by its own line only', () => {
    const s = cartesian({
      type: 'area',
      grouping: 'stacked',
      series: [
        { tx: 'A', val: [1, 2, 1] },
        { tx: 'B', val: [2, 1, 2], spPr: { line: { color: '#00FF00', width: 1 } } },
      ],
    })
    const marks = paths(layer(run(s).svg, 'marks'))
    expect(marks.map((m) => attr(m, 'stroke'))).toEqual([undefined, '#00FF00'])
  })
})
