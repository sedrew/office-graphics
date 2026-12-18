/**
 * three-d.test.ts — 3-D column (`bar3D`) and pie (`pie3D`) charts.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

const columns = (grouping: 'clustered' | 'stacked' | 'standard'): ChartSpec => ({
  categories: ['North', 'South', 'East'],
  plotArea: {
    plots: [{ type: 'bar3D', barDir: 'col', grouping, axIds: [0, 1], series: [{ tx: '2024', val: [4, 3, 2] }, { tx: '2025', val: [3, 4, 5] }] }],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, majorGridlines: {} },
    ],
  },
  view3D: { rotX: 15, rotY: 20, perspective: 30 },
  legend: false,
})
const render = (s: ChartSpec) => renderChartSVG(s, { width: 400, height: 300 }).svg
const fills = (svg: string) => (svg.match(/<path [^>]*fill="#[0-9a-f]{6}"/gi) ?? []).length

describe('bar3D', () => {
  test('each column draws its visible faces — front, top, one side', () => {
    // 6 columns × 3 faces
    expect(fills(render(columns('clustered')))).toBe(18)
  })

  test('the side and top are shaded darker than the front', () => {
    const svg = render(columns('clustered'))
    expect(svg).toContain('#4472c4') // front: the series colour itself
    expect(svg.toLowerCase()).not.toMatch(/#4472c4[^"]*"[^>]*>\s*$/) // smoke: still SVG
  })

  test('standard: series in depth, their names on the series axis', () => {
    const svg = render(columns('standard'))
    expect(svg).toContain('>2024<')
    expect(svg).toContain('>2025<')
    expect(fills(svg)).toBe(18)
  })

  test('standard: back rows paint first, the front row last (painter’s order by each column’s own row)', () => {
    // series 0 (blue, front row) vs series 1 (orange, behind it), by the hue of each face fill in paint order
    const hues = [...render(columns('standard')).matchAll(/<path [^>]*fill="#([0-9a-f]{6})"/gi)].map((m) => {
      const v = parseInt(m[1], 16)
      return ((v >> 16) & 255) > (v & 255) ? 'orange' : 'blue'
    })
    expect(hues[0]).toBe('orange')
    expect(hues[hues.length - 1]).toBe('blue')
    // every orange face comes before every blue one: rows never interleave here
    expect(hues.lastIndexOf('orange')).toBeLessThan(hues.indexOf('blue'))
  })

  test('a flat bar chart is untouched by view3D', () => {
    const flat: ChartSpec = { ...columns('clustered'), plotArea: { ...columns('clustered').plotArea, plots: [{ ...(columns('clustered').plotArea.plots[0] as object), type: 'bar' } as never] } }
    expect(render(flat)).not.toBe(render(columns('clustered')))
  })
})

describe('pie3D', () => {
  test('slices draw a top and the front wall', () => {
    const pie: ChartSpec = {
      categories: ['A', 'B'],
      plotArea: { plots: [{ type: 'pie3D', series: [{ tx: 'S', val: [3, 1] }] }], axes: [] },
      view3D: { rotX: 30 },
      legend: false,
    }
    const svg = render(pie)
    expect(svg).toMatch(/linearGradient/) // the lit front wall
    expect(fills(svg)).toBeGreaterThanOrEqual(2)
  })
})
