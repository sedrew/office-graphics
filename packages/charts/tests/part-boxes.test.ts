/**
 * part-boxes.test.ts — `c:title/c:spPr` and `c:legend/c:spPr`: the boxes'
 * fill and outline (GAPS 3.1 / 3.2). Title box = text + 3.6 pt a side × the
 * title band (PowerPoint 16.93: "Sales" in Unifont 14.4 pt → 43.1 × 21.72);
 * the legend box is the legend's own layout box.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

const base = (extra: Partial<ChartSpec> = {}): ChartSpec => ({
  categories: ['North', 'South', 'East', 'West'],
  plotArea: {
    plots: [{ type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: '2024', val: [42, 31, 27, 18] }, { tx: '2025', val: [39, 41, 25, 28] }] }],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, majorGridlines: {} },
    ],
  },
  title: { text: 'Sales' },
  legend: { position: 'b' },
  chartSpace: { txPr: { fontFamily: 'Unifont', fontSize: 12 } },
  ...extra,
})
const render = (s: ChartSpec) => renderChartSVG(s, { width: 432, height: 324, debug: true })
const layer = (svg: string, name: string) => {
  const i = svg.indexOf(`<g data-layer="${name}">`)
  return i < 0 ? '' : svg.slice(i, svg.indexOf('</g>', i))
}
const rects = (s: string) =>
  [...s.matchAll(/<rect ([^>]*)\/>/g)].map((m) => {
    const a = (k: string) => m[1].match(new RegExp(`\\b${k}="([^"]*)"`))?.[1]
    return { x: +a('x')!, y: +a('y')!, w: +a('width')!, h: +a('height')!, fill: a('fill'), stroke: a('stroke'), sw: a('stroke-width') }
  })

describe('title spPr', () => {
  test('absent → no box', () => {
    expect(rects(layer(render(base()).svg, 'title'))).toHaveLength(0)
  })
  test('fill + line → a box behind the text, the title band tall, 3.6 pt past the text a side', () => {
    const r = render(base({ title: { text: 'Sales', spPr: { fill: { color: '#FFF2CC' }, line: { color: '#C00000', width: 1 } } } }))
    const [b] = rects(layer(r.svg, 'title'))
    expect(b).toBeDefined()
    expect(b.fill?.toUpperCase()).toBe('#FFF2CC')
    expect(b.stroke?.toUpperCase()).toBe('#C00000')
    expect(b.h).toBeCloseTo(21.72, 1) // 1.3 × 14.4 + 3
    expect(b.y).toBeCloseTo(r.layout!.title!.y, 3)
    // centred on the text: "Sales" at 14.4 pt (mock advance 0.5 em) = 36 wide → 43.2 (PowerPoint, Unifont: 43.125)
    const t = r.layout!.title!
    expect(b.x + b.w / 2).toBeCloseTo(t.x + t.w / 2, 3)
    expect(b.w).toBeCloseTo(36 + 7.2, 3)
    // drawn before (under) the text
    const g = layer(r.svg, 'title')
    expect(g.indexOf('<rect')).toBeLessThan(g.indexOf('<text'))
  })
  test('fill "none" and no line → no box', () => {
    expect(rects(layer(render(base({ title: { text: 'Sales', spPr: { fill: 'none' } } })).svg, 'title'))).toHaveLength(0)
  })
  test('left-aligned title: the box hugs the text at the left', () => {
    const r = render(base({ title: { text: 'Sales', align: 'l', spPr: { line: { color: '#C00000' } } } }))
    const [b] = rects(layer(r.svg, 'title'))
    expect(b.w).toBeCloseTo(43.2, 3)
    expect(b.x).toBeLessThan(20)
  })
})

describe('legend spPr', () => {
  test('absent → no box', () => {
    expect(rects(layer(render(base()).svg, 'legend')).filter((b) => b.stroke)).toHaveLength(0)
  })
  test('fill + line → the legend layout box, painted first', () => {
    const r = render(base({ legend: { position: 'r', spPr: { fill: { color: '#DDEBF7' }, line: { color: '#1F4E79', width: 0.75 } } } }))
    const g = layer(r.svg, 'legend')
    const [b] = rects(g)
    const l = r.layout!.legend!
    expect(b.fill?.toUpperCase()).toBe('#DDEBF7')
    expect(b.stroke?.toUpperCase()).toBe('#1F4E79')
    expect([b.x, b.y, b.w, b.h]).toEqual([l.x, l.y, l.w, l.h].map((v) => expect.closeTo(v, 3)))
  })
})
