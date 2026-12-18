/**
 * chart-parts.test.ts — legend / title / chart area: overlay, `tr`, legend
 * entries, manual legend, plot area fill, chart-wide text, data table, styles.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'
import { styleLook, lum } from '../src/chart-style.js'

const base = (extra: Partial<ChartSpec> = {}): ChartSpec => ({
  categories: ['North', 'South', 'East'],
  plotArea: {
    plots: [{ type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: '2024', val: [4, 3, 2] }, { tx: '2025', val: [3, 4, 5] }, { tx: '2026', val: [2, 5, 3] }] }],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, majorGridlines: {} },
    ],
  },
  title: { text: 'Sales' },
  legend: { position: 'r' },
  ...extra,
})
const plot = (s: ChartSpec) => renderChartSVG(s, { width: 432, height: 324, debug: true }).layout!.plotArea!
const svg = (s: ChartSpec) => renderChartSVG(s, { width: 432, height: 324 }).svg

describe('overlay', () => {
  test('a title over the plot leaves the plot its top', () => {
    expect(plot(base({ title: { text: 'Sales', overlay: true } })).y).toBeLessThan(plot(base()).y)
  })
  test('a legend over the plot leaves the plot its width', () => {
    expect(plot(base({ legend: { position: 'r', overlay: true } })).w).toBeGreaterThan(plot(base()).w)
  })
})

describe('legend', () => {
  test('tr: the plot gives way on the right AND below the corner legend', () => {
    const r = plot(base())
    const tr = plot(base({ legend: { position: 'tr' } }))
    expect(tr.w).toBeCloseTo(r.w, 1)
    expect(tr.y).toBeGreaterThan(r.y + 20)
  })
  test('legendEntry delete drops that entry', () => {
    const out = svg(base({ legend: { position: 'r', entries: [{ idx: 1, delete: true }] } }))
    expect(out).toContain('>2024<')
    expect(out).not.toContain('>2025<')
    expect(out).toContain('>2026<')
  })
  test('a manual legend moves, the plot still makes room as for its position', () => {
    const at = { x: 0.1, y: 0.1 }
    expect(plot(base({ legend: { position: 'r', layout: at } }))).toEqual(plot(base()))
    expect(svg(base({ legend: { position: 'r', layout: at } }))).not.toBe(svg(base()))
  })
})

describe('chart area', () => {
  test('plotArea spPr fills and outlines the inner plot box', () => {
    const out = svg(base({ plotArea: { ...base().plotArea, spPr: { fill: { color: '#E2EFDA' }, line: { color: '#C00000', width: 1.5 } } } }))
    expect(out).toMatch(/fill="#E2EFDA"[^>]*stroke="#C00000"/i)
  })
  test('chartSpace txPr sets every text; the title follows at 1.2 ×', () => {
    const out = svg(base({ chartSpace: { txPr: { fontSize: 16, color: '#C00000' } } }))
    expect(out).toMatch(/font-size:16px" fill="#C00000"/)
    expect(out).toMatch(/font-size:19.2px/)
  })
  test('a data table: header row of categories, a row per series, the plot shrinks', () => {
    const t = base({ legend: { position: 'b' }, plotArea: { ...base().plotArea, dTable: { showHorzBorder: true, showVertBorder: true, showOutline: true, showKeys: true } } })
    const out = svg(t)
    for (const v of ['>4<', '>3<', '>5<']) expect(out).toContain(v)
    expect(plot(t).h).toBeLessThan(plot(base({ legend: { position: 'b' } })).h)
  })
})

describe('c:style', () => {
  const acc = ['#4F81BD', '#C0504D', '#9BBB59', '#8064A2', '#4BACC6', '#F79646']
  test('colours match PowerPoint 16.93 (linear-RGB shade / tint)', () => {
    expect(styleLook(2, acc).palette).toEqual(['#4572A7', '#AA4643', '#89A54E', '#71588F', '#4198AF', '#DB843D'])
    expect(styleLook(3, acc).palette.slice(0, 4)).toEqual(['#385D8A', '#426DA1', '#4B7BB4', '#7394C5'])
    expect(styleLook(1, acc).palette[0]).toBe('#555555')
  })
  test('rows: dark background (41–48), tinted plot + border (33–40)', () => {
    expect(styleLook(42, acc)).toMatchObject({ chartFill: '#000000', plotFill: '#3F3F3F', fontColor: '#FFFFFF' })
    expect(styleLook(34, acc)).toMatchObject({ chartBorder: '#868686', plotFill: '#E7E7E7' })
    expect(lum('#4F81BD', { m: 0.5 })).toBe('#385D8A')
  })
  test('a series colour of its own beats the style', () => {
    const own = base({ style: 3, plotArea: { ...base().plotArea, plots: [{ ...(base().plotArea.plots[0] as object), series: [{ tx: 'A', val: [1, 2, 3], spPr: { fill: { color: '#123456' } } }] } as never] } })
    expect(svg(own)).toContain('#123456')
  })
})
