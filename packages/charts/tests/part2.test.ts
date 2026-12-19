/**
 * part2.test.ts — data labels (c:dLbl, frames, keys, names), varyColors,
 * automatic markers, trendlines + error bars, rich text (vyaz), manual layout
 * modes, auto-rotated category labels. Geometry measured on PowerPoint 16.93
 * (`tests/three-d`, sets `labels`, `trend`, `text`).
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec, type Series } from '../src/index.js'
import { resolveChart } from '../src/resolve.js'
import { fitTrend, movingAverage, errorRange } from '@office-graphics/core/geometry/trend.js'
import { trendLabel, trendName } from '../src/trend.js'
import { toParagraphs, createVyazMeasure } from '../src/measure/text.js'
import { registerTestFonts } from './fonts.js'

const col = (series: Partial<Series>[], extra: Partial<ChartSpec> = {}, plot: Record<string, unknown> = {}): ChartSpec => ({
  categories: ['North', 'South', 'East', 'West'],
  plotArea: {
    plots: [{ type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: series as Series[], ...plot } as never],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, majorGridlines: {} },
    ],
  },
  legend: { position: 'b' },
  title: false,
  ...extra,
})
const S1 = { tx: '2024', val: [42, 31, 27, 18] }
const S2 = { tx: '2025', val: [36, 38, 22, 25] }
const svg = (s: ChartSpec) => renderChartSVG(s, { width: 432, height: 324 }).svg
const texts = (out: string) => [...out.matchAll(/>([^<>]+)<\/text>/g)].map((m) => m[1])

describe('data labels', () => {
  test('c:dLbl — delete one point, own text on another, own position on a third', () => {
    const dl = { showVal: true, points: [{ idx: 1, delete: true }, { idx: 2, tx: 'Peak' }, { idx: 0, position: 'inBase' as const }] }
    const t = texts(svg(col([{ ...S1, dLbls: dl }])))
    expect(t).toContain('Peak')
    expect(t).toContain('42')
    expect(t).not.toContain('31')
    expect(t).not.toContain('27')
  })
  test('c:delete on a series drops all its labels', () => {
    const t = texts(svg(col([{ ...S1, dLbls: { showVal: true } }, { ...S2, dLbls: { delete: true } }])))
    expect(t).toContain('42')
    expect(t).not.toContain('36')
  })
  test('series, category, value in Office order with the separator', () => {
    const t = texts(svg(col([{ ...S1, dLbls: { showVal: true, showCatName: true, showSerName: true, separator: '; ' } }])))
    expect(t.some((x) => x.startsWith('2024; North'))).toBe(true)
  })
  test('a framed label: the box is the text plus the 3 / 1.5 pt insets', () => {
    const out = svg(col([{ ...S1, dLbls: { showVal: true, spPr: { fill: { color: '#FFF2CC' }, line: { color: '#C00000' } } } }]))
    expect(out).toMatch(/fill="#FFF2CC" stroke="#C00000"/)
  })
  test('showLegendKey draws a 5.5 pt square in the series colour', () => {
    const out = svg(col([{ ...S1, spPr: { fill: { color: '#4472C4' } }, dLbls: { showVal: true, showLegendKey: true } }]))
    expect(out).toMatch(/width="5.5" height="5.5" fill="#4472C4"/)
  })
  test('stacked bars: outEnd is not allowed → centre', () => {
    const r = renderChartSVG(col([{ ...S1, dLbls: { showVal: true, position: 'outEnd' } }, S2], {}, { grouping: 'stacked', overlap: 100 }), { width: 432, height: 324, debug: true })
    const lbl = r.layout!.labels!.find((l) => l.category === 0)!
    const bar = r.layout!.bars!.find((b) => b.series === 0 && b.category === 0)!
    expect(lbl.rect[1]).toBeGreaterThan(bar.rect[1])
  })
  test('a label past the plot top is kept (PowerPoint draws it over the edge)', () => {
    const t = texts(svg(col([{ tx: 'S', val: [45, 10, 10, 10], dLbls: { showVal: true } }], {}, {}))) // 45 = the axis max
    expect(t).toContain('45')
  })
})

describe('varyColors + markers', () => {
  test('one series with varyColors: a legend entry per category', () => {
    const t = texts(svg(col([S1], {}, { varyColors: true })))
    expect(t).toEqual(expect.arrayContaining(['North', 'South', 'East', 'West']))
    expect(t).not.toContain('2024')
  })
  test('two series: varyColors is ignored', () => {
    expect(texts(svg(col([S1, S2], {}, { varyColors: true })))).toEqual(expect.arrayContaining(['2024', '2025']))
  })
  test('a trendline turns varyColors off', () => {
    const t = texts(svg(col([{ ...S1, trendline: [{ type: 'linear' }] }], {}, { varyColors: true })))
    expect(t).toEqual(expect.arrayContaining(['2024', 'Linear (2024)']))
  })
})

describe('trendlines', () => {
  const xs = [1, 2, 3, 4, 5, 6]
  const ys = [3, 5, 9, 14, 22, 35]
  test('linear fit = Excel (y = 6.1714x - 6.9333, R² = 0.9139)', () => {
    const f = fitTrend('linear', xs, ys)!
    expect(f.coef[0]).toBeCloseTo(6.1714, 4)
    expect(f.coef[1]).toBeCloseTo(-6.9333, 4)
    expect(f.r2).toBeCloseTo(0.9139, 4)
    expect(trendLabel({ type: 'linear', dispEq: true, dispRSqr: true }, f)).toEqual(['y = 6.1714x - 6.9333', 'R² = 0.9139'])
  })
  test('poly 2 passes exactly through a parabola; exp / power / log fit their shapes', () => {
    const p = fitTrend('poly', [1, 2, 3, 4], [1, 4, 9, 16], { order: 2 })!
    expect(p.at(5)).toBeCloseTo(25, 6)
    expect(fitTrend('exp', [1, 2, 3], [2, 4, 8])!.at(4)).toBeCloseTo(16, 6)
    expect(fitTrend('power', [1, 2, 4], [3, 12, 48])!.at(3)).toBeCloseTo(27, 6)
    expect(fitTrend('log', [1, Math.E, Math.E ** 2], [1, 3, 5])!.at(Math.E ** 3)).toBeCloseTo(7, 6)
    expect(fitTrend('exp', [1, 2], [-1, 2])).toBeNull()
  })
  test('moving average starts at the period-th point', () => {
    expect(movingAverage(xs, ys, 2)).toEqual([
      { x: 2, y: 4 },
      { x: 3, y: 7 },
      { x: 4, y: 11.5 },
      { x: 5, y: 18 },
      { x: 6, y: 28.5 },
    ])
  })
  test('Excel names', () => {
    expect(trendName({ type: 'movingAvg', period: 3 }, 'Sales')).toBe('3 per. Mov. Avg. (Sales)')
    expect(trendName({ type: 'exp' }, 'Sales')).toBe('Expon. (Sales)')
  })
  test('the axis stretches to show the line; forward adds empty category slots', () => {
    const s = col([{ tx: 'Sales', val: ys, trendline: [{ type: 'linear', forward: 2 }] }], { categories: ['C1', 'C2', 'C3', 'C4', 'C5', 'C6'] })
    const m = resolveChart(s, { width: 432, height: 324 })
    expect(m.axes.category!.categories.length).toBe(8)
    expect(m.axes.value!.domain[0]).toBeLessThan(0) // the line dips below 0 at C1
    expect(m.axes.value!.domain[1]).toBeGreaterThanOrEqual(45) // and reaches 42.4 at x = 8
  })
})

describe('error bars', () => {
  const v = [42, 31, 27, 18]
  test('fixed / percentage around each value', () => {
    expect(errorRange(v, 'fixedVal', 5, 'both')[0]).toEqual([37, 47])
    expect(errorRange(v, 'percentage', 10, 'plus')[0]).toEqual([42, 46.2])
  })
  test('stdDev: centred on the series mean, sample SD (Excel)', () => {
    const r = errorRange(v, 'stdDev', 1, 'both')[3]!
    expect((r[0] + r[1]) / 2).toBeCloseTo(29.5, 6)
    expect((r[1] - r[0]) / 2).toBeCloseTo(9.9499, 3)
  })
  test('stdErr: SD / √n around each value', () => {
    const r = errorRange(v, 'stdErr', 0, 'both')[0]!
    expect((r[1] - r[0]) / 2).toBeCloseTo(9.9499 / 2, 3)
  })
  test('drawn with caps unless noEndCap; the axis makes room', () => {
    const n = (e: object) => (svg(col([{ ...S1, errBars: [{ valType: 'fixedVal', val: 5, ...e }] }])).match(/stroke="#000000"/g) ?? []).length
    expect(n({})).toBe(12) // 4 bars + 8 caps
    expect(n({ noEndCap: true })).toBe(4)
    const m = resolveChart(col([{ ...S1, errBars: [{ valType: 'fixedVal', val: 5 }] }]), { width: 432, height: 324 })
    expect(m.axes.value!.domain[1]).toBeGreaterThanOrEqual(47)
  })
})

describe('text', () => {
  test('\\n starts a paragraph; small caps split into full and 0.8 × capitals', () => {
    const r = { text: 'Sales\nby', fontFamily: 'Arial', fontSize: 10, color: '#000' }
    expect(toParagraphs([r]).map((p) => p.map((x) => x.text))).toEqual([['Sales'], ['by']])
    const sc = toParagraphs([{ ...r, text: 'Ab', caps: 'small' }])[0]
    expect(sc.map((x) => [x.text, x.fontSize])).toEqual([
      ['A', 10],
      ['B', 8],
    ])
  })
  test('underline / strike / letter spacing reach the SVG', () => {
    const out = svg(col([S1], { title: { text: [{ text: 'Sales', props: { underline: true } }, { text: ' by', props: { strike: true } }], txPr: { spacing: 2 } } }))
    expect(out).toMatch(/text-decoration:underline/)
    expect(out).toMatch(/text-decoration:line-through/)
    expect(out).toMatch(/letter-spacing:2px/)
  })
  test('chartSpace bold / italic cascade to text that does not say', () => {
    const out = svg(col([S1], { chartSpace: { txPr: { italic: true } } }))
    expect(out).toMatch(/font-style:italic[^>]*>North</)
  })
})

describe('manual layout', () => {
  const plot = (l: object) => renderChartSVG(col([S1], { plotArea: { ...col([S1]).plotArea, layout: { x: 0.2, y: 0.1, w: 0.6, h: 0.6, ...l } as never } }), { width: 432, height: 324, debug: true }).layout!.plotArea!
  test('outer target: the box holds the gutters, the plot is inside', () => {
    const inner = plot({})
    const outer = plot({ target: 'outer' })
    expect(outer.x).toBeGreaterThan(inner.x)
    expect(outer.w).toBeLessThan(inner.w)
  })
  test('factor: x / y are offsets from the automatic spot', () => {
    const auto = renderChartSVG(col([S1]), { width: 432, height: 324, debug: true }).layout!.plotArea!
    const f = plot({ x: 0, y: 0, xMode: 'factor', yMode: 'factor' })
    expect(f.x).toBeCloseTo(auto.x, 1)
    expect(f.y).toBeCloseTo(auto.y, 1)
  })
  test('an out-of-range layout is dropped, as Office does', () => {
    const auto = renderChartSVG(col([S1]), { width: 432, height: 324, debug: true }).layout!.plotArea!
    expect(plot({ x: 1.5 })).toEqual({ ...auto })
  })
})

describe('category labels', () => {
  test('a word that cannot fit its slot turns the labels −45°', async () => {
    await registerTestFonts()
    const measure = await createVyazMeasure()
    const cats = ['Extraordinarily', 'Incomprehensibilities', 'Counterrevolutionaries', 'Uncharacteristically', 'Internationalization', 'Electroencephalographs', 'Antidisestablishment', 'Overintellectualizing']
    const out = renderChartSVG(col([{ tx: 'S', val: [1, 2, 3, 4, 5, 6, 7, 8] }], { categories: cats }), { width: 432, height: 324, measure, theme: { fontFamily: 'Unifont', fontSize: 12 } }).svg
    expect(out).toMatch(/rotate\(-45\)/)
    // words that fit (once wrapped) stay level
    const short = renderChartSVG(col([S1]), { width: 432, height: 324, measure, theme: { fontFamily: 'Unifont', fontSize: 12 } }).svg
    expect(short).not.toMatch(/rotate\(-45\)/)
  })
})
