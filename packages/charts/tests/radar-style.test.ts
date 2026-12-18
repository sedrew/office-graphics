/**
 * radar-style.test.ts — series styling a radar reads from `spPr`, the radial
 * axis in the resolved model, and two model defaults (series line width, the
 * chart style's plot-area fill).
 */
import { describe, expect, test } from 'vitest'
import { renderChartSVG, resolveChart } from '../src/index.js'
import type { ChartSpec } from '../src/index.js'

const cats = ['a', 'b', 'c', 'd', 'e']
const radar = (style: 'standard' | 'marker' | 'filled', series: object, extra: object = {}): ChartSpec =>
  ({
    categories: cats,
    plotArea: { plots: [{ type: 'radar', radarStyle: style, series: [{ tx: 'A', val: [3, 4, 2, 5, 3], ...series }] }], ...extra },
  }) as unknown as ChartSpec
const marks = (svg: string) => svg.match(/<(polygon|path)[^>]*(7700AA|00AA00)[^>]*>/g) ?? []

describe('radar series styling', () => {
  test('filled: the fill keeps its alpha and there is no outline by default', () => {
    const { svg } = renderChartSVG(radar('filled', { spPr: { fill: { color: '#7700AA', alpha: 0.5 } } }), { width: 400, height: 300 })
    const [poly] = marks(svg)
    expect(poly).toContain('fill="#7700AA"')
    expect(poly).toContain('fill-opacity="0.5"')
    expect(poly).not.toContain('stroke=')
  })

  test('filled: its own line is drawn over its own fill colour', () => {
    const spec = radar('filled', { spPr: { fill: { color: '#7700AA' }, line: { color: '#00AA00', width: 4 } } })
    const [poly] = marks(renderChartSVG(spec, { width: 400, height: 300 }).svg)
    expect(poly).toContain('fill="#7700AA"')
    expect(poly).toContain('stroke="#00AA00"')
    expect(poly).toContain('stroke-width="4"')
    expect(resolveChart(spec).series[0].color).toBe('#7700AA')
  })

  test('standard: line width, dash and `none` come from spPr.line', () => {
    const own = marks(renderChartSVG(radar('standard', { spPr: { line: { color: '#00AA00', width: 3, dash: 'dash' } } }), { width: 400, height: 300 }).svg)
    expect(own[0]).toContain('stroke-width="3"')
    expect(own[0]).toContain('stroke-dasharray')
    const dflt = marks(renderChartSVG(radar('standard', { spPr: { line: { color: '#00AA00' } } }), { width: 400, height: 300 }).svg)
    expect(dflt[0]).toContain('stroke-width="2.25"')
    expect(marks(renderChartSVG(radar('standard', { spPr: { fill: { color: '#7700AA' }, line: 'none' } }), { width: 400, height: 300 }).svg)).toHaveLength(0)
  })

  test('marker: the series marker replaces the default dot', () => {
    const { svg } = renderChartSVG(radar('marker', { marker: { symbol: 'square', size: 9, fill: { color: '#00AA00' } } }), { width: 400, height: 300 })
    expect(svg).toMatch(/<rect[^>]*width="9"[^>]*fill="#00AA00"/)
  })
})

describe('radar radial axis', () => {
  test('the model carries the resolved axis', () => {
    const m = resolveChart(radar('standard', {}, { axes: [{ id: 1, kind: 'val', axPos: 'l', txPr: { fontSize: 14 }, majorUnit: 2.5 }] }))
    expect(m.radar!.domain).toEqual([0, 5])
    expect(m.radar!.step).toBe(2.5)
    expect(m.radar!.ticks).toEqual([0, 2.5, 5])
    expect(m.radar!.axis.tickLabel.fontSize).toBe(14)
    expect(m.radar!.axis.axisLine).not.toBeNull()
  })

  test('a small chart gets a coarser major unit, so labels do not collide', () => {
    expect(resolveChart(radar('standard', {})).radar!.step).toBe(0.5)
    const small = resolveChart(radar('standard', {}), undefined, { width: 290, height: 190 })
    expect(small.radar!.step).toBe(1)
  })

  test('labels sit over the series; a fixed unit too fine for the radius skips labels', () => {
    const { svg } = renderChartSVG(radar('filled', { spPr: { fill: { color: '#7700AA' } } }), { width: 290, height: 190 })
    expect(svg.lastIndexOf('>5</text>')).toBeGreaterThan(svg.indexOf('#7700AA'))
    expect(svg).toContain('>0</text>')
    const fine = renderChartSVG(radar('standard', {}, { axes: [{ id: 1, kind: 'val', axPos: 'l', majorUnit: 0.25 }] }), { width: 290, height: 190 }).svg
    expect(fine).not.toContain('>0.25</text>')
    expect(fine).toContain('>5</text>')
  })

  test('a deleted axis draws neither spokes nor labels', () => {
    const on = renderChartSVG(radar('standard', {}), { width: 400, height: 300 }).svg
    const off = renderChartSVG(radar('standard', {}, { axes: [{ id: 1, kind: 'val', axPos: 'l', delete: true }] }), { width: 400, height: 300 }).svg
    expect(on).toContain('>5</text>')
    expect(off).not.toContain('>5</text>')
    expect((off.match(/<line /g) ?? []).length).toBe((on.match(/<line /g) ?? []).length - cats.length)
  })
})

describe('model defaults', () => {
  test('a line series with a colour but no width stays 2.25 pt', () => {
    const spec = {
      categories: ['a', 'b', 'c'],
      plotArea: { plots: [{ type: 'line', series: [{ tx: 'A', val: [1, 2, 3], spPr: { line: { color: '#123456' } } }, { tx: 'B', val: [2, 3, 1] }] }] },
    } as unknown as ChartSpec
    expect(resolveChart(spec).series[0].line?.width).toBe(2.25)
    const widths = [...renderChartSVG(spec, { width: 400, height: 250 }).svg.matchAll(/<path[^>]*stroke="#(?:123456|ED7D31)" stroke-width="([\d.]+)"/g)].map((m) => m[1])
    expect(widths).toEqual(['2.25', '2.25'])
  })

  test('a bar outline with a colour but no width stays 0.75 pt', () => {
    const spec = { categories: ['a'], plotArea: { plots: [{ type: 'bar', series: [{ tx: 'A', val: [1], spPr: { line: { color: '#123456' } } }] }] } } as unknown as ChartSpec
    expect(resolveChart(spec).series[0].line?.width).toBe(0.75)
  })

  test("the chart style's plot-area fill is in the model; an explicit `none` wins", () => {
    const base = { categories: ['a'], style: 34, plotArea: { plots: [{ type: 'bar', series: [{ tx: 'A', val: [1] }] }] } }
    const m = resolveChart(base as unknown as ChartSpec)
    expect(m.theme.plotFill).toBeTruthy()
    expect(m.plotAreaFill?.fill).toEqual({ kind: 'solid', color: m.theme.plotFill })
    const none = resolveChart({ ...base, plotArea: { ...base.plotArea, spPr: { fill: 'none' } } } as unknown as ChartSpec)
    expect(none.plotAreaFill?.fill).toBeNull()
  })
})
