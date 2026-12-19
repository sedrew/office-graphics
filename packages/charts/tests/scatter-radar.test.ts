/**
 * scatter-radar.test.ts — M7: scatter, bubble, radar.
 */
import { describe, test, expect } from 'vitest'
import { radarGeometry, radarAngles } from '@office-graphics/core/geometry/radar.js'
import { flatExtent } from '@office-graphics/core/geometry/domain.js'
import { renderChartSVG, resolveChart, type ChartSpec } from '../src/index.js'

describe('geometry', () => {
  test('flatExtent', () => {
    expect(flatExtent([3, null, 1, 8, undefined])).toEqual([1, 8])
    expect(flatExtent([])).toEqual([0, 1])
  })

  test('radarAngles: evenly spaced from the top, clockwise', () => {
    const a = radarAngles(4)
    expect(a[0]).toBeCloseTo(0)
    expect(a[1]).toBeCloseTo(Math.PI / 2)
    expect(a[2]).toBeCloseTo(Math.PI)
  })

  test('radarGeometry: value maps to radius, point on the spoke', () => {
    const g = radarGeometry({ cx: 100, cy: 100, radius: 50, domain: [0, 10], count: 4 })
    expect(g.radiusFor(0)).toBe(0)
    expect(g.radiusFor(10)).toBe(50)
    const p = g.point(0, 10) // top spoke, full radius → straight up
    expect(p.x).toBeCloseTo(100)
    expect(p.y).toBeCloseTo(50)
  })
})

// ── scatter ────────────────────────────────────────────────

const scatterSpec = (over: Partial<ChartSpec['plotArea']['plots'][number]> = {}): ChartSpec => ({
  title: { text: 'Height vs weight' },
  plotArea: {
    plots: [
      {
        type: 'scatter',
        scatterStyle: 'marker',
        series: [
          { tx: 'A', x: [1, 2, 3, 4], y: [2, 5, 3, 8] },
          { tx: 'B', x: [1.5, 2.5, 3.5], y: [6, 4, 9] },
        ],
        ...(over as any),
      },
    ],
    axes: [
      { id: 0, kind: 'val', axPos: 'b' },
      { id: 1, kind: 'val', axPos: 'l' },
    ],
  },
  legend: { position: 'b' },
})

describe('scatter render', () => {
  test('two numeric axes: x tick labels along the bottom, y up the left', () => {
    const model = resolveChart(scatterSpec())
    expect(model.axes.xy).not.toBeNull()
    expect(model.axes.value).toBeNull()
    const { svg } = renderChartSVG(scatterSpec(), { width: 480, height: 340 })
    // both axes → both grid colors present, markers drawn
    expect(svg).toContain('stroke="#D9D9D9"')
    const markers = (svg.match(/<circle |<polygon |<rect x="[-\d.]+" y="[-\d.]+" width="[-\d.]+" height="[-\d.]+" fill="#(4472C4|ED7D31)"/g) ?? []).length
    expect(markers).toBeGreaterThanOrEqual(7)
  })

  test('scatterStyle line connects points; marker only does not', () => {
    const line = renderChartSVG(scatterSpec({ scatterStyle: 'lineMarker' } as any), { width: 480, height: 340 }).svg
    const marker = renderChartSVG(scatterSpec({ scatterStyle: 'marker' } as any), { width: 480, height: 340 }).svg
    expect((line.match(/<path d="M[\d.]+ [\d.]+ L/g) ?? []).length).toBeGreaterThanOrEqual(2)
    expect((marker.match(/<path d="M[\d.]+ [\d.]+ L/g) ?? []).length).toBe(0)
  })

  test('bubble: size present → opaque circles (as PowerPoint), radius varies', () => {
    const spec = scatterSpec()
    ;(spec.plotArea.plots[0] as any).series[0].size = [10, 40, 20, 80]
    const model = resolveChart(spec)
    expect(model.scatter?.bubble).toBe(true)
    const { svg } = renderChartSVG(spec, { width: 480, height: 340 })
    expect(svg).not.toContain('fill-opacity')
    const radii = [...svg.matchAll(/<circle cx="[-\d.]+" cy="[-\d.]+" r="([\d.]+)"/g)].map((m) => +m[1])
    expect(new Set(radii).size).toBeGreaterThan(1)
  })
})

// ── radar ──────────────────────────────────────────────────

const radarSpec = (style: 'standard' | 'marker' | 'filled'): ChartSpec => ({
  title: { text: 'Skills' },
  categories: ['Speed', 'Power', 'Range', 'Control', 'Cost'],
  plotArea: {
    plots: [
      {
        type: 'radar',
        radarStyle: style,
        series: [
          { tx: 'Now', val: [7, 5, 8, 6, 4] },
          { tx: 'Target', val: [9, 8, 6, 9, 7] },
        ],
      },
    ],
    axes: [{ id: 1, kind: 'val', axPos: 'l' }],
  },
  legend: { position: 'b' },
})

describe('radar render', () => {
  test('rings + spokes + category labels + one closed polygon per series', () => {
    const { svg } = renderChartSVG(radarSpec('standard'), { width: 420, height: 380 })
    expect(svg).toContain('>Speed<')
    expect(svg).toContain('>Cost<')
    // series polygons: closed path per series (2), colored
    const seriesPaths = (svg.match(/<path d="M[\d.]+ [\d.]+ L[^"]*L[^"]*" fill="none" stroke="#(4472C4|ED7D31)"/g) ?? []).length
    expect(seriesPaths).toBe(2)
  })

  test('filled style → opaque polygons (as PowerPoint)', () => {
    const { svg } = renderChartSVG(radarSpec('filled'), { width: 420, height: 380 })
    expect(svg).toContain('<polygon')
    expect(svg).not.toContain('fill-opacity')
  })

  test('marker style → point markers on the vertices', () => {
    const { svg } = renderChartSVG(radarSpec('marker'), { width: 420, height: 380 })
    expect((svg.match(/<circle /g) ?? []).length).toBeGreaterThanOrEqual(10) // 5 cats × 2 series
  })

  test('radial domain includes zero and the data max', () => {
    const model = resolveChart(radarSpec('standard'))
    expect(model.radar!.domain[0]).toBe(0)
    expect(model.radar!.domain[1]).toBeGreaterThanOrEqual(9)
  })
})
