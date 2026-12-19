/**
 * line.test.ts — M5: line + area geometry and render output.
 */
import { describe, test, expect } from 'vitest'
import { linePath, smoothPath, areaPath } from '@office-graphics/core/geometry/spline.js'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

describe('spline', () => {
  test('linePath: M then L per point', () => {
    expect(linePath([{ x: 0, y: 0 }, { x: 10, y: 5 }, { x: 20, y: 0 }])).toEqual([
      ['M', 0, 0],
      ['L', 10, 5],
      ['L', 20, 0],
    ])
  })

  test('smoothPath: one C per segment, falls back under 3 pts', () => {
    const pts = [
      { x: 0, y: 0 },
      { x: 10, y: 10 },
      { x: 20, y: 0 },
      { x: 30, y: 10 },
    ]
    const cmds = smoothPath(pts)
    expect(cmds[0][0]).toBe('M')
    expect(cmds.filter((c) => c[0] === 'C')).toHaveLength(3)
    expect(smoothPath(pts.slice(0, 2))).toEqual([
      ['M', 0, 0],
      ['L', 10, 10],
    ])
  })

  test('areaPath: closes back along the lower edge', () => {
    const cmds = areaPath(
      [{ x: 0, y: 0 }, { x: 10, y: 0 }],
      [{ x: 0, y: 20 }, { x: 10, y: 20 }],
      false,
    )
    expect(cmds[cmds.length - 1]).toEqual(['Z'])
    expect(cmds).toContainEqual(['L', 10, 20])
    expect(cmds).toContainEqual(['L', 0, 20])
  })
})

const lineSpec = (over: Partial<ChartSpec['plotArea']['plots'][number]> = {}): ChartSpec => ({
  categories: ['Jan', 'Feb', 'Mar', 'Apr', 'May'],
  plotArea: {
    plots: [
      {
        type: 'line',
        grouping: 'standard',
        series: [
          { tx: 'Visits', val: [120, 150, 130, 170, 160] },
          { tx: 'Signups', val: [30, 45, 40, 55, 60] },
        ],
        ...(over as any),
      },
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b' },
      { id: 1, kind: 'val', axPos: 'l' },
    ],
  },
})

describe('line marks render', () => {
  test('one polyline path per series, colored, clipped', () => {
    const { svg } = renderChartSVG(lineSpec(), { width: 500, height: 320 })
    const paths = (svg.match(/<path d="M[\d.]+ [\d.]+ L/g) ?? []).length
    expect(paths).toBe(2)
    expect(svg).toContain('stroke="#4472C4"')
    expect(svg).toContain('stroke="#ED7D31"')
    expect(svg).toContain('clip-path="url(#')
  })

  test('marker:true draws a marker per point (5 categories × 2 series)', () => {
    const { svg } = renderChartSVG(lineSpec({ marker: true } as any), { width: 500, height: 320 })
    // Office's automatic markers: series 1 diamonds, series 2 squares
    const diamonds = (svg.match(/<polygon /g) ?? []).length
    expect(diamonds).toBeGreaterThanOrEqual(5)
  })

  test('smooth:true switches polyline → cubic bézier', () => {
    const { svg } = renderChartSVG(lineSpec({ smooth: true } as any), { width: 500, height: 320 })
    expect(svg).toMatch(/<path d="M[\d.]+ [\d.]+ C/)
  })

  test('dispBlanksAs gap breaks the line; span connects it', () => {
    const withNull = (blanks: 'gap' | 'span'): ChartSpec => ({
      ...lineSpec(),
      dispBlanksAs: blanks,
      plotArea: {
        ...lineSpec().plotArea,
        plots: [
          {
            type: 'line',
            grouping: 'standard',
            series: [{ tx: 'X', val: [10, 20, null, 40, 50] }],
          },
        ],
      },
    })
    const gap = renderChartSVG(withNull('gap'), { width: 500, height: 320 }).svg
    const span = renderChartSVG(withNull('span'), { width: 500, height: 320 }).svg
    // gap → two separate M...L subpaths; span → a single path
    const gapPaths = (gap.match(/<path d="M[\d.]/g) ?? []).length
    const spanPaths = (span.match(/<path d="M[\d.]/g) ?? []).length
    expect(gapPaths).toBe(2)
    expect(spanPaths).toBe(1)
  })
})

describe('area marks render', () => {
  test('standard area: translucent fill per series + top line', () => {
    const { svg } = renderChartSVG(
      {
        ...lineSpec(),
        plotArea: {
          ...lineSpec().plotArea,
          plots: [
            {
              type: 'area',
              grouping: 'standard',
              series: [
                { tx: 'A', val: [10, 20, 15, 25, 18] },
                { tx: 'B', val: [5, 8, 12, 9, 14] },
              ],
            },
          ],
        },
      },
      { width: 500, height: 320 },
    )
    expect(svg).toContain('fill-opacity="0.75"')
    // closed path (Z) present
    expect(svg).toMatch(/<path d="M[^"]*Z" fill="#4472C4"/)
  })

  test('stacked area: opaque bands, second series rides on the first', () => {
    const { svg } = renderChartSVG(
      {
        categories: ['a', 'b', 'c'],
        plotArea: {
          plots: [
            {
              type: 'area',
              grouping: 'stacked',
              series: [
                { tx: 'A', val: [10, 10, 10] },
                { tx: 'B', val: [5, 5, 5] },
              ],
            },
          ],
          axes: [
            { id: 0, kind: 'cat', axPos: 'b' },
            { id: 1, kind: 'val', axPos: 'l' },
          ],
        },
      },
      { width: 400, height: 260 },
    )
    // value axis covers the stacked total (15), not just the largest series (10):
    // PowerPoint's scale for 15 is 0..16 in steps of 2
    expect(svg).toContain('>16<')
    expect(svg).not.toContain('>10.5<')
    expect(svg).not.toContain('fill-opacity="0.75"')
  })
})
