/**
 * source-format.test.ts — `numFmt/@sourceLinked` and `Series.formatCode`
 * (`c:numCache/c:formatCode`, GAPS 4.1).
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec, type NumFmt } from '../src/index.js'
import { linkSourceFormats } from '../src/source-format.js'

const chart = (o: { axisFmt?: NumFmt; dlFmt?: NumFmt; code?: string; grouping?: 'clustered' | 'percentStacked' } = {}): ChartSpec => ({
  categories: ['a', 'b'],
  plotArea: {
    plots: [
      {
        type: 'bar',
        barDir: 'col',
        grouping: o.grouping ?? 'clustered',
        axIds: [0, 1],
        series: [
          {
            tx: 'S',
            val: [1200, 3400],
            ...(o.code ? { formatCode: o.code } : {}),
            ...(o.dlFmt !== undefined ? { dLbls: { showVal: true, numFmt: o.dlFmt } } : {}),
          },
        ],
      },
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, ...(o.axisFmt ? { numFmt: o.axisFmt } : {}) },
    ],
  },
})
const layer = (svg: string, name: string) =>
  svg
    .split('<g data-layer="')
    .filter((p) => p.startsWith(`${name}"`))
    .join('')
const texts = (svg: string, name: string) => [...layer(svg, name).matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1])
const axis = (s: ChartSpec) => texts(renderChartSVG(s, { width: 400, height: 300, debug: true }).svg, 'value-axis')

describe('value axis', () => {
  test('no numFmt: the source format', () => {
    expect(axis(chart({ code: '"$"#,##0' }))).toContain('$4,000')
  })
  test('a linked numFmt: the source format, not its cached code', () => {
    expect(axis(chart({ code: '#,##0.0', axisFmt: { formatCode: '0', sourceLinked: true } }))).toContain('4,000.0')
  })
  test('an unlinked numFmt wins', () => {
    expect(axis(chart({ code: '"$"#,##0', axisFmt: { formatCode: '0' } }))).toContain('4000')
  })
  test('General sources change nothing', () => {
    expect(axis(chart({ code: 'General' }))).toContain('4000')
  })
  test('100 % stacked keeps its % axis', () => {
    expect(axis(chart({ code: '"$"#,##0', grouping: 'percentStacked' }))).toContain('100%')
  })
})

describe('data labels', () => {
  test('a linked numFmt takes the series format', () => {
    const s = linkSourceFormats(chart({ code: '0.00', dlFmt: { formatCode: '0', sourceLinked: true } }))
    const ser = s.plotArea.plots[0].series[0] as { dLbls: { numFmt: NumFmt } }
    expect(ser.dLbls.numFmt).toEqual({ formatCode: '0.00' })
    const svg = renderChartSVG(s, { width: 400, height: 300, debug: true }).svg
    expect(svg).toContain('3400.00')
  })
  test('an unlinked one stays', () => {
    const s = linkSourceFormats(chart({ code: '0.00', dlFmt: { formatCode: '0' } }))
    expect((s.plotArea.plots[0].series[0] as { dLbls: { numFmt: NumFmt } }).dLbls.numFmt).toEqual({ formatCode: '0' })
  })
})
