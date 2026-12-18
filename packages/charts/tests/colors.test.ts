/**
 * colors.test.ts — DrawingML colours in a ChartSpec: scheme / preset / system
 * colours with transforms anywhere a `color` goes, `c:clrMapOvr`, theme colours.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'
import { resolveChart } from '../src/resolve.js'

const spec = (extra: Partial<ChartSpec> = {}, series: object = {}): ChartSpec => ({
  categories: ['A', 'B'],
  plotArea: {
    plots: [{ type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: 'S', val: [3, 5], ...series }] } as never],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, majorGridlines: {} },
    ],
  },
  legend: false,
  title: { text: 'T' },
  ...extra,
})
const svg = (s: ChartSpec, theme?: object) => renderChartSVG(s, { width: 300, height: 200, theme }).svg

describe('chart colours', () => {
  test('a series fill: a theme accent with lumMod / lumOff', () => {
    expect(svg(spec({}, { spPr: { fill: { color: { scheme: 'accent1', mods: [['lumMod', 0.6], ['lumOff', 0.4]] } } } }))).toContain('fill="#8FAADC"')
  })
  test('accents follow the chart theme palette; the other theme colours its scheme', () => {
    expect(svg(spec({}, { spPr: { fill: { color: 'accent2' } } }), { palette: ['#111111', '#222222'] })).toContain('fill="#222222"')
    expect(svg(spec({}, { spPr: { fill: { color: 'tx2' } } }), { scheme: { dk2: '#0F0F0F' } })).toContain('fill="#0F0F0F"')
  })
  test('c:clrMapOvr: tx1 → lt1 turns "tx1" text white', () => {
    const out = svg(spec({ clrMapOvr: { tx1: 'lt1', bg1: 'dk1' }, title: { text: 'T', txPr: { color: 'tx1' } } }))
    expect(out).toMatch(/fill="#FFFFFF"[^>]*>T</)
  })
  test('an alpha transform on a fill becomes its opacity; preset colours work in lines', () => {
    const out = svg(spec({}, { spPr: { fill: { color: { srgb: '#FF0000', mods: [['alpha', 0.5]] } }, line: { color: 'dkBlue' } } }))
    expect(out).toMatch(/fill="#FF0000" fill-opacity="0.5"/)
    expect(out).toContain('stroke="#00008B"')
  })
  test('gradient stops resolve too', () => {
    const out = svg(spec({}, { spPr: { fill: { color: 'accent1', gradient: { angle: 90, stops: [{ offset: 0, color: 'accent1' }, { offset: 1, color: { scheme: 'accent1', mods: [['shade', 0.5]] } }] } } } }))
    expect(out).toContain('stop-color="#4472C4"')
    expect(out).not.toContain('accent1')
  })
  test('legend txPr: its colour and size reach the entries', () => {
    const out = svg(spec({ legend: { position: 'b', txPr: { color: 'accent2', fontSize: 14 } } }))
    expect(out).toMatch(/font-size:14px[^>]*fill="#ED7D31">S</)
  })
  test('c:clrMapOvr recolours the default chart colours (bg1 fill, tx1-based text / axes / grid)', () => {
    const m = resolveChart(spec({ clrMapOvr: { bg1: 'dk1', tx1: 'lt1' } }), { width: 300, height: 200 })
    expect(m.theme.chartFill).toBe('#000000')
    expect(m.theme.fontColor).toBe('#FFFFFF') // tx1 → lt1: lumMod 65 % + lumOff 35 % of white stays white
    expect(resolveChart(spec(), { width: 300, height: 200 }).theme.gridColor).toBe('#D9D9D9')
  })
  test('a line colour with alpha keeps its opacity (gridlines, outlines)', () => {
    const s = spec()
    ;(s.plotArea.axes[1] as { majorGridlines?: object }).majorGridlines = { color: { scheme: 'tx1', mods: [['alpha', 0.2]] } }
    expect(svg(s)).toMatch(/stroke="#000000"[^>]*stroke-opacity="0.2"/)
  })
})
