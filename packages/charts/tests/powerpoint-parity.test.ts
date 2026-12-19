/**
 * powerpoint-parity.test.ts — behaviours measured against PowerPoint exports
 * (pptx → PDF), one `describe` per divergence that was fixed.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, fontLineHeight, registerFontMetrics, labelUnit, titleLine, type ChartSpec } from '../src/index.js'
import { resolveChart } from '../src/resolve.js'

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

describe('bubbles (PowerPoint: the series paint, no default outline, max diameter 3/13 × (outer plot’s shorter side + 12))', () => {
  const bubble = (spPr?: Record<string, unknown>, extra: Record<string, unknown> = {}): ChartSpec =>
    ({
      plotArea: {
        plots: [
          {
            type: 'scatter',
            axIds: [0, 1],
            ...extra,
            series: [{ tx: 'S', x: [1, 2, 3], y: [1, 2, 3], size: [10, 40, 90], ...(spPr ? { spPr } : {}) }],
          },
        ],
        axes: [
          { id: 0, kind: 'val', axPos: 'b', crossAx: 1 },
          { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
        ],
      },
    }) as ChartSpec
  const circles = (svg: string) => [...layer(svg, 'marks').matchAll(/<circle ([^>]*?)\/?>/g)].map((m) => m[1])

  test('default: filled with the series colour, opaque, no outline', () => {
    const c = circles(run(bubble()).svg)
    expect(c).toHaveLength(3)
    for (const a of c) {
      expect(attr(a, 'fill')).toBe('#4472C4')
      expect(attr(a, 'fill-opacity')).toBeUndefined()
      expect(attr(a, 'stroke')).toBeUndefined()
    }
  })

  test('fill alpha and the series outline are kept', () => {
    const c = circles(run(bubble({ fill: { color: '#FF0000', alpha: 0.5 }, line: { color: '#000000' } })).svg)
    for (const a of c) {
      expect(attr(a, 'fill')).toBe('#FF0000')
      expect(Number(attr(a, 'fill-opacity'))).toBeCloseTo(0.5, 3)
      expect(attr(a, 'stroke')).toBe('#000000')
      // an outline with no width is DrawingML's 0.75 pt, not a series line's 2.25 pt
      expect(attr(a, 'stroke-width')).toBe('0.75')
    }
  })

  test('the largest bubble: PowerPoint diameters (object model, sizes 10/40/90, no title / legend)', () => {
    // chart w × h → Point.Width of the three bubbles, measured in PowerPoint
    const measured: [number, number, number[]][] = [
      [600, 250, [18.46, 36.92, 55.38]],
      [250, 380, [18.46, 36.92, 55.38]],
      [350, 350, [26.15, 52.31, 78.46]],
      [180, 380, [13.08, 26.15, 39.23]],
    ]
    for (const [w, h, ds] of measured) {
      const rs = circles(run(bubble(), w, h).svg).map((a) => 2 * Number(attr(a, 'r')))
      rs.forEach((d, k) => expect(d, `${w}×${h} #${k}`).toBeCloseTo(ds[k], 1))
    }
    // area-proportional, and bubbleScale scales the diameter
    const rs = circles(run(bubble(), 600, 300).svg).map((a) => Number(attr(a, 'r')))
    expect(rs[1] / rs[2]).toBeCloseTo(Math.sqrt(40 / 90), 4)
    const half = circles(run(bubble(undefined, { bubbleScale: 50 }), 600, 300).svg).map((a) => Number(attr(a, 'r')))
    expect(half[2]).toBeCloseTo(rs[2] / 2, 2)
  })
})

describe('automatic markers follow c:idx across the chart (PowerPoint)', () => {
  const marks = (svg: string) => layer(svg, 'marks')
  /** The marker glyphs of each clip group (one per line series), as element names + fill. */
  const glyphs = (svg: string) =>
    marks(svg)
      .split('<g clip-path=')
      .slice(1)
      .map((g) => [...g.matchAll(/<(rect|polygon|circle|path) ([^>]*?)\/?>/g)].filter((m) => !/fill="none"/.test(m[2])).map((m) => `${m[1]}:${attr(m[2], 'fill')}`))

  test('combo: after one bar series the line series are idx 1 (square) and idx 2 (triangle), in their accents', () => {
    const spec = {
      categories: ['a', 'b'],
      plotArea: {
        plots: [
          { type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: 'B', val: [1, 2] }] },
          { type: 'line', grouping: 'standard', marker: true, axIds: [0, 1], series: [{ tx: 'L1', val: [1, 3] }, { tx: 'L2', val: [2, 1] }] },
        ],
        axes: [
          { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
          { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
        ],
      },
    } as ChartSpec
    const g = glyphs(run(spec).svg)
    // [bars], [L1 markers], [L2 markers]
    expect(g[1]).toEqual(['rect:#ED7D31', 'rect:#ED7D31'])
    expect(g[2]).toEqual(['polygon:#A5A5A5', 'polygon:#A5A5A5'])
  })

  test('an explicit c:idx picks the symbol and colour, not the position', () => {
    const spec = cartesian({ type: 'line', grouping: 'standard', marker: true, series: [{ idx: 1, tx: 'L', val: [1, 2, 3] }] })
    const g = glyphs(run(spec).svg)
    expect(g[0]).toEqual(['rect:#ED7D31', 'rect:#ED7D31', 'rect:#ED7D31'])
  })

  test('a series line colour does not recolour the automatic marker (accent of c:idx)', () => {
    const spec = cartesian({ type: 'line', grouping: 'standard', marker: true, series: [{ tx: 'L', val: [1, 2, 3], spPr: { line: { color: '#00B050' } } }] })
    const m = marks(run(spec).svg)
    expect(m).toContain('stroke="#00B050"')
    const g = glyphs(run(spec).svg)
    expect(g[0]).toEqual(['polygon:#4472C4', 'polygon:#4472C4', 'polygon:#4472C4'])
  })

  test('legend key: the same idx-keyed symbol', () => {
    const spec = { ...cartesian({ type: 'line', grouping: 'standard', marker: true, series: [{ idx: 1, tx: 'L', val: [1, 2, 3] }] }), legend: { position: 'r' } } as ChartSpec
    const leg = layer(run(spec).svg, 'legend')
    expect(leg).toMatch(/<rect [^>]*fill="#ED7D31"/)
  })
})

describe('label / title / legend bands follow the font metrics (PowerPoint object model, 5 fonts)', () => {
  // a 480 × 300 clustered column chart, title at 1.5 × the text size, legend at
  // the bottom — PowerPoint's PlotArea.Inside*, Legend.Top / Height,
  // ChartTitle.Height (chart-local + the 4 pt chart-area inset). mockMeasure
  // gives no real widths, but these are all heights.
  const measured: [string, number, { plotT: number; plotB: number; legT: number; legH: number; titH: number }][] = [
    ['Unifont', 12, { plotT: 43.4, plotB: 250.62, legT: 276.12, legH: 17.88, titH: 26.4 }],
    ['Calibri', 12, { plotT: 43.3, plotB: 244.73, legT: 273.5, legH: 20.5, titH: 24.98 }],
    ['Aptos', 18, { plotT: 57.94, plotB: 226.51, legT: 266.25, legH: 27.75, titH: 35.96 }],
    ['Arial', 18, { plotT: 55.09, plotB: 230.64, legT: 268.1, legH: 25.9, titH: 34.04 }],
    ['Times New Roman', 12, { plotT: 40.58, plotB: 247.92, legT: 274.84, legH: 19.16, titH: 22.94 }],
  ]
  test.each(measured)('%s %d pt', (font, size, ppt) => {
    const spec = {
      title: { text: 'Title text', txPr: { fontFamily: font, fontSize: size * 1.5 } },
      categories: ['Alpha', 'Beta', 'Gamma'],
      legend: { position: 'b' },
      plotArea: {
        plots: [{ type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: 'North', val: [42, 31, 27] }, { tx: 'South', val: [18, 25, 36] }] }],
        axes: [
          { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
          { id: 1, kind: 'val', axPos: 'l', crossAx: 0, majorGridlines: {} },
        ],
      },
    } as unknown as ChartSpec
    const l = renderChartSVG(spec, { width: 480, height: 300, theme: { fontFamily: font, fontSize: size }, debug: true }).layout!
    const near = (what: string, a: number, b: number) => expect(Math.abs(a - b), `${what}: ours ${a.toFixed(2)} vs ${b}`).toBeLessThanOrEqual(0.1)
    near('plot top', l.plotArea!.y, ppt.plotT)
    near('plot bottom', l.plotArea!.y + l.plotArea!.h, ppt.plotB)
    near('legend top', l.legend!.y, ppt.legT)
    near('legend height', l.legend!.h, ppt.legH)
    near('title height', l.title!.h, ppt.titH)
  })

  test('metrics: legend line a + d, label unit 5/6·a + d/2, title line a + d + gap (Unifont 1.3)', () => {
    expect(fontLineHeight('Unifont')).toBe(1)
    expect(fontLineHeight('Calibri')).toBeCloseTo(1.2207, 4)
    expect(fontLineHeight('"Arial", sans-serif')).toBeCloseTo(1.1172, 4)
    expect(labelUnit('Unifont')).toBeCloseTo(19 / 24, 6)
    expect(titleLine('Unifont')).toBe(1.3)
    expect(titleLine('Arial')).toBeCloseTo(1.1499, 4)
    // unknown → Unifont's numbers
    expect(fontLineHeight('No Such Font')).toBe(1)
    registerFontMetrics('Synthetic Sans', { ascent: 1, descent: 0.3, lineGap: 0 })
    expect(fontLineHeight('synthetic sans')).toBeCloseTo(1.3, 6)
  })

  test('value-axis labels: u·fs from the axis, tick marks or not', () => {
    const at = (majorTickMark: 'out' | 'none', fontFamily: string) => {
      const spec = cartesian({ type: 'bar', barDir: 'col', grouping: 'clustered', series: [{ tx: 'S', val: [1, 2, 3] }] })
      ;(spec.plotArea.axes![1] as { majorTickMark?: string }).majorTickMark = majorTickMark
      const r = renderChartSVG(spec, { width: 400, height: 300, theme: { fontFamily, fontSize: 12 }, debug: true })
      const xs = [...layer(r.svg, 'value-axis').matchAll(/<g transform="translate\(([\d.]+) /g)].map((m) => Number(m[1]))
      return { plotX: r.layout!.plotArea!.x, firstLabelX: xs[0] }
    }
    const out = at('out', 'Unifont')
    const none = at('none', 'Unifont')
    expect(none.firstLabelX).toBeCloseTo(out.firstLabelX, 6)
    // mockMeasure: "0" at 12 pt = 6 wide → its right edge 9.5 pt (19/24 × 12) left of the plot
    expect(out.plotX - (out.firstLabelX + 6)).toBeCloseTo(9.5, 3)
  })
})

describe('legend keys (PowerPoint: sharp squares in the series paint; lines with their marker; bubbles round)', () => {
  const legendOf = (s: ChartSpec) => layer(run({ ...s, legend: { position: 'r' } } as ChartSpec).svg, 'legend')
  const swatches = (leg: string) => [...leg.matchAll(/<(rect|circle|line|polygon|path) ([^>]*?)\/?>/g)].map((m) => ({ tag: m[1], a: m[2] }))

  test('bar: a square with no rounded corners, in the series fill', () => {
    const k = swatches(legendOf(cartesian({ type: 'bar', barDir: 'col', grouping: 'clustered', series: [{ tx: 'S', val: [1, 2, 3] }] })))
    const rect = k.find((x) => x.tag === 'rect')!
    expect(rect).toBeDefined()
    expect(attr(rect.a, 'rx')).toBeUndefined()
    expect(attr(rect.a, 'width')).toBe(attr(rect.a, 'height'))
    expect(attr(rect.a, 'fill')).toBe('#4472C4')
  })

  test('a gradient series keys its gradient, an outlined one its outline', () => {
    const k = swatches(
      legendOf(
        cartesian({
          type: 'bar',
          barDir: 'col',
          grouping: 'clustered',
          series: [
            {
              tx: 'S',
              val: [1, 2, 3],
              spPr: {
                fill: { color: '#FF0000', gradient: { angle: 90, stops: [{ offset: 0, color: '#FF0000' }, { offset: 1, color: '#0000FF' }] } },
                line: { color: '#000000', width: 1 },
              },
            },
          ],
        }),
      ),
    )
    const rect = k.find((x) => x.tag === 'rect')!
    expect(attr(rect.a, 'fill')).toMatch(/^url\(#/)
    expect(attr(rect.a, 'stroke')).toBe('#000000')
  })

  test('pie: one square per slice, in the slice colour', () => {
    const spec = {
      categories: ['a', 'b', 'c'],
      plotArea: { plots: [{ type: 'pie', varyColors: true, series: [{ tx: 'S', val: [1, 2, 3] }] }] },
    } as ChartSpec
    const rects = swatches(legendOf(spec)).filter((x) => x.tag === 'rect')
    expect(rects.map((r) => attr(r.a, 'fill'))).toEqual(['#4472C4', '#ED7D31', '#A5A5A5'])
    for (const r of rects) expect(attr(r.a, 'rx')).toBeUndefined()
  })

  test('combo: a line series with markers keys its line AND its marker; the bar series a square', () => {
    const spec = {
      categories: ['a', 'b'],
      plotArea: {
        plots: [
          { type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: 'B', val: [1, 2] }] },
          { type: 'line', grouping: 'standard', marker: true, axIds: [0, 1], series: [{ tx: 'L', val: [1, 3] }] },
        ],
        axes: [
          { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
          { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
        ],
      },
    } as ChartSpec
    const k = swatches(legendOf(spec))
    expect(k.filter((x) => x.tag === 'rect').map((x) => attr(x.a, 'fill'))).toEqual(['#4472C4', '#ED7D31'])
    expect(k.some((x) => x.tag === 'line' && attr(x.a, 'stroke') === '#ED7D31')).toBe(true)
  })

  test('bubble: a circle in the series paint', () => {
    const spec = {
      plotArea: {
        plots: [{ type: 'scatter', axIds: [0, 1], series: [{ tx: 'S', x: [1, 2], y: [1, 2], size: [1, 2], spPr: { fill: { color: '#FF0000', alpha: 0.5 } } }] }],
        axes: [
          { id: 0, kind: 'val', axPos: 'b', crossAx: 1 },
          { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
        ],
      },
    } as ChartSpec
    const c = swatches(legendOf(spec)).filter((x) => x.tag === 'circle')
    expect(c).toHaveLength(1)
    expect(attr(c[0].a, 'fill')).toBe('#FF0000')
    expect(Number(attr(c[0].a, 'fill-opacity'))).toBeCloseTo(0.5, 3)
  })
})

describe('inEnd / ctr / inBase bar labels (PowerPoint: the box 3 pt inside; too long → from the base, out past the end)', () => {
  const bars = (barDir: 'bar' | 'col', vals: number[]) =>
    ({
      categories: vals.map((_, i) => `c${i}`),
      plotArea: {
        plots: [
          {
            type: 'bar',
            barDir,
            grouping: 'clustered',
            gapWidth: 40,
            axIds: [0, 1],
            dLbls: { showVal: true, position: 'inEnd', numFmt: { formatCode: '0%' } },
            series: [{ tx: 'S', val: vals }],
          },
        ],
        axes: [
          { id: 0, kind: 'cat', axPos: barDir === 'bar' ? 'l' : 'b', crossAx: 1 },
          { id: 1, kind: 'val', axPos: barDir === 'bar' ? 'b' : 'l', crossAx: 0, delete: true },
        ],
      },
    }) as ChartSpec
  // PowerPoint 16.x: the label's box (text + 3 pt across / 1.5 pt along) sits
  // 3 pt inside the end / base → the text 6 pt in along a bar, 4.5 pt along a column
  const GAP = 6
  const VGAP = 4.5
  /** The layout dump rounds rects to whole points. */
  const near = (a: number, b: number) => expect(Math.abs(a - b)).toBeLessThanOrEqual(1)

  test('horizontal: a 2 % bar shorter than "2%" keeps the label from its base outward; long bars hug the end', () => {
    const r = run(bars('bar', [0.82, 0.74, 0.61, 0.47, 0.02]), 288, 150)
    const bar = (c: number) => r.layout!.bars!.find((b) => b.category === c)!.rect
    const lbl = (c: number) => r.layout!.labels!.find((l) => l.category === c)!.rect
    const [bx, , bw] = bar(4)
    const [lx, , lw] = lbl(4)
    expect(lw + 2 * GAP).toBeGreaterThan(bw) // the case: the label is longer than the bar
    near(lx, bx + GAP) // starts inside the base …
    expect(lx + lw).toBeGreaterThan(bx + bw) // … and runs out past the end
    // a long bar: right-aligned inside its end
    const [b0x, , b0w] = bar(0)
    const [l0x, , l0w] = lbl(0)
    near(l0x + l0w, b0x + b0w - GAP)
  })

  test('columns: a short column keeps its label from the base upward', () => {
    const r = run(bars('col', [0.82, 0.01]), 288, 150)
    const [, by, , bh] = r.layout!.bars!.find((b) => b.category === 1)!.rect
    const [, ly, , lh] = r.layout!.labels!.find((l) => l.category === 1)!.rect
    expect(lh + 2 * VGAP).toBeGreaterThan(bh)
    near(ly + lh, by + bh - VGAP) // its bottom just inside the base
    expect(ly).toBeLessThan(by) // its top past the column's end
    // a tall column: the text 4.5 pt below its end
    const [, b0y] = r.layout!.bars!.find((b) => b.category === 0)!.rect
    const [, l0y] = r.layout!.labels!.find((l) => l.category === 0)!.rect
    near(l0y, b0y + VGAP)
  })

  test('clustered ctr / inBase: a ctr label that does not fit starts at the base too (PowerPoint)', () => {
    const at = (position: string, vals: number[]) => {
      const spec = bars('col', vals)
      ;(spec.plotArea.plots[0] as { dLbls: { position: string } }).dLbls.position = position
      const r = run(spec, 288, 150)
      return (c: number) => ({ bar: r.layout!.bars!.find((b) => b.category === c)!.rect, lbl: r.layout!.labels!.find((l) => l.category === c)!.rect })
    }
    const ctr = at('ctr', [0.82, 0.01])
    const { bar, lbl } = ctr(1)
    near(lbl[1] + lbl[3], bar[1] + bar[3] - VGAP)
    // the tall column keeps it centred
    const tall = ctr(0)
    near(tall.lbl[1] + tall.lbl[3] / 2, tall.bar[1] + tall.bar[3] / 2)
    const base = at('inBase', [0.82, 0.01])(0)
    near(base.lbl[1] + base.lbl[3], base.bar[1] + base.bar[3] - VGAP)
  })
})

describe('exploded pie (PowerPoint: a point explosion keeps the size and stops at the chart edge; a series one shrinks the pie)', () => {
  const pie = (explosion?: number, layout?: Record<string, number>): ChartSpec =>
    ({
      title: { text: 'Share' },
      legend: { position: 'r' },
      categories: ['a', 'b', 'c'],
      plotArea: {
        ...(layout ? { layout } : {}),
        plots: [{ type: 'pie', varyColors: true, series: [{ tx: 'S', val: [12, 58, 30], ...(explosion ? { dPt: [{ idx: 2, explosion }] } : {}) }] }],
      },
    }) as ChartSpec
  /** Arc radius + the slices' start points, from the marks layer. */
  const radius = (svg: string) => Number(/ A([\d.]+) /.exec(layer(svg, 'marks'))![1])
  const W = 216
  const H = 118

  test('automatic plot: 8 % explosion leaves the radius as it is (ours used to shrink it by 1.08)', () => {
    const plain = radius(run(pie(), W, H).svg)
    const blown = radius(run(pie(8), W, H).svg)
    expect(blown).toBeCloseTo(plain, 3)
  })

  /** Each slice's [apex x, apex y] (pie paths start at their apex). */
  const apexes = (svg: string) => [...layer(svg, 'marks').matchAll(/<path d="M([-\d.]+) ([-\d.]+) L/g)].map((m) => [Number(m[1]), Number(m[2])])
  const spec = (ser: Record<string, unknown>, layout?: Record<string, number>): ChartSpec =>
    ({
      categories: ['a', 'b', 'c'],
      plotArea: { ...(layout ? { layout } : {}), plots: [{ type: 'pie', varyColors: true, series: [{ tx: 'S', val: [12, 58, 30], ...ser }] }] },
    }) as ChartSpec
  // PowerPoint 16.x, 360 × 270 chart, no title / legend: R = 124 at (180, 135);
  // the 30 % slice's bisector points (−0.809, −0.588)
  const offset = (svg: string, i: number) => {
    const [x, y] = apexes(svg)[i]
    return Math.hypot(x - 180, y - 135)
  }

  test.each([
    // [dPt explosion %, PowerPoint's offset of the 30 % slice / R]
    [5, 0.05],
    [100, 0.15],
    [200, 0.15],
    [400, 0.15],
  ])('a point explosion keeps R and stops at the chart edge: %i %%', (e, ppt) => {
    const svg = run(spec({ dPt: [{ idx: 2, explosion: e }] }), 360, 270).svg
    expect(radius(svg)).toBeCloseTo(124, 3)
    expect(offset(svg, 2) / 124).toBeCloseTo(ppt, 4)
  })

  test('20 % on every point: each cut to the whole percent that fits (PowerPoint: 9 / 10 / 15 %)', () => {
    const svg = run(spec({ dPt: [0, 1, 2].map((idx) => ({ idx, explosion: 20 })) }), 360, 270).svg
    expect(radius(svg)).toBeCloseTo(124, 3)
    expect([0, 1, 2].map((i) => Math.round((offset(svg, i) / 124) * 1000) / 1000)).toEqual([0.09, 0.1, 0.15])
  })

  test('a series explosion shrinks the pie by 1 + e (PowerPoint: 25 % → R 99.2, 100 % → 62)', () => {
    expect(radius(run(spec({ explosion: 25 }), 360, 270).svg)).toBeCloseTo(99.2, 3)
    expect(radius(run(spec({ explosion: 100 }), 360, 270).svg)).toBeCloseTo(62, 3)
    // a point's own explosion over it keeps that size (PowerPoint: s20 + p60 → R 103.33)
    expect(radius(run(spec({ explosion: 20, dPt: [{ idx: 2, explosion: 60 }] }), 360, 270).svg)).toBeCloseTo(124 / 1.2, 2)
  })

  test('manual plot layout: same rules (PowerPoint: series 30 % → R ÷ 1.3; point 100 % → 85 %)', () => {
    const layout = { x: 0.2, y: 0.1, w: 0.5, h: 0.8 }
    expect(radius(run(spec({}, layout), 360, 270).svg)).toBeCloseTo(90, 3)
    expect(radius(run(spec({ explosion: 30 }, layout), 360, 270).svg)).toBeCloseTo(90 / 1.3, 3)
    const svg = run(spec({ dPt: [{ idx: 2, explosion: 100 }] }, layout), 360, 270).svg
    expect(radius(svg)).toBeCloseTo(90, 3)
    const [x, y] = apexes(svg)[2]
    expect(Math.hypot(x - 162, y - 135) / 90).toBeCloseTo(0.85, 4)
  })
})

describe('category labels keep the tick room with no tick marks (PowerPoint)', () => {
  const hbar = (majorTickMark: 'out' | 'none') =>
    ({
      categories: ['Alpha', 'Beta', 'Gamma'],
      plotArea: {
        plots: [{ type: 'bar', barDir: 'bar', grouping: 'clustered', axIds: [0, 1], series: [{ tx: 'S', val: [0.8, 0.5, 0.1] }] }],
        axes: [
          { id: 0, kind: 'cat', axPos: 'l', crossAx: 1, majorTickMark, spPr: { line: 'none' } },
          { id: 1, kind: 'val', axPos: 'b', crossAx: 0, delete: true },
        ],
      },
    }) as ChartSpec
  /** x of each category label (its text group's translate). */
  const labelXs = (svg: string) =>
    [...layer(svg, 'category-axis').matchAll(/<g transform="translate\(([\d.]+) /g)].map((m) => Number(m[1]))

  test('horizontal bars: labels sit as far from the axis without ticks as with out ticks', () => {
    const out = run(hbar('out'))
    const none = run(hbar('none'))
    expect(none.layout!.plotArea!.x).toBeCloseTo(out.layout!.plotArea!.x, 3)
    expect(labelXs(none.svg)).toEqual(labelXs(out.svg))
    expect(labelXs(none.svg).length).toBe(3)
  })
})

describe('bubble axes: data ± 10 % of the largest magnitude (PowerPoint object model)', () => {
  const axesOf = (x: number[], y: number[], size: number[], w = 600, h = 300) =>
    resolveChart(
      {
        legend: false,
        title: false,
        plotArea: {
          plots: [{ type: 'scatter', axIds: [0, 1], series: [{ tx: 'S', x, y, size }] }],
          axes: [
            { id: 0, kind: 'val', axPos: 'b', crossAx: 1 },
            { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
          ],
        },
      } as ChartSpec,
      undefined,
      { width: w, height: h },
    ).axes.xy!
  // [x data, y data, sizes] → PowerPoint's x / y MinimumScale … MaximumScale
  const measured: [number[], number[], number[], [number, number], [number, number]][] = [
    [[10, 20, 30, 42], [10, 20, 30, 40], [1, 1, 1, 10], [0, 50], [0, 50]],
    [[10, 20, 30, 44], [10, 20, 30, 40], [10, 10, 10, 1], [0, 60], [0, 50]],
    [[10, 20, 30, 46], [10, 20, 30, 40], [1, 1, 1, 10], [0, 60], [0, 50]],
    [[94.8, 39.5, 4.8, 82.1, 9.4], [35, 54.6, 12.9, 5.2, 25.1], [12.8, 28, 3.9, 28.7, 47.4], [-20, 120], [-10, 70]],
    [[90, 78, 87.5, 79.8, 39.2, 39.9], [6.2, 38.1, 3.7, 4, 12.5, 9.7], [17.7, 3.6, 1, 8.4, 6, 18.8], [0, 120], [-5, 45]],
  ]
  test.each(measured)('x %j y %j', (x, y, size, wx, wy) => {
    const a = axesOf(x, y, size)
    expect(a.x.domain).toEqual(wx)
    expect(a.y.domain).toEqual(wy)
  })
  test('a plain scatter keeps the ordinary bounds', () => {
    const plain = resolveChart(
      {
        legend: false,
        plotArea: {
          plots: [{ type: 'scatter', axIds: [0, 1], series: [{ tx: 'S', x: [10, 20, 30, 44], y: [10, 20, 30, 40] }] }],
          axes: [
            { id: 0, kind: 'val', axPos: 'b', crossAx: 1 },
            { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
          ],
        },
      } as ChartSpec,
      undefined,
      { width: 600, height: 300 },
    ).axes.xy!
    expect(plain.x.domain).toEqual([0, 50])
  })
})

describe('horizontal-axis labels: first baseline 5/3 · ascent · fs below the axis (PowerPoint, 8–24 pt, 4 fonts)', () => {
  /** [baseline y, x] of each label in a layer: its group's translate + the text's own y. */
  const baselines = (svg: string, name: string) =>
    [...layer(svg, name).matchAll(/<g transform="translate\(([-\d.]+) ([-\d.]+)\)"[^>]*>\s*<text x="[-\d.]+" y="([-\d.]+)"[^>]*>([^<]*)</g)].map(
      (m) => ({ x: Number(m[1]), y: Number(m[2]) + Number(m[3]), text: m[4] }),
    )
  const at = (fontFamily: string, fontSize: number, barDir: 'col' | 'bar', majorTickMark: 'out' | 'none' = 'out') => {
    const spec = cartesian({ type: 'bar', barDir, grouping: 'clustered', series: [{ tx: 'S', val: [1, 2, 3] }] }, ['Alpha', 'Beta', 'Gamma'])
    const axes = spec.plotArea.axes! as { axPos: string; majorTickMark?: string }[]
    if (barDir === 'bar') ((axes[0].axPos = 'l'), (axes[1].axPos = 'b'))
    for (const a of axes) a.majorTickMark = majorTickMark
    return renderChartSVG(spec, { width: 480, height: 300, theme: { fontFamily, fontSize }, debug: true })
  }

  test.each([
    // [font, size, PowerPoint's baseline below the plot (pt)]
    ['Unifont', 8, 11.65],
    ['Unifont', 10, 14.87],
    ['Unifont', 24, 35.06],
    ['Calibri', 10, 16.41],
    ['Arial', 14, 21.5],
    ['Times New Roman', 24, 35.16],
  ] as const)('category labels under columns: %s %i pt', (font, fs, ppt) => {
    const r = at(font, fs, 'col')
    const plot = r.layout!.plotArea!
    const ys = baselines(r.svg, 'category-axis').map((l) => l.y - (plot.y + plot.h))
    expect(ys.length).toBe(3)
    for (const y of ys) expect(Math.abs(y - ppt)).toBeLessThan(0.6)
    // tick marks do not move them
    const none = at(font, fs, 'col', 'none')
    expect(baselines(none.svg, 'category-axis').map((l) => l.y)).toEqual(baselines(r.svg, 'category-axis').map((l) => l.y))
  })

  test('horizontal bars: value labels under the plot as category labels; category labels u·fs left of the axis', () => {
    const r = at('Unifont', 12, 'bar')
    const plot = r.layout!.plotArea!
    const vals = baselines(r.svg, 'value-axis')
    expect(vals.length).toBeGreaterThan(2)
    // PowerPoint: 18.10 pt at 12 pt Unifont
    for (const l of vals) expect(Math.abs(l.y - (plot.y + plot.h) - 18.1)).toBeLessThan(0.7)
    // mockMeasure: "Alpha" at 12 pt = 30 wide; PowerPoint: its right edge 9.5 pt left of the plot
    const alpha = baselines(r.svg, 'category-axis').find((l) => l.text === 'Alpha')!
    expect(plot.x - (alpha.x + 30)).toBeCloseTo(9.5, 3)
  })
})
