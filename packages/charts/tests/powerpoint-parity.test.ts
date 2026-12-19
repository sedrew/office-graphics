/**
 * powerpoint-parity.test.ts — behaviours measured against PowerPoint exports
 * (pptx → PDF), one `describe` per divergence that was fixed.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, fontLineHeight, registerFontLineHeight, type ChartSpec } from '../src/index.js'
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

describe('label / title / legend bands follow the font line height (Office: win ascent + descent)', () => {
  // mockMeasure ignores the family, so only the line-height rule differs
  const spec = (): ChartSpec =>
    ({
      ...cartesian({ type: 'bar', barDir: 'col', grouping: 'clustered', series: [{ tx: 'S', val: [1, 2, 3] }] }),
      title: { text: 'Title' },
      legend: { position: 'b' },
    }) as ChartSpec
  const lay = (fontFamily: string) =>
    renderChartSVG(spec(), { width: 480, height: 320, theme: { fontFamily, fontSize: 12 }, debug: true }).layout!

  test('line heights: Unifont 1 em (the measured layout), Calibri 1.2207, Arial 1.1499; unknown → 1', () => {
    expect(fontLineHeight('Unifont')).toBe(1)
    expect(fontLineHeight('Calibri')).toBeCloseTo(1.2207, 4)
    expect(fontLineHeight('"Arial", sans-serif')).toBeCloseTo(1.1499, 4)
    expect(fontLineHeight('No Such Font')).toBe(1)
  })

  test('Calibri vs Unifont: the plot starts lower (title band) and ends higher (axis labels + legend row)', () => {
    const u = lay('Unifont')
    const c = lay('Calibri')
    const extra = (fs: number) => (fontLineHeight('Calibri') - 1) * fs
    // the chart title is 18 pt by default, in the theme family
    expect(c.plotArea!.y - u.plotArea!.y).toBeCloseTo(extra(18), 1)
    // bottom: the category labels' band (12 pt) and the legend row (12 pt) each grow
    const bottom = (l: typeof u) => l.plotArea!.y + l.plotArea!.h
    expect(bottom(u) - bottom(c)).toBeCloseTo(extra(12) * 2, 1)
  })

  test('registerFontLineHeight teaches a family', () => {
    registerFontLineHeight('Synthetic Sans', 1.3)
    expect(fontLineHeight('synthetic sans')).toBe(1.3)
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

describe('inEnd label longer than its bar (PowerPoint: from the base, out past the end)', () => {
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
  const GAP = 2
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
    expect(lh + 2 * GAP).toBeGreaterThan(bh)
    near(ly + lh, by + bh - GAP) // its bottom just inside the base
    expect(ly).toBeLessThan(by) // its top past the column's end
  })
})

describe('exploded pie (PowerPoint: the pie keeps its size, the slice moves explosion × R out)', () => {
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

  test('automatic plot: an explosion that would leave the chart shrinks the pie just enough', () => {
    const plain = radius(run(pie(), W, H).svg)
    const blown = radius(run(pie(300), W, H).svg)
    expect(blown).toBeLessThan(plain)
    // …but less than the blanket ÷ (1 + explosion)
    expect(blown).toBeGreaterThan(plain / 4)
  })

  test('manual plot layout: the pulled-out slice is fitted in (÷ (1 + explosion))', () => {
    const layout = { x: 0.1, y: 0.2, w: 0.5, h: 0.7 }
    const plain = radius(run(pie(undefined, layout), W, H).svg)
    const blown = radius(run(pie(8, layout), W, H).svg)
    expect(blown).toBeCloseTo(plain / 1.08, 2)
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
