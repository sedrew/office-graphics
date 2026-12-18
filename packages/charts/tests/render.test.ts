/**
 * render.test.ts — end-to-end SVG shape for the M1 slice (frame + title).
 * Marks/axes/legend land in later milestones; this locks the scaffold.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, computeChartLayout, type ChartSpec } from '../src/index.js'
import { SvgSurface } from '../src/surface/svg.js'

const baseSpec: ChartSpec = {
  chartSpace: { spPr: { line: { color: '#D9D9D9', width: 1 } } },
  title: { text: 'Quarterly revenue' },
  categories: ['Q1', 'Q2', 'Q3', 'Q4'],
  plotArea: {
    plots: [
      {
        type: 'bar',
        barDir: 'col',
        grouping: 'clustered',
        series: [{ tx: 'Plan', val: [10, 20, 15, 30] }],
      },
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b' },
      { id: 1, kind: 'val', axPos: 'l' },
    ],
  },
  legend: { position: 'b' },
}

describe('renderChartSVG (M1 scaffold)', () => {
  test('produces a well-formed, sized SVG', () => {
    const { svg, width, height } = renderChartSVG(baseSpec, { width: 480, height: 300 })
    expect(width).toBe(480)
    expect(height).toBe(300)
    expect(svg.startsWith('<svg')).toBe(true)
    expect(svg).toContain('viewBox="0 0 480 300"')
    expect(svg.trimEnd().endsWith('</svg>')).toBe(true)
  })

  test('draws chartSpace outline, plotArea frame and the title text', () => {
    const { svg } = renderChartSVG(baseSpec, { width: 480, height: 300 })
    expect(svg).toContain('stroke="#D9D9D9"')
    expect(svg).toContain('Quarterly revenue')
    // plotArea frame uses the theme axis color
    expect(svg).toContain('stroke="#BFBFBF"')
  })

  test('escapes text content', () => {
    const { svg } = renderChartSVG(
      { ...baseSpec, title: { text: 'A & B <C>' } },
      { width: 300, height: 200 },
    )
    expect(svg).toContain('A &amp; B &lt;C&gt;')
    expect(svg).not.toContain('A & B <C>')
  })

  test('no title / no legend still renders a plot frame', () => {
    const { svg } = renderChartSVG(
      { ...baseSpec, title: false, legend: false },
      { width: 300, height: 200 },
    )
    expect(svg).toContain('<rect')
    expect(svg).not.toContain('Quarterly revenue')
  })

  test('legend: one swatch + label per series, colored from the palette', () => {
    const spec: ChartSpec = {
      ...baseSpec,
      plotArea: {
        ...baseSpec.plotArea,
        plots: [
          {
            type: 'bar',
            barDir: 'col',
            grouping: 'clustered',
            series: [
              { tx: 'Plan', val: [10, 20, 15, 30] },
              { tx: 'Actual', val: [12, 18, 22, 25] },
            ],
          },
        ],
      },
    }
    const { svg } = renderChartSVG(spec, { width: 480, height: 300 })
    expect(svg).toContain('Plan')
    expect(svg).toContain('Actual')
    // series 1 = accent1, series 2 = accent2
    expect(svg).toContain('fill="#4472C4"')
    expect(svg).toContain('fill="#ED7D31"')
  })

  test('legend position changes which side loses space (plot shifts)', () => {
    const right = renderChartSVG({ ...baseSpec, legend: { position: 'r' } }, { width: 480, height: 300 })
    const bottom = renderChartSVG({ ...baseSpec, legend: { position: 'b' } }, { width: 480, height: 300 })
    const plotRight = firstRectAfterFrame(right.svg)
    const plotBottom = firstRectAfterFrame(bottom.svg)
    // right-side legend narrows the plot; bottom legend does not
    expect(plotRight.w).toBeLessThan(plotBottom.w)
    // bottom-side legend shortens the plot; right legend does not
    expect(plotBottom.h).toBeLessThan(plotRight.h)
  })

  test('M3: value-axis tick labels, axis lines and gridlines are drawn', () => {
    const { svg } = renderChartSVG(baseSpec, { width: 480, height: 300 })
    // value ticks for [10,20,15,30] → nice domain 0..30ish, includes "0" and "30"
    expect(svg).toContain('>0<')
    expect(svg).toContain('>30<')
    // category labels
    expect(svg).toContain('>Q1<')
    expect(svg).toContain('>Q4<')
    // gridlines use the theme grid color; axis lines the axis color
    expect(svg).toContain('stroke="#D9D9D9"')
    expect(svg).toContain('stroke="#BFBFBF"')
  })

  test('M3: axis gutters shrink the plot area vs. a no-axes chart', () => {
    const withAxes = renderChartSVG(baseSpec, { width: 480, height: 300 })
    const noAxes = renderChartSVG(
      { ...baseSpec, plotArea: { plots: [{ type: 'pie', series: [{ val: [1, 2, 3] }] }], axes: [] } },
      { width: 480, height: 300 },
    )
    const p1 = firstRectAfterFrame(withAxes.svg)
    const p2 = firstRectAfterFrame(noAxes.svg)
    // a pie's plot area is the centred square (PowerPoint), so compare against
    // the frame itself: 11 pt margin each side, then the value-label gutter
    expect(p1.x).toBeGreaterThan(11)
    expect(p1.w).toBeLessThan(480 - 22)
    expect(p2.w).toBeCloseTo(p2.h, 3)
  })

  test('series with no tx get "Series N" names', () => {
    const spec: ChartSpec = {
      ...baseSpec,
      plotArea: {
        ...baseSpec.plotArea,
        plots: [
          { type: 'bar', barDir: 'col', grouping: 'clustered', series: [{ val: [1, 2, 3, 4] }] },
        ],
      },
    }
    const { svg } = renderChartSVG(spec, { width: 400, height: 260 })
    expect(svg).toContain('Series 1')
  })
})

describe('plotArea.layout (c:manualLayout)', () => {
  test('pins the plot box to explicit fractions of the chart area', () => {
    const spec: ChartSpec = {
      ...baseSpec,
      plotArea: {
        ...baseSpec.plotArea,
        layout: { x: 0.1, y: 0.2, w: 0.6, h: 0.5 },
      },
    }
    const { svg } = renderChartSVG(spec, { width: 1000, height: 800 })
    const p = firstRectAfterFrame(svg)
    expect(p.x).toBeCloseTo(100, 3) // 0.1 * 1000
    expect(p.y).toBeCloseTo(160, 3) // 0.2 * 800
    expect(p.w).toBeCloseTo(600, 3) // 0.6 * 1000
    expect(p.h).toBeCloseTo(400, 3) // 0.5 * 800
  })

  test('without layout the plot box is derived from gutters (smaller than the chart)', () => {
    const { svg } = renderChartSVG(baseSpec, { width: 1000, height: 800 })
    const p = firstRectAfterFrame(svg)
    expect(p.x).toBeGreaterThan(20)
    expect(p.w).toBeLessThan(980)
  })
})

/**
 * The plotArea rect is the only `fill="none"` rect with no stroke (chartSpace
 * has a stroke, bars/pie have color fills). `<defs>` (clip paths) is stripped.
 */
function firstRectAfterFrame(svg: string): { x: number; y: number; w: number; h: number } {
  const body = svg.replace(/<defs>.*?<\/defs>/s, '')
  const m = body.match(
    /<rect x="([-\d.]+)" y="([-\d.]+)" width="([-\d.]+)" height="([-\d.]+)" fill="none"\/>/,
  )
  if (!m) throw new Error('no plotArea rect found')
  return { x: +m[1], y: +m[2], w: +m[3], h: +m[4] }
}

describe('SvgSurface primitives', () => {
  test('solid + gradient paints, dedup of identical gradients', () => {
    const s = new SvgSurface(100, 100)
    s.rect({ x: 0, y: 0, w: 50, h: 50 }, { fill: { kind: 'solid', color: '#f00', alpha: 0.5 } })
    const grad = {
      kind: 'linear' as const,
      angle: 90,
      stops: [
        { offset: 0, color: '#000' },
        { offset: 1, color: '#fff' },
      ],
    }
    s.rect({ x: 0, y: 0, w: 10, h: 10 }, { fill: grad })
    s.rect({ x: 10, y: 10, w: 10, h: 10 }, { fill: grad })
    const out = s.toString()
    expect(out).toContain('fill-opacity="0.5"')
    expect((out.match(/<linearGradient/g) ?? []).length).toBe(1)
  })

  test('path serializes PathCmd[] to a d string', () => {
    const s = new SvgSurface(100, 100)
    s.path(
      [
        ['M', 0, 0],
        ['L', 10, 0],
        ['A', 5, 5, 0, 0, 1, 10, 10],
        ['Z'],
      ],
      { fill: { kind: 'solid', color: '#123456' } },
    )
    expect(s.toString()).toContain('d="M0 0 L10 0 A5 5 0 0 1 10 10 Z"')
  })

  test('nested group transform', () => {
    const s = new SvgSurface(100, 100)
    s.group({ translate: { x: 5, y: 6 }, rotate: 90, pivot: { x: 1, y: 2 } }, () => {
      s.line({ x: 0, y: 0 }, { x: 1, y: 1 }, { paint: { kind: 'solid', color: '#000' }, width: 1 })
    })
    expect(s.toString()).toContain('<g transform="translate(5 6) rotate(90 1 2)">')
  })
})

describe('computeChartLayout', () => {
  test('returns the layout as plain data, no SVG', () => {
    const layout = computeChartLayout(baseSpec, { width: 480, height: 300 })
    expect(layout.chart).toEqual({ w: 480, h: 300 })
    expect(layout.plotArea?.w).toBeGreaterThan(0)
    expect(layout.plotArea?.h).toBeGreaterThan(0)
    expect(layout.valueAxis?.ticks.length).toBeGreaterThan(1)
    // plot sits inside the chart box
    expect(layout.plotArea!.x).toBeGreaterThanOrEqual(0)
    expect(layout.plotArea!.x + layout.plotArea!.w).toBeLessThanOrEqual(480)
  })
})
