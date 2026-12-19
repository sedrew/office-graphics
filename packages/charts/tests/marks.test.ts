/**
 * marks.test.ts — M4 bars + M6 pie geometry and render output.
 */
import { describe, test, expect } from 'vitest'
import { pieSlices } from '@office-graphics/core/geometry/arc.js'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

describe('pieSlices', () => {
  test('fractions sum to the circle; angles are contiguous', () => {
    const s = pieSlices({ values: [1, 2, 1], cx: 50, cy: 50, outerR: 40 })
    expect(s).toHaveLength(3)
    expect(s.reduce((a, x) => a + x.fraction, 0)).toBeCloseTo(1, 9)
    expect(s[0].endAngle).toBeCloseTo(s[1].startAngle, 9)
    // first slice = 1/4 turn
    expect(s[0].endAngle - s[0].startAngle).toBeCloseTo(Math.PI / 2, 9)
  })

  test('single value → full circle as two arcs, no zero-length move', () => {
    const s = pieSlices({ values: [5], cx: 0, cy: 0, outerR: 10 })
    expect(s).toHaveLength(1)
    const arcs = s[0].path.filter((c) => c[0] === 'A')
    expect(arcs).toHaveLength(2)
  })

  test('doughnut slice is an annular sector (outer arc + inner arc)', () => {
    const s = pieSlices({ values: [1, 1], cx: 0, cy: 0, outerR: 20, innerR: 10 })
    const arcs = s[0].path.filter((c) => c[0] === 'A')
    expect(arcs).toHaveLength(2)
    expect(arcs[0][1]).toBe(20) // outer radius
    expect(arcs[1][1]).toBe(10) // inner radius
  })

  test('negative / zero values are skipped', () => {
    const s = pieSlices({ values: [3, -1, 0, 2], cx: 0, cy: 0, outerR: 10 })
    expect(s.map((x) => x.index)).toEqual([0, 3])
  })

  test('explode offsets the slice center outward', () => {
    const plain = pieSlices({ values: [1, 1], cx: 100, cy: 100, outerR: 40 })
    const blown = pieSlices({ values: [1, 1], cx: 100, cy: 100, outerR: 40, explode: [0.2, 0] })
    // first move command differs once exploded
    expect(JSON.stringify(blown[0].path[0])).not.toBe(JSON.stringify(plain[0].path[0]))
    expect(JSON.stringify(blown[1].path[0])).toBe(JSON.stringify(plain[1].path[0]))
  })
})

const bar = (over: Partial<ChartSpec['plotArea']['plots'][number]> = {}): ChartSpec => ({
  categories: ['Q1', 'Q2', 'Q3', 'Q4'],
  plotArea: {
    plots: [
      {
        type: 'bar',
        barDir: 'col',
        grouping: 'clustered',
        series: [
          { tx: 'Plan', val: [10, 20, 15, 30] },
          { tx: 'Actual', val: [12, 18, 22, 25] },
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

describe('bar marks render', () => {
  test('clustered: one colored rect per (series × category)', () => {
    const { svg } = renderChartSVG(bar(), { width: 480, height: 300 })
    // no legend in this spec → 4 bars per series
    expect((svg.match(/fill="#4472C4"/g) ?? []).length).toBe(4)
    expect((svg.match(/fill="#ED7D31"/g) ?? []).length).toBe(4)
  })

  test('bars are clipped to the plot area', () => {
    const { svg } = renderChartSVG(bar(), { width: 480, height: 300 })
    expect(svg).toContain('clip-path="url(#')
  })

  test('dPt fill override recolors one bar', () => {
    const spec = bar()
    ;(spec.plotArea.plots[0] as any).series[0].dPt = [{ idx: 2, spPr: { fill: { color: '#C00000' } } }]
    const { svg } = renderChartSVG(spec, { width: 480, height: 300 })
    expect(svg).toContain('fill="#C00000"')
    expect((svg.match(/fill="#4472C4"/g) ?? []).length).toBe(3) // 4 − 1 overridden
  })

  test('data labels: showVal draws the formatted values', () => {
    const spec = bar({ dLbls: { showVal: true } } as any)
    const { svg } = renderChartSVG(spec, { width: 560, height: 340 })
    expect(svg).toContain('>10<')
    expect(svg).toContain('>30<')
  })

  test('stacked: bars in a category share x and stack', () => {
    const spec = bar({ grouping: 'stacked' } as any)
    const { svg } = renderChartSVG(spec, { width: 480, height: 300 })
    // still 8 data rects
    const dataRects = (svg.match(/<rect x="[-\d.]+" y="[-\d.]+" width="[-\d.]+" height="[-\d.]+" fill="#(4472C4|ED7D31)"/g) ?? [])
    expect(dataRects.length).toBe(8)
  })
})

describe('horizontal bars (barDir: "bar")', () => {
  const hbar = (over: Record<string, unknown> = {}): ChartSpec => ({
    categories: ['North', 'South', 'East', 'West'],
    plotArea: {
      plots: [
        {
          type: 'bar',
          barDir: 'bar',
          grouping: 'clustered',
          series: [{ tx: 'Sales', val: [30, 45, 20, 55] }],
          ...(over as any),
        },
      ],
      axes: [
        { id: 0, kind: 'cat', axPos: 'l' },
        { id: 1, kind: 'val', axPos: 'b' },
      ],
    },
  })

  test('bars are wider than tall (horizontal) and category labels are on the left', () => {
    const { svg } = renderChartSVG(hbar(), { width: 480, height: 300 })
    const bars = [...svg.matchAll(
      /<rect x="([-\d.]+)" y="([-\d.]+)" width="([-\d.]+)" height="([-\d.]+)" fill="#4472C4"/g,
    )].map((m) => ({ x: +m[1], y: +m[2], w: +m[3], h: +m[4] }))
    expect(bars).toHaveLength(4)
    for (const b of bars) expect(b.w).toBeGreaterThan(b.h)
    // all bars share the same left edge (grow from x baseline)
    expect(new Set(bars.map((b) => Math.round(b.x))).size).toBe(1)
    // category labels present
    expect(svg).toContain('>North<')
    expect(svg).toContain('>West<')
  })

  test('first category sits at the bottom (PowerPoint default)', () => {
    const svg = renderChartSVG(hbar(), { width: 480, height: 300 }).svg
    const ys = [...svg.matchAll(/<rect x="[-\d.]+" y="([-\d.]+)"[^>]*fill="#4472C4"/g)].map((m) => +m[1])
    // rects are emitted in category order 0..3; category 0 is the lowest (largest y)
    expect(ys[0]).toBeGreaterThan(ys[3])
  })

  test('scaling.orientation "maxMin" (reverse order) puts the first category on top', () => {
    const svg = renderChartSVG(
      {
        categories: ['North', 'South', 'East', 'West'],
        plotArea: {
          plots: [{ type: 'bar', barDir: 'bar', grouping: 'clustered', series: [{ tx: 'S', val: [30, 45, 20, 55] }] }],
          axes: [
            { id: 0, kind: 'cat', axPos: 'l', scaling: { orientation: 'maxMin' } },
            { id: 1, kind: 'val', axPos: 'b' },
          ],
        },
      },
      { width: 480, height: 300 },
    ).svg
    const ys = [...svg.matchAll(/<rect x="[-\d.]+" y="([-\d.]+)"[^>]*fill="#4472C4"/g)].map((m) => +m[1])
    expect(ys[0]).toBeLessThan(ys[3])
  })

  test('stacked horizontal: bars share a top edge and stack rightward', () => {
    const { svg } = renderChartSVG(
      hbar({ grouping: 'stacked', series: [
        { tx: 'A', val: [10, 20, 15, 25] },
        { tx: 'B', val: [8, 12, 10, 14] },
      ] }),
      { width: 480, height: 300 },
    )
    const a = [...svg.matchAll(/<rect x="([-\d.]+)" y="([-\d.]+)" width="([-\d.]+)" height="([-\d.]+)" fill="#4472C4"/g)]
    const b = [...svg.matchAll(/<rect x="([-\d.]+)" y="([-\d.]+)" width="([-\d.]+)" height="([-\d.]+)" fill="#ED7D31"/g)]
    expect(a).toHaveLength(4)
    expect(b).toHaveLength(4)
    // series B for a category starts where series A ends
    const aEnd = +a[0][1] + +a[0][3]
    expect(Math.abs(+b[0][1] - aEnd)).toBeLessThan(1)
  })
})

describe('pie marks render', () => {
  const pieSpec: ChartSpec = {
    title: { text: 'Split' },
    plotArea: {
      plots: [{ type: 'pie', series: [{ cat: ['A', 'B', 'C', 'D'], val: [30, 25, 25, 20] }] }],
      axes: [],
    },
    legend: { position: 'r' },
  }

  test('one path per slice, palette-colored, white separators', () => {
    const { svg } = renderChartSVG(pieSpec, { width: 400, height: 300 })
    const paths = (svg.match(/<path d="M[^"]+" fill="#[0-9A-F]{6}" stroke="#FFFFFF"/g) ?? []).length
    expect(paths).toBe(4)
    expect(svg).toContain('fill="#4472C4"')
    expect(svg).toContain('fill="#ED7D31"')
  })

  test('doughnut leaves a hole (annular sectors: 2 arcs per slice)', () => {
    const { svg } = renderChartSVG(
      { ...pieSpec, plotArea: { plots: [{ type: 'doughnut', holeSize: 60, series: [{ val: [1, 1, 1] }] }], axes: [] } },
      { width: 400, height: 300 },
    )
    const firstPath = svg.match(/<path d="([^"]+)"/)![1]
    expect((firstPath.match(/A/g) ?? []).length).toBe(2)
  })

  test('multi-ring doughnut: one ring of paths per series, inner→outer radii grow', () => {
    const spec: ChartSpec = {
      title: { text: 'By year' },
      categories: ['A', 'B', 'C', 'D'],
      plotArea: {
        plots: [
          {
            type: 'doughnut',
            holeSize: 40,
            series: [
              { val: [10, 20, 30, 40] },
              { val: [15, 15, 25, 45] },
              { val: [20, 30, 20, 30] },
            ],
          },
        ],
        axes: [],
      },
    }
    const { svg } = renderChartSVG(spec, { width: 420, height: 360 })
    // 3 rings × 4 slices = 12 slice paths
    const paths = (svg.match(/<path d="M[^"]+" fill="#[0-9A-F]{6}" stroke="#FFFFFF"/g) ?? []).length
    expect(paths).toBe(12)
    // every ring is an annular sector → 2 arcs per slice
    const firstArc = svg.match(/<path d="M[^"]*A([\d.]+)[^"]*A([\d.]+)/)!
    expect(+firstArc[1]).toBeGreaterThan(+firstArc[2]) // outer radius > inner radius
  })

  test('exploded slice: label follows the pulled-out slice (no overlap)', () => {
    const base: ChartSpec = {
      plotArea: {
        plots: [
          {
            type: 'pie',
            dLbls: { showPercent: true },
            series: [{ cat: ['A', 'B', 'C', 'D'], val: [25, 25, 25, 25] }],
          },
        ],
        axes: [],
      },
    }
    const exploded: ChartSpec = {
      plotArea: {
        plots: [
          {
            type: 'pie',
            dLbls: { showPercent: true },
            series: [
              { cat: ['A', 'B', 'C', 'D'], val: [25, 25, 25, 25], dPt: [{ idx: 1, explosion: 25 }] },
            ],
          },
        ],
        axes: [],
      },
    }
    const g = (svg: string) =>
      [...svg.matchAll(/<g transform="translate\(([-\d.]+) ([-\d.]+)\)"><text x="0"[^>]*>(\d+%)/g)].map(
        (m) => ({ x: +m[1], y: +m[2], t: m[3] }),
      )
    const b = g(renderChartSVG(base, { width: 400, height: 320 }).svg).find((l) => l.t === '25%')!
    const e = g(renderChartSVG(exploded, { width: 400, height: 320 }).svg)
    // 4 distinct percent labels, and the B slice's label moved outward vs. the base
    expect(e.filter((l) => l.t === '25%')).toHaveLength(4)
    // at least one label position differs (the exploded one shifted)
    expect(e.some((l) => Math.abs(l.x - b.x) > 4 || Math.abs(l.y - b.y) > 4)).toBe(true)
  })

  test('crowded percent labels do not stack on the same y (per-side de-collision)', () => {
    const spec: ChartSpec = {
      plotArea: {
        plots: [
          {
            type: 'pie',
            // outside labels: the per-side de-collision only applies there
            dLbls: { showPercent: true, position: 'outEnd' },
            // many thin slices on one side
            series: [{ cat: ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'], val: [40, 3, 3, 3, 3, 3, 3, 42] }],
          },
        ],
        axes: [],
      },
    }
    const { svg } = renderChartSVG(spec, { width: 460, height: 360 })
    const labels = [...svg.matchAll(/<g transform="translate\(([-\d.]+) ([-\d.]+)\)"><text x="0"[^>]*>\d+%/g)].map(
      (m) => ({ x: +m[1], y: +m[2] }),
    )
    expect(labels.length).toBe(8)
    // de-collision is per side: within one side, consecutive labels are at least
    // a line-height apart (a left and a right label may share a y)
    for (const side of [labels.filter((l) => l.x < 230), labels.filter((l) => l.x >= 230)]) {
      const ys = side.map((l) => l.y).sort((a, b) => a - b)
      for (let i = 1; i < ys.length; i++) expect(ys[i] - ys[i - 1]).toBeGreaterThan(6)
    }
  })

  test('doughnut centerText renders in the hole', () => {
    const { svg } = renderChartSVG(
      {
        plotArea: {
          plots: [
            {
              type: 'doughnut',
              holeSize: 60,
              centerText: '1,240\nTotal',
              series: [{ cat: ['a', 'b', 'c'], val: [40, 35, 25] }],
            },
          ],
          axes: [],
        },
      },
      { width: 400, height: 320 },
    )
    expect(svg).toContain('1,240')
    expect(svg).toContain('Total')
  })

  test('per-ring dPt explosion offsets a slice on that ring only', () => {
    const spec: ChartSpec = {
      plotArea: {
        plots: [
          {
            type: 'doughnut',
            holeSize: 30,
            series: [
              { cat: ['a', 'b', 'c'], val: [1, 1, 1], dPt: [{ idx: 0, explosion: 25 }] },
              { cat: ['a', 'b', 'c'], val: [1, 1, 1] },
            ],
          },
        ],
        axes: [],
      },
    }
    const plain: ChartSpec = {
      plotArea: {
        plots: [
          {
            type: 'doughnut',
            holeSize: 30,
            series: [
              { cat: ['a', 'b', 'c'], val: [1, 1, 1] },
              { cat: ['a', 'b', 'c'], val: [1, 1, 1] },
            ],
          },
        ],
        axes: [],
      },
    }
    const a = renderChartSVG(spec, { width: 400, height: 320 }).svg
    const b = renderChartSVG(plain, { width: 400, height: 320 }).svg
    expect(a).not.toBe(b)
  })

  test('slice labels: percent + category', () => {
    const spec: ChartSpec = {
      ...pieSpec,
      plotArea: {
        plots: [
          {
            type: 'pie',
            dLbls: { showCatName: true, showPercent: true },
            series: [{ cat: ['A', 'B', 'C', 'D'], val: [50, 25, 15, 10] }],
          },
        ],
        axes: [],
      },
    }
    const { svg } = renderChartSVG(spec, { width: 460, height: 320 })
    expect(svg).toContain('50%')
    // no separator: the parts on lines of their own (PowerPoint's pie default)
    expect(svg).toContain('>A</text>')
  })
})
