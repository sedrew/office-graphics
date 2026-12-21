/**
 * animatable.test.ts — `renderChartSVG(…, { animatable: true })` + `buildSteps`.
 *
 * The contract: without `animatable` the SVG is byte-for-byte the golden;
 * with it, unwrapping every `data-og` group gives that same SVG (paint order
 * untouched), and the groups / hints / steps follow the documented format.
 */
import { describe, test, expect, beforeAll } from 'vitest'
import { readdirSync, readFileSync, existsSync, statSync } from 'node:fs'
import { resolve, dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { renderChartSVG, buildSteps, type ChartSpec, type AnimGroup } from '../../src/index.js'
import { createVyazMeasure, type MeasureText } from '../../src/measure/text.js'
import { registerTestFonts, fontAvailable } from '../fonts.js'
import { unwrapOg } from './unwrap.js'

const CASES = resolve(dirname(fileURLToPath(import.meta.url)), '../cases')

function findCases(dir: string): string[] {
  const out: string[] = []
  for (const d of readdirSync(dir)) {
    if (d.startsWith('_')) continue
    const p = join(dir, d)
    if (!statSync(p).isDirectory()) continue
    if (existsSync(join(p, 'input.json'))) out.push(p)
    else out.push(...findCases(p))
  }
  return out
}

let measure: MeasureText
beforeAll(async () => {
  await registerTestFonts()
  measure = await createVyazMeasure()
})

describe('golden corpus', () => {
  const cases = findCases(CASES)
  test('there are goldens to check', () => expect(cases.length).toBeGreaterThan(20))
  for (const dir of cases) {
    const name = dir.slice(CASES.length + 1)
    const inp = JSON.parse(readFileSync(join(dir, 'input.json'), 'utf8'))
    // a case whose font is only installed locally (Roboto, macOS Arial) has a
    // golden measured with it; skip it where the file is missing, as cases.test.ts does
    test.skipIf(!fontAvailable(inp.theme?.fontFamily))(name, () => {
      const opts = { width: inp.width, height: inp.height, theme: inp.theme, measure }
      const plain = renderChartSVG(inp.spec, opts).svg
      // without the option: byte-for-byte the golden
      if (existsSync(join(dir, 'expected.svg'))) expect(plain + '\n').toBe(readFileSync(join(dir, 'expected.svg'), 'utf8'))
      // with it: the same SVG once the animation groups are unwrapped
      const anim = renderChartSVG(inp.spec, { ...opts, animatable: true })
      expect(anim.svg).not.toBe(plain)
      expect(unwrapOg(anim.svg)).toBe(plain)
      expect(anim.groups?.[0]?.role).toBe('chart')
    })
  }
})

const cat = ['North', 'South', 'East', 'West']
const axes = [
  { id: 0, kind: 'cat' as const, axPos: 'b' as const, crossAx: 1 },
  { id: 1, kind: 'val' as const, axPos: 'l' as const, crossAx: 0, majorGridlines: {} },
]
const S = (tx: string, val: number[]) => ({ tx, val })

const SPECS: Record<string, ChartSpec> = {
  'stacked column + labels': {
    categories: cat,
    title: { text: 'Sales' },
    plotArea: { plots: [{ type: 'bar', barDir: 'col', grouping: 'stacked', axIds: [0, 1], series: [S('A', [3, 4, 2, 5]), S('B', [2, -1, 3, 1])], dLbls: { showVal: true } }], axes },
    legend: { position: 'b' },
  },
  'hbar + trendline + error bars': {
    categories: cat,
    plotArea: {
      plots: [{
        type: 'bar', barDir: 'bar', grouping: 'clustered', axIds: [0, 1], dLbls: { showVal: true },
        series: [{ ...S('A', [3, 4, 2, 5]), trendline: [{ type: 'linear' }], errBars: [{ errDir: 'y', errBarType: 'both', errValType: 'fixedVal', val: 1 }] }],
      }],
      axes: [{ ...axes[0], axPos: 'l' }, { ...axes[1], axPos: 'b' }],
    },
  } as ChartSpec,
  'combo bar + line (secondary)': {
    categories: cat,
    plotArea: {
      plots: [
        { type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [S('A', [3, 4, 2, 5]), S('B', [1, 2, 3, 4])] },
        { type: 'line', grouping: 'standard', marker: true, axIds: [0, 2], series: [S('C', [30, 10, 40, 20])], dLbls: { showVal: true } },
      ],
      axes: [...axes, { id: 2, kind: 'val', axPos: 'r', crossAx: 0, crosses: 'max' }],
    },
  } as ChartSpec,
  'line with a gap + drop / high-low lines': {
    categories: cat,
    plotArea: {
      plots: [{
        type: 'line', grouping: 'standard', marker: true, axIds: [0, 1], dropLines: {}, hiLowLines: {}, smooth: true,
        series: [{ tx: 'A', val: [3, null, 2, 5] }, S('B', [1, 2, 3, 4])],
      }],
      axes,
    },
    dispBlanksAs: 'gap',
  } as ChartSpec,
  'doughnut 2 rings + labels': {
    categories: cat,
    plotArea: { plots: [{ type: 'doughnut', holeSize: 50, varyColors: true, series: [S('A', [1, 2, 3, 4]), S('B', [4, 3, 2, 1])], dLbls: { showPercent: true } }], axes: [] },
  } as ChartSpec,
  'exploded pie': {
    categories: cat,
    plotArea: { plots: [{ type: 'pie', varyColors: true, series: [{ ...S('A', [1, 2, 3, 4]), explosion: 20 }], dLbls: { showVal: true, dLblPos: 'outEnd' } }], axes: [] },
  } as ChartSpec,
  '3-D columns': {
    categories: cat,
    plotArea: { plots: [{ type: 'bar3D', barDir: 'col', grouping: 'standard', axIds: [0, 1], series: [S('A', [3, 4, 2, 5]), S('B', [1, 2, 3, 4])] }], axes },
    view3D: { rotX: 15, rotY: 20, perspective: 30 },
  } as ChartSpec,
  '3-D pie': { categories: cat, plotArea: { plots: [{ type: 'pie3D', varyColors: true, series: [S('A', [1, 2, 3, 4])], dLbls: { showVal: true } }], axes: [] } } as ChartSpec,
  '3-D area': {
    categories: cat,
    plotArea: { plots: [{ type: 'area3D', grouping: 'standard', axIds: [0, 1], series: [S('A', [3, 4, 2, 5]), S('B', [1, 2, 3, 4])] }], axes },
    view3D: { rotX: 15, rotY: 20, perspective: 30 },
  } as ChartSpec,
  'bar of pie': {
    categories: ['a', 'b', 'c', 'd', 'e', 'f', 'g'],
    plotArea: { plots: [{ type: 'ofPie', ofPieType: 'bar', gapWidth: 100, serLines: {}, varyColors: true, series: [S('S', [40, 25, 15, 8, 5, 4, 3])], dLbls: { showVal: true } }], axes: [] },
  } as ChartSpec,
  stock: {
    categories: cat,
    plotArea: {
      plots: [{ type: 'stock', axIds: [0, 1], hiLowLines: {}, upDownBars: {}, series: [S('Open', [2, 5, 3, 6]), S('High', [5, 6, 7, 8]), S('Low', [1, 2, 3, 4]), S('Close', [4, 3, 5, 5])] }],
      axes,
    },
  } as ChartSpec,
  surface: {
    categories: ['X1', 'X2', 'X3'],
    plotArea: { plots: [{ type: 'surface', axIds: [0, 1], series: [S('Y1', [5, 15, 25]), S('Y2', [12, 22, 32])] }], axes },
  } as ChartSpec,
  'scatter lines + bubble-free markers': {
    plotArea: {
      plots: [{ type: 'scatter', scatterStyle: 'lineMarker', axIds: [0, 1], series: [{ tx: 'A', x: [1, 2, 3], y: [3, 1, 2] }], dLbls: { showVal: true } }],
      axes: [{ id: 0, kind: 'val', axPos: 'b', crossAx: 1 }, { id: 1, kind: 'val', axPos: 'l', crossAx: 0 }],
    },
  } as ChartSpec,
  'radar with markers': {
    categories: ['a', 'b', 'c', 'd', 'e'],
    plotArea: { plots: [{ type: 'radar', radarStyle: 'marker', axIds: [0, 1], series: [S('A', [3, 4, 2, 5, 1])], dLbls: { showVal: true } }], axes },
  } as ChartSpec,
}

/** Drawn elements inside a `marks` / `data-labels` layer but in no point / series part group. */
function orphans(svg: string): string[] {
  const out: string[] = []
  const stack: { layer: boolean; part: boolean }[] = []
  const inLayer = () => stack.some((f) => f.layer)
  const inPart = () => stack.some((f) => f.part)
  for (const m of svg.matchAll(/<(\/?)([a-zA-Z]+)\b[^>]*?(\/?)>/g)) {
    const [tag, close, name, self] = m
    if (name === 'g') {
      if (close) stack.pop()
      else stack.push({ layer: /data-og-layer=/.test(tag), part: /data-og-role="(?!series")/.test(tag) })
    } else if (!close && /^(path|rect|line|polyline|polygon|circle|text)$/.test(name) && inLayer() && !inPart()) out.push(tag)
    void self
  }
  return out
}

const render = (spec: ChartSpec, animatable = false) => renderChartSVG(spec, { width: 480, height: 320, measure, animatable })
const roles = (g: AnimGroup[]) => new Set(g.map((x) => x.role))

describe('every chart kind: unwrapped = plain, every mark in a group', () => {
  for (const [name, spec] of Object.entries(SPECS)) {
    test(name, () => {
      const plain = render(spec).svg
      const anim = render(spec, true)
      expect(unwrapOg(anim.svg)).toBe(plain)
      expect(orphans(anim.svg)).toEqual([])
      const g = anim.groups!
      expect(g.every((x) => x.role === 'chart' || x.bbox)).toBe(true)
      expect(roles(g).has('background')).toBe(true)
      // every point / series part belongs to a series container of the same index
      for (const x of g.filter((q) => q.series != null && q.role !== 'series'))
        expect(g.some((c) => c.role === 'series' && c.series === x.series)).toBe(true)
    })
  }
})

describe('format', () => {
  test('stacked column: series containers of points; bars grow from their base', () => {
    const { groups, svg } = render(SPECS['stacked column + labels'], true)
    const pts = groups!.filter((g) => g.role === 'point')
    // 2 series × 4 categories of bars + their 8 labels
    expect(pts.length).toBe(16)
    const bar = pts.find((g) => g.series === 1 && g.category === 1 && g.hints)!
    expect(bar.hints!.grow).toBe('down') // a negative stacked segment
    const up = pts.find((g) => g.series === 0 && g.category === 0 && g.hints)!
    expect(up.hints!.grow).toBe('up')
    expect(up.hints!.base!.y).toBeCloseTo(up.bbox![1] + up.bbox![3], 0)
    expect(svg).toContain('<g data-og-role="series" data-series="0"')
    expect(svg).toMatch(/<g data-og-role="point" data-series="1" data-category="2" data-og-bbox="[^"]+" data-og-base="[^"]+" data-og-grow="up">/)
    // labels: their own series containers (after the marks), each label a point
    const containers = groups!.filter((g) => g.role === 'series')
    expect(containers.map((c) => c.series)).toEqual([0, 1, 0, 1])
  })

  test('combo: chart-wide series indexes across plots', () => {
    const { groups } = render(SPECS['combo bar + line (secondary)'], true)
    const series = [...new Set(groups!.filter((g) => g.role === 'series').map((g) => g.series))]
    expect(series).toEqual([0, 1, 2])
    expect(groups!.some((g) => g.role === 'series-line' && g.series === 2)).toBe(true)
  })

  test('lines: one series-line per unbroken run, cumulative lengths per category', () => {
    const { groups } = render(SPECS['line with a gap + drop / high-low lines'], true)
    const lines = groups!.filter((g) => g.role === 'series-line')
    const a = lines.filter((g) => g.series === 0)
    // [3, null, 2, 5]: a single point, then a run 2..3 — only runs of ≥ 2 points draw
    expect(a.length).toBe(1)
    expect(a[0].hints!.lengths!.map(([c]) => c)).toEqual([2, 3])
    const b = lines.find((g) => g.series === 1)!
    const ls = b.hints!.lengths!
    expect(ls.map(([c]) => c)).toEqual([0, 1, 2, 3])
    expect(ls[0][1]).toBe(0)
    for (let i = 1; i < ls.length; i++) expect(ls[i][1]).toBeGreaterThan(ls[i - 1][1])
    expect(b.hints!.length).toBeCloseTo(ls[3][1], 6)
    // high-low lines: none where only one series has a value (category 1) — no empty groups
    expect(groups!.filter((g) => g.role === 'group-line').map((g) => g.category)).toEqual([0, 2, 3])
  })

  test('pie: slice centre (after explosion), angles, radii', () => {
    const { groups } = render(SPECS['exploded pie'], true)
    const slices = groups!.filter((g) => g.role === 'point' && g.hints?.angles)
    expect(slices.length).toBe(4)
    expect(slices[0].hints!.angles![0]).toBeCloseTo(0, 6)
    expect(slices[3].hints!.angles![1]).toBeCloseTo(360, 6)
    for (let i = 1; i < 4; i++) expect(slices[i].hints!.angles![0]).toBeCloseTo(slices[i - 1].hints!.angles![1], 6)
    // the whole series is pulled out: every apex moves off the common centre
    const [c0, c1] = [slices[0].hints!.center!, slices[2].hints!.center!]
    expect(Math.hypot(c0.x - c1.x, c0.y - c1.y)).toBeGreaterThan(1)
    expect(slices[0].hints!.radius![0]).toBe(0)
  })

  test('doughnut: a ring per series', () => {
    const { groups } = render(SPECS['doughnut 2 rings + labels'], true)
    const rings = groups!.filter((g) => g.role === 'point' && g.hints?.radius)
    expect(new Set(rings.map((r) => r.series))).toEqual(new Set([0, 1]))
    const r0 = rings.find((r) => r.series === 0)!.hints!.radius!
    const r1 = rings.find((r) => r.series === 1)!.hints!.radius!
    expect(r1[0]).toBeCloseTo(r0[1], 6)
  })

  test('area: series-area with category x stops; surface: one plot group', () => {
    const area: ChartSpec = { categories: cat, plotArea: { plots: [{ type: 'area', grouping: 'stacked', axIds: [0, 1], series: [S('A', [3, 4, 2, 5]), S('B', [1, 2, 3, 4])] }], axes } }
    const a = render(area, true).groups!.filter((g) => g.role === 'series-area')
    expect(a.length).toBe(2)
    expect(a[0].hints!.xs!.map(([c]) => c)).toEqual([0, 1, 2, 3])
    expect(roles(render(SPECS.surface, true).groups!).has('plot')).toBe(true)
  })

  test('hints only with animatable: no data-og anywhere otherwise', () => {
    for (const spec of Object.values(SPECS)) expect(render(spec).svg).not.toContain('data-og')
  })
})

describe('buildSteps', () => {
  const spec = SPECS['stacked column + labels']
  test('whole: one step, the whole chart', () => {
    expect(buildSteps(spec, 'whole')).toEqual([{ kind: 'all', show: ['[data-og-role="chart"]'] }])
  })
  test('series: background, then each series in order', () => {
    const s = buildSteps(spec, 'series')
    expect(s.map((x) => x.kind)).toEqual(['background', 'series', 'series'])
    expect(s[1].show).toEqual(['[data-og-role="series"][data-series="0"]'])
    expect(s[2].series).toBe(1)
    expect(buildSteps(spec, 'series', { background: false }).map((x) => x.kind)).toEqual(['series', 'series'])
  })
  test('category: background, then each category; lines draw to it; series parts close', () => {
    const s = buildSteps(spec, 'category')
    expect(s.length).toBe(5)
    expect(s[1]).toEqual({
      kind: 'category',
      category: 0,
      show: ['[data-og-role="point"][data-category="0"]', '[data-og-role="group-line"][data-category="0"]'],
      drawTo: 0,
    })
    expect(s[4].show).toContain('[data-og-role="series-extra"]')
  })
  test('combo counts every plot; pie its one series; doughnut its rings; surface no split', () => {
    expect(buildSteps(SPECS['combo bar + line (secondary)'], 'series').length).toBe(4)
    expect(buildSteps(SPECS['exploded pie'], 'series').length).toBe(2)
    expect(buildSteps(SPECS['exploded pie'], 'category').length).toBe(5)
    expect(buildSteps(SPECS['doughnut 2 rings + labels'], 'series').length).toBe(3)
    expect(buildSteps(SPECS.surface, 'category').map((x) => x.kind)).toEqual(['background', 'all'])
  })
  test('stock: series that draw nothing get no step; the last carries the group lines', () => {
    const s = buildSteps(SPECS.stock, 'series')
    expect(s.map((x) => x.kind)).toEqual(['background', 'series'])
    expect(s[1].series).toBe(3)
    expect(s[1].show).toContain('[data-og-role="group-line"]')
    // a stock series with markers draws: it keeps its own step
    const plot = SPECS.stock.plotArea.plots[0] as any
    const marked = { ...SPECS.stock, plotArea: { ...SPECS.stock.plotArea, plots: [{ ...plot, series: plot.series.map((x: any, i: number) => (i === 3 ? { ...x, marker: { symbol: 'dash', size: 7 } } : x)) }] } }
    expect(buildSteps(marked as any, 'series').map((x) => x.series)).toEqual([undefined, 3])
    const marked0 = { ...SPECS.stock, plotArea: { ...SPECS.stock.plotArea, plots: [{ ...plot, series: plot.series.map((x: any, i: number) => (i === 0 ? { ...x, marker: { symbol: 'dash', size: 7 } } : x)) }] } }
    expect(buildSteps(marked0 as any, 'series').map((x) => x.series)).toEqual([undefined, 0, 3])
  })
  test('every step reveals something of the render', () => {
    for (const [name, sp] of Object.entries(SPECS)) {
      const { svg } = render(sp, true)
      const tags = svg.match(/<g [^>]*>/g) ?? []
      const matches = (sel: string) => {
        const attrs = [...sel.matchAll(/\[([a-z-]+)="([^"]+)"\]/g)].map((m) => `${m[1]}="${m[2]}"`)
        return tags.some((tag) => attrs.every((a) => tag.includes(a)))
      }
      for (const mode of ['series', 'category'] as const)
        for (const st of buildSteps(sp, mode)) {
          const sel = st.show.join(', ')
          const hit = st.show.some(matches)
          // marks with no per-point groups (3-D areas) reveal through `drawTo` alone
          const drawOnly = st.drawTo != null && !/data-og-role="point"/.test(svg) && /data-og-role="series-(area|line)"/.test(svg)
          if (!hit && !drawOnly) throw new Error(`${name} ${mode}: no group for ${sel}`)
        }
    }
  })
})
