/**
 * bar3d-shapes.test.ts — `c:shape` of 3-D bars (GAPS 1.2): cylinders, cones,
 * pyramids (and their `…ToMax` forms), per plot and per series. PowerPoint
 * 16.93 (three-d survey pp. 8–10): standard cylinders 80.5 % per pixel (the
 * gap is the series-axis layout, not the solids), clustered cones 95.1 %,
 * stacked cones 97.1 % — one cone per stack, the segments its frustums.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'
import { drawSolid, taper } from '../src/paint/marks/solid3d.js'
import { projectCube } from '@office-graphics/core/geometry/view3d.js'

type Shape = 'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax'
const chart = (shape: Shape, grouping: 'clustered' | 'stacked' = 'clustered', series?: object[]): ChartSpec => ({
  categories: ['a', 'b'],
  plotArea: {
    plots: [
      {
        type: 'bar3D',
        barDir: 'col',
        grouping,
        ...(grouping === 'stacked' ? { overlap: 100 } : {}),
        shape,
        axIds: [0, 1],
        series: series ?? [{ tx: 'S1', val: [4, 2] }, { tx: 'S2', val: [3, 5] }],
      } as never,
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
    ],
  },
  view3D: { rotX: 15, rotY: 20, perspective: 30, rAngAx: false },
})
const marks = (s: ChartSpec) => {
  const svg = renderChartSVG(s, { width: 432, height: 324, debug: true }).svg
  return svg.split('<g data-layer="').filter((p) => p.startsWith('marks"')).join('')
}
const paths = (g: string) => g.match(/<path /g)?.length ?? 0
const gradients = (svg: string) => svg.match(/<linearGradient/g)?.length ?? 0

describe('taper', () => {
  test('cylinders and boxes keep their section', () => {
    expect(taper('cylinder', 5, 0, 10)).toBe(1)
    expect(taper('box', 5, 0, 10)).toBe(1)
  })
  test('cones narrow linearly to the apex (either direction)', () => {
    expect(taper('cone', 0, 0, 10)).toBe(1)
    expect(taper('cone', 5, 0, 10)).toBe(0.5)
    expect(taper('cone', 10, 0, 10)).toBe(0)
    expect(taper('pyramid', -5, 0, -10)).toBe(0.5)
  })
})

describe('3-D bar shapes', () => {
  test('box: 3 faces per bar (no gradients)', () => {
    const g = marks(chart('box'))
    expect(paths(g)).toBe(4 * 3)
    expect(gradients(g)).toBe(0)
  })
  test('cylinder: a lit silhouette (gradient) + its top per bar', () => {
    const svg = renderChartSVG(chart('cylinder'), { width: 432, height: 324, debug: true }).svg
    const g = svg.split('<g data-layer="').filter((p) => p.startsWith('marks"')).join('')
    expect(paths(g)).toBe(4 * 2)
    expect(gradients(svg)).toBe(4)
  })
  test('cone: the silhouette only (no top)', () => {
    expect(paths(marks(chart('cone')))).toBe(4)
  })
  test('pyramid: two slanted faces seen per bar, no top', () => {
    expect(paths(marks(chart('pyramid')))).toBe(4 * 2)
  })
  test('stacked cone: segments are frustums of one cone — the lower one has a visible cut, the top one ends in the apex', () => {
    // 2 categories × 2 segments: the lower segments show their top cut (+1 path each)
    expect(paths(marks(chart('cone', 'stacked')))).toBe(2 * 2 + 2)
  })
  test('coneToMax: even the top segment is cut (the apex is at the axis maximum)', () => {
    expect(paths(marks(chart('coneToMax', 'stacked')))).toBe(2 * 2 + 4)
  })
  test("a series' own shape wins over the plot's", () => {
    const g = marks(chart('box', 'clustered', [{ tx: 'S1', val: [4, 2], shape: 'cone' }, { tx: 'S2', val: [3, 5] }]))
    expect(paths(g)).toBe(2 * 1 + 2 * 3)
  })
})

describe('drawSolid geometry', () => {
  const proj = projectCube({ rotX: 15, rotY: 20, perspective: 0, rAngAx: false }, { w: 100, h: 100, d: 20 }, { x: 0, y: 0, w: 200, h: 200 })
  const collect = () => {
    const out: { d: string; fill: unknown }[] = []
    const surface = { path: (cmds: unknown[], st: { fill: unknown }) => out.push({ d: JSON.stringify(cmds), fill: st.fill }) } as never
    return { out, surface }
  }
  test('a cone segment ending at its apex projects to a point there', () => {
    const { out, surface } = collect()
    drawSolid(surface, proj, { axis: 'y', lo: 0, hi: 50, sLo: 1, sHi: 0, cu: 50, cz: 10, hu: 10, hz: 10 }, true, '#4472C4')
    expect(out).toHaveLength(1)
    const apex = proj.project([50, 50, 10])
    const pts = JSON.parse(out[0].d).filter((c: unknown[]) => c[0] !== 'Z') as [string, number, number][]
    expect(pts.some(([, x, y]) => Math.abs(x - apex.x) < 1e-6 && Math.abs(y - apex.y) < 1e-6)).toBe(true)
  })
  test('the side is lit lighter toward the front-left than at the right limb', () => {
    const { out, surface } = collect()
    drawSolid(surface, proj, { axis: 'y', lo: 0, hi: 50, sLo: 1, sHi: 1, cu: 50, cz: 10, hu: 10, hz: 10 }, true, '#808080')
    const fill = out[0].fill as { kind: string; stops: { offset: number; color: string }[] }
    expect(fill.kind).toBe('linear')
    const lum = (c: string) => parseInt(c.slice(1, 3), 16)
    const left = fill.stops.filter((s) => s.offset < 0.5).map((s) => lum(s.color))
    const right = fill.stops[fill.stops.length - 1]
    expect(Math.max(...left)).toBeGreaterThan(lum(right.color))
  })
})
