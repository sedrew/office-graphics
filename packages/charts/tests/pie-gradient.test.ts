/**
 * pie-gradient.test.ts — how a linear `a:gradFill` lands on a pie/doughnut slice.
 *
 * Verified against PowerPoint 16.x (Mac) PDF export of python-pptx probes:
 * every slice is shaded with `ShadingType 2` whose `Coords` span exactly that
 * slice's own AXIS-ALIGNED bounding box; the gradient is NOT rotated with the
 * slice, and `rotWithShape="0"` / `"1"` render identically. So a slice's
 * gradient = SVG `objectBoundingBox`, no `gradientTransform`.
 *
 * A gauge needle (a speedometer doughnut):
 * doughnut, firstSliceAng 90, slices [0.99 none, v transparent, 0.01 gradient
 * 270° (bg1@30 · #90A6C4@59 · #003173@100), 1−v alpha 4%], `c:ser/c:explosion`
 * 5 inherited by the needle (the other points override it with 0). PowerPoint
 * samples of that gradient on the needle (from its PDF shading function):
 * pos 0.9 → #234D87, 0.7 → #6986AE, 0.5 → #B2C1D6.
 */
import { describe, test, expect } from 'vitest'
import { PNG } from 'pngjs'
import { renderChartSVG, type ChartSpec } from '../src/index.js'
import { svgToPng } from './render-png.js'

const NEEDLE_STOPS = [
  { offset: 0.3, color: '#FFFFFF' },
  { offset: 0.59, color: '#90A6C4' },
  { offset: 1, color: '#003173' },
]

function gauge(v: number, explosion?: number): ChartSpec {
  return {
    title: false,
    legend: false,
    plotArea: {
      layout: { x: 0.0737, y: 0, w: 0.9679, h: 1 },
      axes: [],
      plots: [
        {
          type: 'doughnut',
          firstSliceAng: 90,
          holeSize: 1,
          series: [
            {
              val: [0.99, v, 0.01, 1 - v],
              explosion,
              spPr: { line: 'none' },
              dPt: [
                { idx: 0, explosion: 0, spPr: { fill: 'none', line: 'none' } },
                { idx: 1, explosion: 0, spPr: { fill: { color: '#FFFFFF', alpha: 0 }, line: 'none' } },
                { idx: 2, spPr: { fill: { color: '#003173', gradient: { angle: 270, stops: NEEDLE_STOPS } }, line: 'none' } },
                { idx: 3, explosion: 0, spPr: { fill: { color: '#FFFFFF', alpha: 0.04 }, line: 'none' } },
              ],
            },
          ],
        },
      ],
    },
  }
}

const SIZE = { width: 239.8, height: 307.8 }

interface Needle {
  /** outer-arc end points */
  outer: [number, number][]
  /** inner-arc end points (hole) */
  inner: [number, number][]
  bbox: { x0: number; y0: number; x1: number; y1: number }
  grad: { x1: number; y1: number; x2: number; y2: number }
  gradAttrs: string
}

/** The single gradient-filled path (the needle) + its `<linearGradient>`. */
function needleOf(svg: string): Needle {
  const paths = [...svg.matchAll(/<path d="([^"]+)"[^>]*fill="url\(#(g\d+)\)"/g)]
  expect(paths).toHaveLength(1)
  const [, d, id] = paths[0]
  const lg = svg.match(new RegExp(`<linearGradient id="${id}"([^>]*)>`))!
  const pct = (k: string) => Number(lg[1].match(new RegExp(`${k}="([-\\d.]+)%"`))![1]) / 100
  // `M p0 A … p1 L p2 A … p3 Z` — 1.8° wedge, no axis crossing → bbox = these 4 points
  const pts: [number, number][] = []
  for (const m of d.matchAll(/([MLA])([^MLAZ]+)/g)) {
    const n = m[2].trim().split(/[\s,]+/).map(Number)
    pts.push([n[n.length - 2], n[n.length - 1]])
  }
  expect(pts.length).toBe(4)
  const xs = pts.map((p) => p[0])
  const ys = pts.map((p) => p[1])
  return {
    outer: [pts[0], pts[1]],
    inner: [pts[2], pts[3]],
    bbox: { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) },
    grad: { x1: pct('x1'), y1: pct('y1'), x2: pct('x2'), y2: pct('y2') },
    gradAttrs: lg[1],
  }
}

/** Gradient position (0..1) of a user-space point under objectBoundingBox mapping. */
function posAt(n: Needle, p: [number, number]): number {
  const u = (p[0] - n.bbox.x0) / (n.bbox.x1 - n.bbox.x0)
  const v = (p[1] - n.bbox.y0) / (n.bbox.y1 - n.bbox.y0)
  const { x1, y1, x2, y2 } = n.grad
  const t = ((u - x1) * (x2 - x1) + (v - y1) * (y2 - y1)) / ((x2 - x1) ** 2 + (y2 - y1) ** 2)
  return Math.max(0, Math.min(1, t))
}

const hex = (c: string) => [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16))
/** Stop colour at `pos` (sRGB linear interpolation, padded ends) — same ramp PowerPoint samples. */
function rampAt(pos: number): number[] {
  const s = NEEDLE_STOPS
  if (pos <= s[0].offset) return hex(s[0].color)
  for (let i = 1; i < s.length; i++) {
    if (pos <= s[i].offset) {
      const f = (pos - s[i - 1].offset) / (s[i].offset - s[i - 1].offset)
      const a = hex(s[i - 1].color)
      const b = hex(s[i].color)
      return a.map((c, k) => c + (b[k] - c) * f)
    }
  }
  return hex(s[s.length - 1].color)
}

const mid = (a: [number, number], b: [number, number]): [number, number] => [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2]

describe('pie/doughnut slice gradient (PowerPoint: slice bbox, not rotated)', () => {
  test('PowerPoint-sampled needle ramp matches the stop interpolation', () => {
    const near = (pos: number, c: string) =>
      rampAt(pos).forEach((v, k) => expect(Math.abs(v - hex(c)[k])).toBeLessThanOrEqual(2))
    near(0.9, '#234D87')
    near(0.7, '#6986AE')
    near(0.5, '#B2C1D6')
  })

  for (const v of [0.02, 0.25, 0.5, 0.77, 0.98]) {
    test(`gauge needle v=${v}: 270° runs white at the centre → navy at the tip`, () => {
      const { svg } = renderChartSVG(gauge(v, 5), SIZE)
      const n = needleOf(svg)
      // 270° = bottom → top of the slice's own bbox; objectBoundingBox, no rotation
      expect(n.grad).toEqual({ x1: 0.5, y1: 1, x2: 0.5, y2: 0 })
      expect(n.gradAttrs).not.toMatch(/gradientTransform|gradientUnits/)
      // the needle sits in the upper half and spans its bbox corner to corner:
      // the higher tip corner is the navy end, the base the white end
      const top = n.outer[0][1] < n.outer[1][1] ? n.outer[0] : n.outer[1]
      const tip = mid(n.outer[0], n.outer[1])
      const base = mid(n.inner[0], n.inner[1])
      expect(posAt(n, top)).toBeCloseTo(1, 3)
      expect(posAt(n, base)).toBeLessThan(0.05)
      // along the centreline the ramp rises monotonically to ≥ 0.7 at the tip,
      // even for a near-horizontal needle (v 0.02 / 0.98)
      let prev = -1
      for (let t = 0; t <= 1.0001; t += 0.1) {
        const pos = posAt(n, [base[0] + (tip[0] - base[0]) * t, base[1] + (tip[1] - base[1]) * t])
        expect(pos).toBeGreaterThanOrEqual(prev)
        prev = pos
      }
      expect(prev).toBeGreaterThan(0.7)
    })
  }

  test('raster: colours along the v=0.77 needle follow the bbox-mapped ramp', () => {
    const scale = 4
    const { svg } = renderChartSVG(gauge(0.77, 5), SIZE)
    const n = needleOf(svg)
    const png = PNG.sync.read(svgToPng(svg, { scale }))
    const tip = mid(n.outer[0], n.outer[1])
    const base = mid(n.inner[0], n.inner[1])
    for (const t of [0.5, 0.65, 0.8, 0.92]) {
      const p: [number, number] = [base[0] + (tip[0] - base[0]) * t, base[1] + (tip[1] - base[1]) * t]
      const i = (Math.round(p[1] * scale) * png.width + Math.round(p[0] * scale)) * 4
      const got = [png.data[i], png.data[i + 1], png.data[i + 2]]
      const want = rampAt(posAt(n, p))
      got.forEach((c, k) => expect(Math.abs(c - want[k])).toBeLessThanOrEqual(10))
    }
  })

  test('c:ser/c:explosion is inherited by the needle; dPt explosion 0 overrides it', () => {
    const plain = needleOf(renderChartSVG(gauge(0.77), SIZE).svg)
    const exploded = needleOf(renderChartSVG(gauge(0.77, 5), SIZE).svg)
    const len = (n: Needle) => {
      const t = mid(n.outer[0], n.outer[1])
      const b = mid(n.inner[0], n.inner[1])
      return Math.hypot(t[0] - b[0], t[1] - b[1])
    }
    // the pie shrinks to fit the 5 % pull-out (PowerPoint: r = plot/2 ÷ 1.05)
    expect(len(exploded) / len(plain)).toBeCloseTo(1 / 1.05, 2)
    // …the tip stays on the same circle, and the base moves out by 5 % of the
    // (shrunk) radius on top of the 1 % hole
    const cx = 0.0737 * SIZE.width + (0.9679 * SIZE.width) / 2
    const cy = SIZE.height / 2
    const dist = (p: [number, number]) => Math.hypot(p[0] - cx, p[1] - cy)
    expect(dist(mid(exploded.outer[0], exploded.outer[1]))).toBeCloseTo(dist(mid(plain.outer[0], plain.outer[1])), 1)
    const rEx = len(exploded) / 0.99
    expect(dist(mid(exploded.inner[0], exploded.inner[1]))).toBeCloseTo(0.06 * rEx, 0)
  })

  test('wide slices: angle 0 is left→right in each slice bbox, one shared gradient, no rotation', () => {
    const spec: ChartSpec = {
      title: false,
      legend: false,
      plotArea: {
        axes: [],
        plots: [
          {
            type: 'pie',
            series: [
              {
                val: [1, 1, 1, 1, 1, 1, 1, 1],
                spPr: {
                  fill: {
                    color: '#FF0000',
                    gradient: {
                      angle: 0,
                      stops: [
                        { offset: 0, color: '#FF0000' },
                        { offset: 0.5, color: '#FFFFFF' },
                        { offset: 1, color: '#0000FF' },
                      ],
                    },
                  },
                },
              },
            ],
            varyColors: false,
          },
        ],
      },
    }
    const { svg } = renderChartSVG(spec, { width: 300, height: 300 })
    const grads = [...svg.matchAll(/<linearGradient id="g\d+"([^>]*)>/g)]
    expect(grads).toHaveLength(1)
    expect(grads[0][1]).toBe(' x1="0%" y1="50%" x2="100%" y2="50%"')
    expect(svg).not.toMatch(/gradientTransform/)
    expect((svg.match(/fill="url\(#g0\)"/g) ?? []).length).toBe(8)
  })
})
