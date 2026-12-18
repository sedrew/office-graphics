/**
 * path.test.ts — builder, serializer, ops.
 */
import { describe, test, expect } from 'vitest'
import { PathBuilder, toD, num } from '../src/path/index.js'
import {
  pathBBox,
  flattenPath,
  pathLength,
  roundPath,
  ensureClosed,
  pointAtLength,
  simplifyPolyline,
  simplifyPath,
} from '../src/path/ops.js'
import type { PathCmd } from '../src/geometry/types.js'

describe('PathBuilder', () => {
  test('emits the commands issued', () => {
    const p = new PathBuilder().moveTo(0, 0).lineTo(10, 0).lineTo(10, 10).close()
    expect(p.cmds).toEqual([
      ['M', 0, 0],
      ['L', 10, 0],
      ['L', 10, 10],
      ['Z'],
    ])
  })
  test('arcSeg splits a full turn into ≤180° arcs', () => {
    const p = new PathBuilder()
      .moveTo(10, 0)
      .arcSeg({ cx: 0, cy: 0, rx: 10, ry: 10, phi: 0, startAngle: 0, deltaAngle: Math.PI * 2 })
    const arcs = p.cmds.filter((c) => c[0] === 'A')
    expect(arcs.length).toBeGreaterThanOrEqual(2)
  })
})

describe('toD', () => {
  test('matches the historical charts format (space between commands)', () => {
    const cmds: PathCmd[] = [['M', 0, 0], ['L', 10, 0], ['Z']]
    expect(toD(cmds)).toBe('M0 0 L10 0 Z')
  })
  test('num drops negative zero and rounds to 3 decimals', () => {
    expect(num(-0)).toBe('0')
    expect(num(1.23456)).toBe('1.235')
  })
})

describe('ops', () => {
  const rect: PathCmd[] = [['M', 5, 5], ['L', 25, 5], ['L', 25, 15], ['L', 5, 15], ['Z']]

  test('pathBBox of a rectangle', () => {
    expect(pathBBox(rect)).toEqual({ x: 5, y: 5, w: 20, h: 10 })
  })
  test('flattenPath yields one closed sub-path', () => {
    const subs = flattenPath(rect)
    expect(subs).toHaveLength(1)
    expect(subs[0][0]).toEqual(subs[0][subs[0].length - 1]) // Z returned to start
  })
  test('pathLength of the rectangle perimeter', () => {
    expect(pathLength(rect)).toBeCloseTo(60, 6)
  })
  test('pathBBox handles an arc tightly (semicircle bulge counted)', () => {
    const semi: PathCmd[] = [['M', 0, 0], ['A', 10, 10, 0, 0, 1, 20, 0]]
    const b = pathBBox(semi)
    expect(b.x).toBeCloseTo(0, 4)
    expect(b.w).toBeCloseTo(20, 4)
    expect(b.h).toBeCloseTo(10, 2) // bulges 10 below the chord
  })
})

describe('hygiene ops', () => {
  test('roundPath trims float dust, keeps arc flags intact', () => {
    const cmds: PathCmd[] = [
      ['M', 0.10000000000001, -0],
      ['C', 1.23456, 2.98765, 3.1, 4.2, 5.5, 6.6],
      ['A', 9.999999, 10, 0, 1, 0, 20.00001, 0.0004],
      ['Z'],
    ]
    const r = roundPath(cmds, 3)
    expect(r[0]).toEqual(['M', 0.1, 0])
    expect(r[1]).toEqual(['C', 1.235, 2.988, 3.1, 4.2, 5.5, 6.6])
    expect(r[2]).toEqual(['A', 10, 10, 0, 1, 0, 20, 0])
    expect(r[3]).toEqual(['Z'])
  })

  test('ensureClosed adds a missing Z when the pen is back at M', () => {
    const open: PathCmd[] = [['M', 0, 0], ['L', 10, 0], ['L', 10, 10], ['L', 0, 0]]
    expect(ensureClosed(open).at(-1)).toEqual(['Z'])
    // does not close a genuinely open path
    const stroke: PathCmd[] = [['M', 0, 0], ['L', 10, 0], ['L', 10, 10]]
    expect(ensureClosed(stroke).some((c) => c[0] === 'Z')).toBe(false)
  })

  test('pointAtLength walks the arc-length of a rectangle perimeter', () => {
    const rect: PathCmd[] = [['M', 0, 0], ['L', 40, 0], ['L', 40, 20], ['L', 0, 20], ['Z']]
    expect(pointAtLength(rect, 0)).toEqual({ x: 0, y: 0 })
    expect(pointAtLength(rect, 20).x).toBeCloseTo(20, 6) // halfway along the top
    expect(pointAtLength(rect, 40)).toEqual({ x: 40, y: 0 }) // the first corner
    const mid = pointAtLength(rect, 50)
    expect(mid.x).toBeCloseTo(40, 6)
    expect(mid.y).toBeCloseTo(10, 6)
  })

  test('simplifyPath compacts an over-sampled curve to a few segments', () => {
    // a "vectorised" quarter circle: 40 tiny line segments
    const noisy: PathCmd[] = [['M', 10, 0]]
    for (let k = 1; k <= 40; k++) {
      const a = (k / 40) * (Math.PI / 2)
      noisy.push(['L', 10 * Math.cos(a), 10 * Math.sin(a)])
    }
    noisy.push(['L', 10, 0], ['Z'])
    const simple = simplifyPath(noisy, 0.5)
    expect(simple.length).toBeLessThan(noisy.length / 2)
    expect(simple.at(-1)).toEqual(['Z'])
    expect(simple[0][0]).toBe('M')
  })

  test('simplifyPolyline (RDP) drops near-collinear points, keeps corners', () => {
    const pts = [
      { x: 0, y: 0 },
      { x: 1, y: 0.02 },
      { x: 2, y: -0.01 },
      { x: 3, y: 0 },
      { x: 3, y: 5 }, // a real corner
      { x: 3, y: 10 },
    ]
    const out = simplifyPolyline(pts, 0.1)
    expect(out).toEqual([
      { x: 0, y: 0 },
      { x: 3, y: 0 },
      { x: 3, y: 10 },
    ])
  })
})
