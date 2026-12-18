/**
 * line.test.ts — DrawingML line geometry, as measured on PowerPoint 16.93
 * (`shapes/tests/powerpoint/lines.sh`).
 */
import { describe, test, expect } from 'vitest'
import {
  PRESET_DASHES,
  COMPOUND_BANDS,
  PRESET_PATTERNS,
  dashLengths,
  svgDashArray,
  lineEndGeometry,
  pathEnds,
  trimPathEnds,
  compoundStrokes,
  signedArea,
} from '../src/shape/index.js'
import { pathBBox } from '../src/path/ops.js'

describe('dashes', () => {
  test('presets are whole multiples of the width (measured)', () => {
    expect(PRESET_DASHES.dash).toEqual([4, 3])
    expect(PRESET_DASHES.lgDashDotDot).toEqual([8, 3, 1, 3, 1, 3])
    expect(PRESET_DASHES.sysDashDot).toEqual([3, 1, 1, 1])
    expect(dashLengths('dot', 6)).toEqual([6, 18])
    expect(dashLengths([5, 2], 6)).toEqual([5, 2])
  })
  test('round / square caps: the dash includes them', () => {
    expect(svgDashArray([24, 18], 6, 'round')).toEqual([18, 24])
    expect(svgDashArray([24, 18], 6, 'butt')).toEqual([24, 18])
    expect(svgDashArray([6, 6, 18], 6)).toEqual([6, 6, 18, 6, 6, 18])
  })
})

describe('compound lines', () => {
  test('bands: dbl thirds, thickThin 3 : 1 : 1, tri 1 : 1 : 2 : 1 : 1', () => {
    const width = (b: [number, number][]) => b.map(([a, c]) => +(c - a).toFixed(3))
    expect(width(COMPOUND_BANDS.dbl)).toEqual([0.333, 0.333])
    expect(width(COMPOUND_BANDS.thickThin)).toEqual([0.6, 0.2])
    expect(width(COMPOUND_BANDS.tri)).toEqual([0.167, 0.333, 0.167])
  })
  const rect = [['M', 0, 0], ['L', 100, 0], ['L', 100, 60], ['L', 0, 60], ['Z']] as const
  test('dbl on a clockwise rect: an outer and an inner path, each a third of the width', () => {
    const s = compoundStrokes(rect as never, 18, 'dbl')
    s.forEach((x) => expect(x.width).toBeCloseTo(6, 9))
    const outer = pathBBox(s[0].cmds)
    const inner = pathBBox(s[1].cmds)
    expect(outer.x).toBeCloseTo(-6, 6)
    expect(inner.x).toBeCloseTo(6, 6)
  })
  test('align in: the whole width inside, whatever the winding', () => {
    const ccw = [['M', 0, 0], ['L', 0, 60], ['L', 100, 60], ['L', 100, 0], ['Z']] as const
    for (const p of [rect, ccw]) expect(pathBBox(compoundStrokes(p as never, 12, 'sng', 'in')[0].cmds).x).toBeCloseTo(6, 6)
    expect(signedArea([{ x: 0, y: 0 }, { x: 10, y: 0 }, { x: 10, y: 10 }])).toBeGreaterThan(0)
  })
})

describe('line ends', () => {
  const tip = { x: 100, y: 0 }
  const dir = { x: 1, y: 0 }
  test('triangle: tip on the end, med = 3 × the width; never under a 2 pt line', () => {
    const g = lineEndGeometry({ type: 'triangle' }, 3, tip, dir)!
    const b = pathBBox(g.fill!)
    expect([b.x, b.w, b.h]).toEqual([91, 9, 9])
    expect(pathBBox(lineEndGeometry({ type: 'triangle' }, 1, tip, dir)!.fill!).w).toBe(6)
    expect(pathBBox(lineEndGeometry({ type: 'triangle', w: 'lg', len: 'sm' }, 3, tip, dir)!.fill!)).toMatchObject({ w: 6, h: 15 })
  })
  test('diamond and oval are centred on the end; arrow arms the line width', () => {
    expect(pathBBox(lineEndGeometry({ type: 'diamond' }, 3, tip, dir)!.fill!).x).toBeCloseTo(95.5, 6)
    expect(pathBBox(lineEndGeometry({ type: 'oval' }, 3, tip, dir)!.fill!).x).toBeCloseTo(95.5, 6)
    const a = lineEndGeometry({ type: 'arrow' }, 3, tip, dir)!
    expect(a.stroke!.width).toBe(3)
    expect(a.setback).toBeGreaterThan(3)
  })
  test('pathEnds + trimPathEnds', () => {
    const p = [['M', 0, 0], ['L', 100, 0]] as never
    const e = pathEnds(p)!
    expect(e.end.dir).toEqual({ x: 1, y: 0 })
    expect(e.start.dir).toEqual({ x: -1, y: 0 })
    expect(trimPathEnds(p, 5, 10)).toEqual([['M', 5, 0], ['L', 90, 0]])
    expect(pathEnds([['M', 0, 0], ['L', 1, 0], ['Z']])).toBeNull()
  })
})

describe('patterns', () => {
  test('54 presets, slide-anchored bitmaps (measured)', () => {
    expect(Object.keys(PRESET_PATTERNS)).toHaveLength(54)
    expect(PRESET_PATTERNS.horz[0]).toBe(0xff)
    expect(PRESET_PATTERNS.pct50).toEqual([0xaa, 0x55, 0xaa, 0x55, 0xaa, 0x55, 0xaa, 0x55])
    expect(PRESET_PATTERNS.dnDiag).toEqual([0x80, 0x40, 0x20, 0x10, 0x08, 0x04, 0x02, 0x01])
  })
})
