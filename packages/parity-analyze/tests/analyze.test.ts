/**
 * analyze.test.ts — synthetic element-level checks for the svg↔reference
 * pipeline. The reference canvas is drawn programmatically at integer pixel
 * rects (no AA edges), so resvg's raster of the same rects matches ~100 %.
 */
import { describe, it, expect } from 'vitest'
import { analyzeSvgVsReference } from '../src/analyze.js'
import { analyzeShapeDiff } from '../src/shape-diff.js'
import type { Canvas } from '../src/types.js'

function blank(w: number, h: number): Canvas {
  return { w, h, data: new Uint8Array(w * h * 4).fill(255) }
}

function fillRect(c: Canvas, x: number, y: number, w: number, h: number, rgb: [number, number, number]): void {
  for (let yy = y; yy < y + h; yy++)
    for (let xx = x; xx < x + w; xx++) {
      const i = (yy * c.w + xx) * 4
      c.data[i] = rgb[0]
      c.data[i + 1] = rgb[1]
      c.data[i + 2] = rgb[2]
      c.data[i + 3] = 255
    }
}

const W = 200
const H = 100

function refTwoBars(bar2x: number): Canvas {
  const c = blank(W, H)
  fillRect(c, 10, 30, 30, 60, [0x44, 0x72, 0xc4])
  fillRect(c, bar2x, 30, 30, 60, [0xed, 0x7d, 0x31])
  return c
}

function barSvg(bar2x: number): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}">
  <g data-layer="bars">
    <rect id="bar1" data-role="mark" x="10" y="30" width="30" height="60" fill="#4472C4"/>
    <rect id="bar2" data-role="mark" x="${bar2x}" y="30" width="30" height="60" fill="#ED7D31"/>
  </g>
</svg>`
}

function byId(analysis: ReturnType<typeof analyzeSvgVsReference>, id: string) {
  const row = analysis.elements.find((r) => r.el.id === id)
  if (!row) throw new Error(`no element ${id}`)
  return row.verdict
}

describe('element svg-vs-reference', () => {
  it('reports ~100 % and paired for an identical render', () => {
    const svg = barSvg(90)
    const ref = refTwoBars(90)
    const a = analyzeSvgVsReference(svg, ref)
    expect(a.totalMatchPct).toBeGreaterThan(98)
    expect(a.blobCount).toBe(2)
    expect(a.missingBlobs).toHaveLength(0)
    const b1 = byId(a, 'bar1')
    const b2 = byId(a, 'bar2')
    expect(b1.matchPct).toBeGreaterThan(97)
    expect(b1.pairState).toBe('paired')
    expect(b1.misplaced).toBe(false)
    expect(b1.flags).not.toContain('MOVED')
    expect(b2.matchPct).toBeGreaterThan(97)
    expect(b2.pairState).toBe('paired')
  })

  it('flags a moved element MOVED/unpaired and leaves its ref slot MISSING', () => {
    const svg = barSvg(120) // second bar shifted to an empty area
    const ref = refTwoBars(90)
    const a = analyzeSvgVsReference(svg, ref)
    const b2 = byId(a, 'bar2')
    expect(b2.misplaced).toBe(true)
    expect(b2.flags).toContain('MOVED')
    expect(b2.pairState).toBe('unpaired')
    expect(b2.matchPct).toBeLessThan(50)
    // the correctly placed bar is untouched
    const b1 = byId(a, 'bar1')
    expect(b1.matchPct).toBeGreaterThan(97)
    expect(b1.flags).not.toContain('MOVED')
    // reference object at the old slot is not drawn by us
    expect(a.missingBlobs.length).toBeGreaterThanOrEqual(1)
  })

  it('flags an element duplicated onto a wrong slot as AMBIGUOUS + COLOR + MISSING slot', () => {
    // our bar2 is drawn on top of bar1's exact area — shape overlaps a
    // reference object perfectly, but that slot belongs to bar1 and bar2's own
    // reference slot stays undrawn. Pixel identity of two truly identical,
    // colour-equal objects that swap places is unknowable without semantics;
    // this is the next-best guard: shape-match against a foreign slot is never
    // reported as a clean pair.
    const svg = barSvg(10)
    const ref = refTwoBars(90)
    const a = analyzeSvgVsReference(svg, ref)
    const b2 = byId(a, 'bar2')
    expect(b2.shapePct).toBeGreaterThan(97) // right place, shape-wise…
    expect(b2.matchPct).toBeLessThan(50) // …but colour clashes with bar1's slot
    expect(b2.pairState).not.toBe('paired') // attribution is ambiguous
    expect(b2.flags.join(' ')).toContain('COLOR')
    // bar1's pair stays valid while the real bar2 slot is MISSING
    expect(byId(a, 'bar1').pairState).toBe('paired')
    expect(byId(a, 'bar1').matchPct).toBeGreaterThan(97)
    expect(a.missingBlobs.length).toBeGreaterThanOrEqual(1)
    expect(a.totalMatchPct).toBeLessThan(98)
  })
})

describe('shape-diff structural port', () => {
  it('flags a pure translation as SHIFTED with area ratio 1', () => {
    const ours = blank(40, 40)
    const ref = blank(40, 40)
    fillRect(ours, 5, 5, 30, 30, [0x44, 0x72, 0xc4])
    fillRect(ref, 12, 5, 30, 30, [0x44, 0x72, 0xc4])
    const d = analyzeShapeDiff(ours.data, ref.data, 40, 40)
    expect(d.fill.areaRatio).toBeCloseTo(1, 2)
    expect(d.flags.join(' ')).toContain('SHIFTED')
  })
})
