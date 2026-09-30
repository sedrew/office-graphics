/**
 * path/builder.ts — a small fluent builder for `PathCmd[]`.
 *
 * `shape/` presets use this instead of pushing tuples by hand. `.arcSeg` takes
 * a centre-parametrised arc (the natural form for shape geometry) and emits one
 * SVG `A` per ≤180° segment.
 */
import type { PathCmd, Pt } from '../geometry/types.js'
import { centerToEndpoint, type CenterArc } from '../math/arc.js'

export class PathBuilder {
  private out: PathCmd[] = []
  private cur: Pt = { x: 0, y: 0 }
  private start: Pt = { x: 0, y: 0 }

  get cmds(): PathCmd[] {
    return this.out
  }

  get current(): Pt {
    return { ...this.cur }
  }

  reset(): this {
    this.out = []
    return this
  }

  moveTo(x: number, y: number): this {
    this.out.push(['M', x, y])
    this.cur = { x, y }
    this.start = { x, y }
    return this
  }

  lineTo(x: number, y: number): this {
    this.out.push(['L', x, y])
    this.cur = { x, y }
    return this
  }

  curveTo(x1: number, y1: number, x2: number, y2: number, x: number, y: number): this {
    this.out.push(['C', x1, y1, x2, y2, x, y])
    this.cur = { x, y }
    return this
  }

  /** Raw SVG-style arc (endpoint form). */
  arcTo(
    rx: number,
    ry: number,
    rot: number,
    largeArc: 0 | 1,
    sweep: 0 | 1,
    x: number,
    y: number,
  ): this {
    this.out.push(['A', rx, ry, rot, largeArc, sweep, x, y])
    this.cur = { x, y }
    return this
  }

  /** Centre-parametrised arc → one `A` per ≤180° span (SVG can't do a full turn in one). */
  arcSeg(a: CenterArc): this {
    const total = a.deltaAngle
    if (Math.abs(total) < 1e-9) return this
    const segs = Math.max(1, Math.ceil(Math.abs(total) / Math.PI - 1e-9))
    const step = total / segs
    for (let i = 0; i < segs; i++) {
      const e = centerToEndpoint({ ...a, startAngle: a.startAngle + step * i, deltaAngle: step })
      this.out.push(['A', e.rx, e.ry, (e.phi * 180) / Math.PI, e.largeArc, e.sweep, e.x2, e.y2])
      this.cur = { x: e.x2, y: e.y2 }
    }
    return this
  }

  close(): this {
    this.out.push(['Z'])
    this.cur = { ...this.start }
    return this
  }

  append(cmds: readonly PathCmd[]): this {
    for (const c of cmds) this.out.push(c)
    const last = cmds[cmds.length - 1]
    if (last && last[0] !== 'Z') {
      this.cur = { x: last[last.length - 2] as number, y: last[last.length - 1] as number }
    }
    return this
  }
}

export const path = (): PathBuilder => new PathBuilder()
